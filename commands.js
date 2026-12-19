/*
 * Hebrew Font Fixer - Outlook web add-in (new Outlook, Outlook on the web, classic Outlook)
 *
 * Restores the classic-Outlook behaviour of a separate font for Hebrew
 * ("complex script") text by wrapping every Hebrew run in
 * <span lang="he" style="font-family:...">. Latin text keeps your default font.
 *
 * Entry points:
 *   fixSelection          - ribbon button: Hebrew font on the selected text only
 *   fixMyText             - ribbon button: Hebrew font on everything you wrote
 *                           (stops above the quoted reply/forward history)
 *   onMessageSendHandler  - runs automatically when you click Send (same as fixMyText)
 *
 * The transform is pure string processing (no DOM), because classic Outlook runs
 * send-time handlers in a JavaScript-only runtime without DOMParser.
 * Runs entirely inside Outlook. No mail content is sent anywhere.
 */

// ---------------------------------------------------------------- settings
// Defaults. Values saved from the "Hebrew font: settings" panel (roaming settings,
// stored with your mailbox) override these at run time.
var CONFIG = {
  hebrewFont: "Calibri",               // font for Hebrew runs
  hebrewFallback: "Arial, sans-serif", // used by recipients who don't have hebrewFont
  hebrewSizePt: null,                  // e.g. 12 to also force the size; null = keep current size
  applyOnSend: true,                   // false = disable the automatic run on Send
  notificationIcon: "Icon.16"          // resid from the manifest
};

// Hebrew block + presentation forms. Add \u0600-\u06FF to also cover Arabic.
var HEB = "\u0590-\u05FF\uFB1D-\uFB4F";
// Characters allowed *inside* a Hebrew run (between two Hebrew letters), plus HTML entities.
var NEUTRAL = "(?:[\\s\\u00A0\\d.,;:!?'\"()\\[\\]/%+*=\\-\\u2013\\u05F3\\u05F4]|&(?:[a-zA-Z]+|#\\d+|#x[0-9a-fA-F]+);)";
var RUN_SRC = "[" + HEB + "](?:(?:[" + HEB + "]|" + NEUTRAL + ")*[" + HEB + "])?";
var HAS_HEB = new RegExp("[" + HEB + "]");

// Tags/comments vs text. The capture group keeps the tags in split() output (odd indexes).
var TOKEN_RE = /(<!--[\s\S]*?-->|<[^>]*>)/;
// Where the quoted thread starts in Outlook replies/forwards.
var REPLY_MARKER_RE = /\bid\s*=\s*["']?[\w-]*(appendonsend|divRplyFwdMsg|OLK_SRC_BODY_SECTION)|\bclass\s*=\s*["']?OutlookMessageHeader/i;

var SETTINGS_KEY = "hffSettings";

// Keep only characters that are safe inside a CSS font list in a style="" attribute.
function cleanFontName(v) {
  return String(v || "").replace(/[^A-Za-z0-9\u00C0-\u024F\u0590-\u05FF _-]/g, "").replace(/\s+/g, " ").trim().slice(0, 64);
}
function cleanFontList(v) {
  return String(v || "").split(",").map(cleanFontName).filter(Boolean).join(", ").slice(0, 120);
}

/** Merge saved settings (if any) into CONFIG. Safe to call in every runtime. */
function loadSettings() {
  try {
    var rs = Office.context && Office.context.roamingSettings;
    var saved = rs && rs.get(SETTINGS_KEY);
    if (!saved) return;
    if (typeof saved === "string") saved = JSON.parse(saved);
    var font = cleanFontName(saved.hebrewFont);
    if (font) CONFIG.hebrewFont = font;
    var fb = cleanFontList(saved.hebrewFallback);
    if (fb) CONFIG.hebrewFallback = fb;
    var size = Number(saved.hebrewSizePt);
    CONFIG.hebrewSizePt = size >= 6 && size <= 72 ? size : null;
    if (typeof saved.applyOnSend === "boolean") CONFIG.applyOnSend = saved.applyOnSend;
  } catch (e) { /* keep defaults */ }
}

// ---------------------------------------------------------------- core transform
function fontStack() {
  return "'" + CONFIG.hebrewFont + "', " + CONFIG.hebrewFallback;
}

function spanOpen() {
  var style = "font-family:" + fontStack();
  if (CONFIG.hebrewSizePt) style += ";font-size:" + CONFIG.hebrewSizePt + "pt";
  return '<span lang="he" style="' + style + '">';
}

function isOurFontSpan(tag) {
  if (!/^<span\b/i.test(tag)) return false;
  var m = /font-family\s*:\s*([^;"]+)/i.exec(tag.replace(/&quot;/g, '"'));
  if (!m) return false;
  var first = m[1].split(",")[0].replace(/["']/g, "").trim().toLowerCase();
  return first === CONFIG.hebrewFont.toLowerCase();
}

/**
 * Wrap Hebrew runs in an HTML string.
 * stopAtReply = true leaves everything from the reply/forward separator onwards untouched.
 * Returns { html, changed } where changed = number of runs wrapped.
 */
function transformHtml(html, stopAtReply) {
  var parts = html.split(TOKEN_RE);
  var runRe = new RegExp(RUN_SRC, "g");
  var rawUntil = null;   // inside <head>, <style>, <script>, <title>: skip text
  var ourDepth = 0;      // >0 while inside a span that already has our Hebrew font
  var stopped = false;
  var changed = 0;

  for (var i = 0; i < parts.length; i++) {
    var p = parts[i];
    if (!p) continue;

    if (i % 2 === 1) {                       // a tag or comment
      if (p.charAt(1) === "!") continue;     // comment / doctype
      var lower = p.toLowerCase();
      if (rawUntil) {
        if (lower.indexOf("</" + rawUntil) === 0) rawUntil = null;
        continue;
      }
      var raw = /^<(head|style|script|title|textarea)\b/.exec(lower);
      if (raw && !/\/>$/.test(p)) { rawUntil = raw[1]; continue; }
      if (stopAtReply && !stopped && REPLY_MARKER_RE.test(p)) stopped = true;
      if (/^<span\b/.test(lower)) {
        if (ourDepth > 0) ourDepth++;
        else if (isOurFontSpan(p)) ourDepth = 1;
      } else if (/^<\/span\b/.test(lower) && ourDepth > 0) {
        ourDepth--;
      }
      continue;
    }

    // text
    if (rawUntil || stopped || ourDepth > 0 || !HAS_HEB.test(p)) continue;
    parts[i] = p.replace(runRe, function (m) {
      changed++;
      return spanOpen() + m + "</span>";
    });
  }
  return { html: parts.join(""), changed: changed };
}

// ---------------------------------------------------------------- Outlook plumbing
function notify(text, isError) {
  var msg = isError
    ? { type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage, message: text }
    : {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: text,
        icon: CONFIG.notificationIcon,
        persistent: false
      };
  Office.context.mailbox.item.notificationMessages.replaceAsync("hebrewFontFixer", msg);
}

function ok(r) {
  return r.status === Office.AsyncResultStatus.Succeeded;
}

/** Shared by the "my text" button and the on-send handler. done(err, changedCount) */
function processWholeBody(done) {
  loadSettings();
  var item = Office.context.mailbox.item;
  item.body.getTypeAsync(function (t) {
    if (!ok(t)) return done(t.error.message, 0);
    if (t.value !== Office.CoercionType.Html) return done("plain", 0);
    item.body.getAsync(Office.CoercionType.Html, function (g) {
      if (!ok(g)) return done(g.error.message, 0);
      var out;
      try { out = transformHtml(g.value, true); } catch (e) { return done(String(e), 0); }
      if (!out.changed) return done(null, 0);
      item.body.setAsync(out.html, { coercionType: Office.CoercionType.Html }, function (s) {
        done(ok(s) ? null : s.error.message, ok(s) ? out.changed : 0);
      });
    });
  });
}

function fixSelection(event) {
  loadSettings();
  var item = Office.context.mailbox.item;
  item.body.getTypeAsync(function (t) {
    if (!ok(t) || t.value !== Office.CoercionType.Html) {
      notify("This message is in plain text. Switch it to HTML first.", true);
      return event.completed();
    }
    item.getSelectedDataAsync(Office.CoercionType.Html, function (r) {
      if (!ok(r)) {
        notify("Could not read the selection: " + r.error.message, true);
        return event.completed();
      }
      var data = r.value && r.value.data;
      if (!data || (r.value.sourceProperty && r.value.sourceProperty !== "body")) {
        notify("Select some text in the message body first.", true);
        return event.completed();
      }
      var out = transformHtml(data, false);
      if (!out.changed) {
        notify("No Hebrew text in the selection (or it already uses " + CONFIG.hebrewFont + ").");
        return event.completed();
      }
      item.setSelectedDataAsync(out.html, { coercionType: Office.CoercionType.Html }, function (w) {
        if (ok(w)) notify("Applied " + CONFIG.hebrewFont + " to " + out.changed + " Hebrew run(s) in the selection.");
        else notify("Could not update the selection: " + w.error.message, true);
        event.completed();
      });
    });
  });
}

function fixMyText(event) {
  processWholeBody(function (err, n) {
    if (err === "plain") notify("This message is in plain text. Switch it to HTML first.", true);
    else if (err) notify("Could not update the message: " + err, true);
    else if (!n) notify("Nothing to change - no Hebrew in your text, or it already uses " + CONFIG.hebrewFont + ".");
    else notify("Applied " + CONFIG.hebrewFont + " to " + n + " Hebrew run(s). Quoted history untouched.");
    event.completed();
  });
}

// Runs on Send. It never blocks a message: any problem means "send as is".
function onMessageSendHandler(event) {
  loadSettings();
  if (!CONFIG.applyOnSend) return event.completed({ allowEvent: true });
  try {
    processWholeBody(function () {
      event.completed({ allowEvent: true });
    });
  } catch (e) {
    event.completed({ allowEvent: true });
  }
}

// ---------------------------------------------------------------- registration
// Must run at top level: Office.onReady doesn't fire in event-based runtimes.
if (typeof Office !== "undefined") {
  if (Office.onReady) Office.onReady(function () {});
  try {
    if (Office.actions && Office.actions.associate) {
      Office.actions.associate("fixSelection", fixSelection);
      Office.actions.associate("fixMyText", fixMyText);
      Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
    }
  } catch (e) { /* not available in the settings task pane - harmless */ }
}
if (typeof window !== "undefined") {
  window.fixSelection = fixSelection;
  window.fixMyText = fixMyText;
  window.onMessageSendHandler = onMessageSendHandler;
}
if (typeof module !== "undefined" && module.exports) {
  module.exports = { transformHtml: transformHtml, CONFIG: CONFIG, loadSettings: loadSettings, cleanFontName: cleanFontName, cleanFontList: cleanFontList };
}
