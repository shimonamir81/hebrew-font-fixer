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

var CODE_VERSION = "1.6";

// ---------------------------------------------------------------- settings
// Defaults. Values saved from the "Hebrew font: settings" panel (roaming settings,
// stored with your mailbox) override these at run time.
var CONFIG = {
  hebrewFont: "Calibri",               // font for Hebrew runs
  hebrewFallback: "Arial, sans-serif", // used by recipients who don't have hebrewFont
  hebrewSizePt: null,                  // e.g. 12 to also force the size; null = keep current size
  applyOnSend: true,                   // false = disable the automatic run on Send
  showWhileTyping: true,               // add the Hebrew font as fallback in the email's font list when a draft opens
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
    if (typeof saved.showWhileTyping === "boolean") CONFIG.showWhileTyping = saved.showWhileTyping;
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

/**
 * Fallback definition: in every inline font-family list (above the quoted thread) insert the
 * Hebrew font right after the first font, e.g. "Aptos, Calibri, ..." -> "Aptos, 'Calibri', ...".
 * English keeps the first font; Hebrew characters, which a Latin-only font can't draw,
 * fall through to the Hebrew font - on your screen while typing and in browser-based clients.
 * Returns { html, changed }.
 */
function addHebrewFallback(html, stopAtReply) {
  var parts = html.split(TOKEN_RE);
  var target = CONFIG.hebrewFont.toLowerCase();
  var stopped = false, rawUntil = null, changed = 0;
  for (var i = 1; i < parts.length; i += 2) {
    var p = parts[i];
    if (!p || p.charAt(1) === "!" || p.charAt(1) === "/") {
      if (rawUntil && p && p.toLowerCase().indexOf("</" + rawUntil) === 0) rawUntil = null;
      continue;
    }
    if (rawUntil) continue;
    var raw = /^<(head|style|script|title|textarea)\b/i.exec(p);
    if (raw && !/\/>$/.test(p)) { rawUntil = raw[1].toLowerCase(); continue; }
    if (stopAtReply && !stopped && REPLY_MARKER_RE.test(p)) stopped = true;
    if (stopped) break;
    parts[i] = p.replace(/(\bstyle\s*=\s*)(["'])([\s\S]*?)\2/i, function (all, pre, q, val) {
      // &quot; contains ";" - park it as \u0001 so it doesn't end the declaration early.
      var nv = val.replace(/&quot;/g, "\u0001").replace(/(font-family\s*:\s*)([^;]+)/i, function (d, label, list) {
        var fams = list.split(",");
        var names = fams.map(function (f) { return f.replace(/[\u0001"']/g, "").trim().toLowerCase(); });
        if (names.indexOf(target) >= 0) return d;          // already in the list
        var quoted = q === '"' ? "'" + CONFIG.hebrewFont + "'" : "&quot;" + CONFIG.hebrewFont + "&quot;";
        fams.splice(1, 0, " " + quoted);
        changed++;
        return label + fams.join(",");
      }).replace(/\u0001/g, "&quot;");
      return pre + q + nv + q;
    });
  }
  return { html: parts.join(""), changed: changed };
}

// ---------------------------------------------------------------- safety guards
// Rewriting a body that holds pictures can break them (inline cid: images lose their
// attachment link), so any HTML with an image is never rewritten.
function hasImage(html) {
  return /<img\b|<v:imagedata\b|<v:image\b|\bcid:/i.test(html);
}
// True when a draft holds no visible text and no images (a fresh new email, no signature yet).
function isEssentiallyEmpty(html) {
  if (hasImage(html)) return false;
  var text = html.replace(/<(head|style|script|title)\b[\s\S]*?<\/\1>/gi, "")
                 .replace(/<[^>]*>/g, "")
                 .replace(/&nbsp;|&#160;|&#xa0;|\u00A0|\u200B/gi, "")
                 .replace(/\s+/g, "");
  return text.length === 0;
}
// Split out Outlook's signature block (<div id="Signature">, also x_Signature) with balanced divs.
// Returns { before, sig, after } or null.
var SIG_OPEN_RE = /<div\b[^>]*\bid\s*=\s*["']?[\w-]*Signature["'\s>][^>]*>|<div\b[^>]*\bid\s*=\s*["']?[\w-]*Signature>/i;
function splitSignature(html) {
  var m = SIG_OPEN_RE.exec(html);
  if (!m) return null;
  var start = m.index, depth = 0, re = /<\/?div\b[^>]*>/gi, t;
  re.lastIndex = start;
  while ((t = re.exec(html))) {
    if (t[0].charAt(1) === "/") depth--; else depth++;
    if (depth === 0) {
      var end = t.index + t[0].length;
      return { before: html.slice(0, start), sig: html.slice(start, end), after: html.slice(end) };
    }
  }
  return null;
}
// Text after the reply/forward marker (empty in conversation view, the thread otherwise).
function tailAfterMarker(html) {
  var parts = html.split(TOKEN_RE), acc = "", on = false;
  for (var i = 0; i < parts.length; i++) {
    if (!on && i % 2 === 1 && REPLY_MARKER_RE.test(parts[i])) on = true;
    if (on) acc += parts[i];
  }
  return acc;
}

// Only the current reply in conversation view (new Outlook / web); ignored by classic Outlook.
function bodyOpts(extra) {
  var o = extra || {};
  try {
    if (Office.MailboxEnums && Office.MailboxEnums.BodyMode) o.bodyMode = Office.MailboxEnums.BodyMode.HostConfig;
  } catch (e) { /* older clients */ }
  return o;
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
    item.body.getAsync(Office.CoercionType.Html, bodyOpts(), function (g) {
      if (!ok(g)) return done(g.error.message, 0);
      if (hasImage(g.value)) return done("images", 0);
      var out;
      try {
        out = transformHtml(g.value, true);
        var fb = addHebrewFallback(out.html, true);
        out = { html: fb.html, changed: out.changed + fb.changed };
      } catch (e) { return done(String(e), 0); }
      if (!out.changed) return done(null, 0);
      item.body.setAsync(out.html, bodyOpts({ coercionType: Office.CoercionType.Html }), function (s) {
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
      if (hasImage(data)) {
        notify("The selection includes a picture. Select only text, so the picture isn't affected.", true);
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
    else if (err === "images") notify("Skipped: this email contains pictures, and rewriting it could remove them. Use \"selection\" on the Hebrew text instead.", true);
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

// Runs when a new email, reply or forward opens: adds the Hebrew font as fallback to the
// draft's font list so Hebrew shows in it while you type. Never blocks anything.
function onNewComposeHandler(event) {
  loadSettings();
  if (!CONFIG.showWhileTyping) return event.completed();
  try {
    var item = Office.context.mailbox.item;
    // scoped = true: read and write only the current reply (bodyMode HostConfig). In conversation
    // view Outlook then returns just the empty reply box, without the quoted thread.
    var run = function (scoped) {
      item.body.getTypeAsync(function (t) {
        if (!ok(t) || t.value !== Office.CoercionType.Html) return event.completed();
        var opts = scoped ? bodyOpts() : {};
        item.body.getAsync(Office.CoercionType.Html, opts, function (g) {
          if (!ok(g)) return event.completed();
          var html = g.value;
          var setOpts = scoped ? bodyOpts({ coercionType: Office.CoercionType.Html }) : { coercionType: Office.CoercionType.Html };
          // Never rewrite pictures, and never rewrite a quoted thread (individual-message view).
          if (hasImage(html) || !isEssentiallyEmpty(tailAfterMarker(html))) return event.completed();
          var out;
          // Case 1: empty draft. A rewrite leaves the cursor at its end, which is where you type.
          if (isEssentiallyEmpty(html)) {
            try { out = addHebrewFallback(html, true); } catch (e) { return event.completed(); }
            if (!out.changed) return event.completed();
            return item.body.setAsync(out.html, setOpts, function () { event.completed(); });
          }
          // Case 2: empty line + text signature. Rewrite without the signature (cursor stays on the
          // empty line), then put the signature back with Outlook's own signature API.
          var parts = splitSignature(html);
          if (!parts || !item.body.setSignatureAsync) return event.completed();
          var rest = parts.before + parts.after;
          if (!isEssentiallyEmpty(rest)) return event.completed();          // you already typed something
          try { out = addHebrewFallback(rest, true); } catch (e) { return event.completed(); }
          if (!out.changed) return event.completed();
          item.body.setAsync(out.html, setOpts, function (w) {
            if (!ok(w)) return event.completed();
            item.body.setSignatureAsync(parts.sig, { coercionType: Office.CoercionType.Html }, function (sg) {
              if (ok(sg)) return event.completed();
              // Signature could not be restored: put the original reply back exactly.
              item.body.setAsync(html, setOpts, function () { event.completed(); });
            });
          });
        });
      });
    };
    var canScope = !!(Office.MailboxEnums && Office.MailboxEnums.BodyMode);
    if (item.getComposeTypeAsync) {
      item.getComposeTypeAsync(function (c) {
        var type = ok(c) && c.value && c.value.composeType;
        if (!type || type === "newMail") return run(false);
        // Replies: only where Outlook can scope to the current reply (new Outlook / web).
        if ((type === "reply" || type === "replyAll") && canScope) return run(true);
        event.completed();                       // forwards, classic Outlook: leave alone
      });
    } else {
      run(false);
    }
  } catch (e) {
    event.completed();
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
      Office.actions.associate("onNewComposeHandler", onNewComposeHandler);
    }
  } catch (e) { /* not available in the settings task pane - harmless */ }
}
if (typeof window !== "undefined") {
  window.fixSelection = fixSelection;
  window.fixMyText = fixMyText;
  window.onMessageSendHandler = onMessageSendHandler;
  window.onNewComposeHandler = onNewComposeHandler;
}
if (typeof module !== "undefined" && module.exports) {
  module.exports = { splitSignature: splitSignature, tailAfterMarker: tailAfterMarker, CODE_VERSION: CODE_VERSION, hasImage: hasImage, isEssentiallyEmpty: isEssentiallyEmpty, transformHtml: transformHtml, addHebrewFallback: addHebrewFallback, CONFIG: CONFIG, loadSettings: loadSettings, cleanFontName: cleanFontName, cleanFontList: cleanFontList };
}
