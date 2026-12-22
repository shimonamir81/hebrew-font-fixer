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

var CODE_VERSION = "1.12";

// ---------------------------------------------------------------- settings
// Defaults. Values saved from the "Hebrew font: settings" panel (roaming settings,
// stored with your mailbox) override these at run time.
var CONFIG = {
  hebrewFont: "Calibri",               // font for Hebrew runs
  hebrewFallback: "Arial, sans-serif", // used by recipients who don't have hebrewFont
  hebrewSizePt: null,                  // e.g. 12 to also force the size; null = keep current size
  applyInReplies: false,               // true = also change your own text in replies (test, off by default)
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
var TAG_SPLIT_RE = /(<!--[\s\S]*?-->|<[^>]*>)/;
// Where the quoted thread starts in Outlook replies/forwards.
var REPLY_MARKER_RE = /\bid\s*=\s*["']?[\w-]*(appendonsend|divRplyFwdMsg|OLK_SRC_BODY_SECTION|mail-editor-reference-message)|\bclass\s*=\s*["']?OutlookMessageHeader/i;

var SETTINGS_NAME = "hffSettings";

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
    var saved = rs && rs.get(SETTINGS_NAME);
    if (!saved) return;
    if (typeof saved === "string") saved = JSON.parse(saved);
    var font = cleanFontName(saved.hebrewFont);
    if (font) CONFIG.hebrewFont = font;
    var fb = cleanFontList(saved.hebrewFallback);
    if (fb) CONFIG.hebrewFallback = fb;
    var size = Number(saved.hebrewSizePt);
    CONFIG.hebrewSizePt = size >= 6 && size <= 72 ? size : null;
    if (typeof saved.applyOnSend === "boolean") CONFIG.applyOnSend = saved.applyOnSend;
    if (typeof saved.applyInReplies === "boolean") CONFIG.applyInReplies = saved.applyInReplies;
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
  var parts = html.split(TAG_SPLIT_RE);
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
  var parts = html.split(TAG_SPLIT_RE);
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
// Pictures stored inside the email (inline attachments, src="cid:...") can break when the body is
// rewritten, so an email holding one is never rewritten. Pictures linked from a web address are
// only a link in the HTML and survive a rewrite, so they no longer block it (v1.7).
// Old-style Outlook attachment URLs (Microsoft hosts, or "attachment" in the address) count as stored.
var MS_HOST_RE = /^https?:\/\/(?:[^\/?#@]*@)?[^\/?#:]*\b(?:office\.net|office\.com|office365\.com|outlook\.com|live\.com|microsoft\.com|sharepoint\.com|onmicrosoft\.com|microsoftonline\.com)(?=[:\/?#]|$)/i;
function imgSrc(tag) {
  var s = /\bsrc\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/i.exec(tag);
  return s ? (s[1] || s[2] || s[3] || "").replace(/&amp;/g, "&").trim() : "";
}
function hostOf(url) {
  var m = /^https?:\/\/(?:[^\/?#@]*@)?([^\/?#:]+)/i.exec(url);
  return m ? m[1].toLowerCase() : "";
}
/** List every picture: { kind, host } with kind = linked | stored | data | outlook | other. */
function imageInfo(html) {
  var list = [], re = /<img\b[^>]*>/gi, m;
  while ((m = re.exec(html))) {
    var src = imgSrc(m[0]), kind;
    if (/^cid:/i.test(src)) kind = "stored";
    else if (/^data:/i.test(src)) kind = "data";
    else if (/^https?:\/\//i.test(src)) kind = MS_HOST_RE.test(src) || /attachment/i.test(src) ? "outlook" : "linked";
    else kind = "other";
    list.push({ kind: kind, host: kind === "linked" || kind === "outlook" ? hostOf(src) : "" });
  }
  var vml = html.match(/<v:imagedata\b|<v:image\b/gi) || [];
  for (var i = 0; i < vml.length; i++) list.push({ kind: "other", host: "" });
  // cid: used outside <img> (e.g. a background picture)
  if (/\bcid:/i.test(html.replace(/<img\b[^>]*>/gi, ""))) list.push({ kind: "stored", host: "" });
  return list;
}
// Any picture at all (used to decide whether a draft is empty).
function hasImage(html) {
  return imageInfo(html).length > 0;
}
// A picture that a rewrite could damage: anything except a plain web link.
function hasBlockingImage(html) {
  var l = imageInfo(html);
  for (var i = 0; i < l.length; i++) if (l[i].kind !== "linked") return true;
  return false;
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
  var parts = html.split(TAG_SPLIT_RE), acc = "", on = false;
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


// ---------------------------------------------------------------- "Check this email" (settings pane)
var KIND_TEXT = {
  linked: "linked from a web address",
  stored: "stored inside the email",
  data: "stored inside the email (embedded data)",
  outlook: "stored inside the email (Outlook attachment link)",
  other: "stored inside the email (other format)"
};
/** Plain-language report on what the add-in sees in a draft. Returns { verdict, ok, lines[] }. */
function diagnoseHtml(html) {
  var parts = splitSignature(html);
  var sigImgs = parts ? imageInfo(parts.sig) : [];
  var allImgs = imageInfo(html);
  var lines = [];
  lines.push("Signature block: " + (parts ? "found" : "not found"));
  if (!allImgs.length) lines.push("Pictures: none");
  for (var i = 0; i < allImgs.length; i++) {
    lines.push("Picture " + (i + 1) + ": " + KIND_TEXT[allImgs[i].kind] + (allImgs[i].host ? " (" + allImgs[i].host + ")" : ""));
  }
  if (parts) {
    var sl = sigImgs.length, sb = 0;
    for (var j = 0; j < sl; j++) if (sigImgs[j].kind !== "linked") sb++;
    lines.push("In the signature: " + sl + " picture(s), " + (sl - sb) + " linked, " + sb + " stored");
  }
  var blocking = hasBlockingImage(html);
  var verdict = blocking
    ? "The add-in skips this email to protect its pictures. Only the Selection button works here."
    : allImgs.length
      ? "All pictures are linked, so the add-in processes this email normally."
      : "No pictures, so the add-in processes this email normally.";
  return { verdict: verdict, ok: !blocking, lines: lines };
}

// ---------------------------------------------------------------- Outlook plumbing
function notify(text, isError, done) {
  // Outlook throws on messages over 150 characters.
  text = String(text);
  if (text.length > 150) text = text.slice(0, 147) + "...";
  var msg = isError
    ? { type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage, message: text }
    : {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: text,
        icon: CONFIG.notificationIcon,
        persistent: false
      };
  Office.context.mailbox.item.notificationMessages.replaceAsync("hebrewFontFixer", msg, done || function () {});
}

function ok(r) {
  return r.status === Office.AsyncResultStatus.Succeeded;
}

/** Shared by the "my text" button and the on-send handler. done(err, changedCount) */
// v1.10: whole-body rewrites are allowed in brand-new emails only. In replies, new Outlook dropped the
// message history from the sent email after such a rewrite. Anything uncertain counts as a reply.
function ifNewMail(item, yes, no) {
  if (item.inReplyTo || !item.getComposeTypeAsync) return no();
  item.getComposeTypeAsync(function (c) {
    if (ok(c) && c.value && c.value.composeType === "newMail") yes(); else no();
  });
}

function processWholeBody(done) {
  loadSettings();
  var item = Office.context.mailbox.item;
  ifNewMail(item, function () { rewriteNewMail(item, done); }, function () {
    if (!CONFIG.applyInReplies || !item.getComposeTypeAsync) return done("reply", 0);
    item.getComposeTypeAsync(function (c) {
      var type = ok(c) && c.value && c.value.composeType;
      if (type === "reply" || type === "replyAll") rewriteReply(item, done); else done("reply", 0);
    });
  });
}

function visibleText(html) {
  return html.replace(/<(head|style|script|title)\b[\s\S]*?<\/\1>/gi, "").replace(/<!--[\s\S]*?-->/g, "")
             .replace(/<[^>]*>/g, "").replace(/&nbsp;|&#160;|&#xa0;|\s|\u00A0|\u200B/gi, "");
}
// The earlier messages are still there: marker present and at least 95% of their visible text.
function historyIntact(before, after) {
  var a = visibleText(tailAfterMarker(before)), b = visibleText(tailAfterMarker(after));
  return a.length > 0 && b.length >= a.length * 0.95;
}

// v1.11 (opt-in): read the WHOLE email, change only the text above the history marker, and write the
// whole email back. Leaves the reply alone if the history can't be found. Afterwards it reads the email
// again; if history is missing it restores the original, and reports "history" if even that failed.
function rewriteReply(item, done) {
  var html = Office.CoercionType.Html;
  var full = function (o) {
    if (Office.MailboxEnums && Office.MailboxEnums.BodyMode) o.bodyMode = Office.MailboxEnums.BodyMode.FullBody;
    return o;
  };
  item.body.getTypeAsync(function (t) {
    if (!ok(t)) return done(t.error.message, 0);
    if (t.value !== html) return done("plain", 0);
    item.body.getAsync(html, full({}), function (g) {
      if (!ok(g)) return done(g.error.message, 0);
      var original = g.value, tail = tailAfterMarker(original);
      if (!visibleText(tail)) return done("nohistory", 0);
      if (hasBlockingImage(original)) return done("images", 0);
      var out;
      try {
        var r = transformHtml(original, true), fb = addHebrewFallback(r.html, true);
        out = { html: fb.html, changed: r.changed + fb.changed };
      } catch (e) { return done(String(e), 0); }
      if (!out.changed) return done(null, 0);
      if (tailAfterMarker(out.html) !== tail) return done("nohistory", 0);   // history must be identical
      item.body.setAsync(out.html, full({ coercionType: html }), function (w) {
        item.body.getAsync(html, full({}), function (v) {
          if (ok(v) && historyIntact(original, v.value)) return done(ok(w) ? null : w.error.message, ok(w) ? out.changed : 0);
          item.body.setAsync(original, full({ coercionType: html }), function () {
            item.body.getAsync(html, full({}), function (z) {
              done(ok(z) && historyIntact(original, z.value) ? "restored" : "history", 0);
            });
          });
        });
      });
    });
  });
}

function rewriteNewMail(item, done) {
  item.body.getTypeAsync(function (t) {
    if (!ok(t)) return done(t.error.message, 0);
    if (t.value !== Office.CoercionType.Html) return done("plain", 0);
    item.body.getAsync(Office.CoercionType.Html, {}, function (g) {
      if (!ok(g)) return done(g.error.message, 0);
      // Second check: a quoted thread in the body means this is a reply or forward after all.
      if (tailAfterMarker(g.value)) return done("reply", 0);
      if (hasBlockingImage(g.value)) return done("images", 0);
      var out;
      try {
        out = transformHtml(g.value, true);
        var fb = addHebrewFallback(out.html, true);
        out = { html: fb.html, changed: out.changed + fb.changed };
      } catch (e) { return done(String(e), 0); }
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
      if (hasBlockingImage(data)) {
        notify("The selection includes a picture stored in the email. Select only text, so the picture isn't affected.", true);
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
  var ended = false;
  var end = function () { if (!ended) { ended = true; event.completed(); } };
  processWholeBody(function (err, n) {
    if (err === "plain") notify("This message is in plain text. Switch it to HTML first.", true, end);
    else if (err === "reply") notify("Not available in replies and forwards, to protect the message history. Select your Hebrew text and use \"Selection\" instead.", true, end);
    else if (err === "nohistory") notify("Skipped: the earlier messages couldn't be found in this reply, so nothing was changed.", true, end);
    else if (err === "restored") notify("Outlook dropped the message history, so your original reply was put back. Nothing was changed.", true, end);
    else if (err === "history") notify("The message history may be missing from this reply. Don't send it: discard this draft and reply again.", true, end);
    else if (err === "images") notify("Skipped: this email or thread has embedded pictures that could be lost. Select your Hebrew text and use \"Selection\" instead.", true, end);
    else if (err) notify("Could not update the message: " + err, true, end);
    else if (!n) notify("Nothing to change - no Hebrew in your text, or it already uses " + CONFIG.hebrewFont + ".", false, end);
    else notify("Applied " + CONFIG.hebrewFont + " to " + n + " Hebrew run(s).", false, end);
  });
}

// Runs on Send. It never blocks a message: any problem means "send as is".
function onMessageSendHandler(event) {
  loadSettings();
  if (!CONFIG.applyOnSend) return event.completed({ allowEvent: true });
  try {
    processWholeBody(function (err) {
      if (err === "history") return event.completed({ allowEvent: false, errorMessage: "The earlier messages may be missing from this reply. Don't send it: discard this draft, reply again, and turn off \"Also apply in my replies\" in Hebrew font: settings." });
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
          if (hasBlockingImage(html) || !isEssentiallyEmpty(tailAfterMarker(html))) return event.completed();
          var out;
          // v1.8: tell the user the outcome, then finish (the bar must be shown before the runtime closes).
          var READY = "Hebrew font ready: Hebrew you type now shows in " + CONFIG.hebrewFont + ".";
          var TYPED = "Hebrew font while typing was skipped because you started typing first. " + CONFIG.hebrewFont + (CONFIG.applyOnSend ? " is still applied when you click Send." : " can be applied with the My text button.");
          var finish = function (text) {
            if (!text) return event.completed();
            try { notify(text, false, function () { event.completed(); }); } catch (e) { event.completed(); }
          };
          // Case 1: empty draft. A rewrite leaves the cursor at its end, which is where you type.
          if (isEssentiallyEmpty(html)) {
            try { out = addHebrewFallback(html, true); } catch (e) { return event.completed(); }
            if (!out.changed) return event.completed();
            return item.body.setAsync(out.html, setOpts, function (w) { finish(ok(w) ? READY : null); });
          }
          // Case 2: empty line + signature. Rewrite without the signature (cursor stays on the
          // empty line), then put the signature back with Outlook's own signature API.
          var parts = splitSignature(html);
          var rest = parts ? parts.before + parts.after : html;
          if (!isEssentiallyEmpty(rest)) return finish(TYPED);                // you already typed something
          if (!parts || !item.body.setSignatureAsync) return event.completed();
          try { out = addHebrewFallback(rest, true); } catch (e) { return event.completed(); }
          if (!out.changed) return event.completed();
          item.body.setAsync(out.html, setOpts, function (w) {
            if (!ok(w)) return event.completed();
            item.body.setSignatureAsync(parts.sig, { coercionType: Office.CoercionType.Html }, function (sg) {
              if (ok(sg)) return finish(READY);
              // Signature could not be restored: put the original reply back exactly.
              item.body.setAsync(html, setOpts, function () { event.completed(); });
            });
          });
        });
      });
    };
    // Replies and forwards are never touched when they open (v1.9): it cost them their history.
    ifNewMail(item, function () { run(false); }, function () { event.completed(); });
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
  module.exports = { historyIntact: historyIntact, imageInfo: imageInfo, hasBlockingImage: hasBlockingImage, diagnoseHtml: diagnoseHtml, splitSignature: splitSignature, tailAfterMarker: tailAfterMarker, CODE_VERSION: CODE_VERSION, hasImage: hasImage, isEssentiallyEmpty: isEssentiallyEmpty, transformHtml: transformHtml, addHebrewFallback: addHebrewFallback, CONFIG: CONFIG, loadSettings: loadSettings, cleanFontName: cleanFontName, cleanFontList: cleanFontList };
}
