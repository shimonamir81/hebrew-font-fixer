/*
 * Send Font - Outlook add-in.
 * When you click Send, your own text (above the earlier messages) is set to one font.
 * Rules: nothing runs before Send; the email is written once at most; everything from the first
 * earlier message down is written back exactly as it was read; the result is checked before it goes out.
 * Runs entirely inside Outlook. No email content is stored or sent anywhere.
 */
var VERSION = "2.1";
var SETTINGS_NAME = "sendFont";
var CONFIG = { enabled: true, font: "Calibri", skip: [] };
var FALLBACK = "Arial, sans-serif";

// Where the earlier messages start (web / new Outlook, Mac and mobile).
var MARKER_RE = /\bid\s*=\s*["']?[\w-]*(?:appendonsend|divRplyFwdMsg|OLK_SRC_BODY_SECTION|mail-editor-reference-message)|\bclass\s*=\s*["']?OutlookMessageHeader/i;
var SIGNATURE_RE = /^<(?:div|table)\b[^>]*\bid\s*=\s*["']?[\w-]*Signature["'\s>]/i;
var SYMBOL_RE = /wingdings|webdings|symbol|emoji/i;      // changing these would turn icons into letters
var VOID_RE = /^(?:area|base|br|col|embed|hr|img|input|link|meta|param|source|track|wbr)$/;
var RAW_RE = /^(?:head|style|script|title)$/;
var SPLIT_RE = /(<!--[\s\S]*?-->|<(?:[^>"']|"[^"]*"|'[^']*')*>)/;

// ---------------------------------------------------------------------------------- settings
function cleanFont(v) {
  return String(v || "").replace(/[^A-Za-z0-9\u00C0-\u024F\u0590-\u05FF _-]/g, "").replace(/\s+/g, " ").trim().slice(0, 64);
}
function loadConfig() {
  try {
    var s = Office.context.roamingSettings.get(SETTINGS_NAME);
    if (!s) return;
    if (typeof s.enabled === "boolean") CONFIG.enabled = s.enabled;
    if (cleanFont(s.font)) CONFIG.font = cleanFont(s.font);
    if (s.skip && s.skip.length) CONFIG.skip = s.skip;
    CONFIG.last = s.last;
  } catch (e) { /* defaults */ }
}
function storeConfig(done) {
  try {
    var rs = Office.context.roamingSettings;
    rs.set(SETTINGS_NAME, { enabled: CONFIG.enabled, font: CONFIG.font, skip: CONFIG.skip.slice(-20), last: CONFIG.last });
    rs.saveAsync(function (r) { if (done) done(r); });
  } catch (e) { if (done) done(null); }
}

// ---------------------------------------------------------------------------------- the font change
function tagName(t) { var m = /^<\/?([a-zA-Z0-9:]+)/.exec(t); return m ? m[1].toLowerCase() : ""; }

/** Read the structure: tokens, index of the first earlier message, tags still open there, signature range. */
function analyse(html) {
  var tok = html.split(SPLIT_RE), stack = [], raw = null, end = -1, sigFrom = -1, sigTo = -1, sigDepth = -1;
  for (var i = 1; i < tok.length; i += 2) {
    var t = tok[i];
    if (t.charAt(1) === "!" || t.charAt(1) === "?") continue;
    var n = tagName(t), close = t.charAt(1) === "/";
    if (raw) { if (close && n === raw) raw = null; continue; }
    if (!close && RAW_RE.test(n)) { raw = n; continue; }
    if (close) {
      for (var j = stack.length - 1; j >= 0; j--) if (stack[j].n === n) { stack.length = j; break; }
      if (sigDepth >= 0 && sigTo < 0 && stack.length <= sigDepth) sigTo = i;
      continue;
    }
    if (MARKER_RE.test(t)) { end = i; break; }
    if (sigFrom < 0 && SIGNATURE_RE.test(t)) { sigFrom = i; sigDepth = stack.length; }
    if (!VOID_RE.test(n) && !/\/>$/.test(t)) stack.push({ n: n, i: i });
  }
  var open = {};
  if (end >= 0) for (var k = 0; k < stack.length; k++) open[stack[k].i] = true;
  if (sigFrom >= 0 && sigTo < 0) sigFrom = -1;           // unbalanced: not a usable signature block
  return { tok: tok, end: end, open: open, sigFrom: sigFrom, sigTo: sigTo };
}

/** Set the font on one tag. Returns { tag, sets } - sets = this tag now decides the font of its text. */
function fontOnTag(tag, font) {
  var sets = false, symbol = false;
  var out = tag.replace(/(\sstyle\s*=\s*)(?:"([^"]*)"|'([^']*)')/i, function (all, pre, dq, sq) {
    var q = dq !== undefined ? '"' : "'", css = (dq !== undefined ? dq : sq).replace(/&quot;/g, "\u0001").replace(/&#39;/g, "\u0002");
    if (!/(?:^|;)\s*(?:font-family|font)\s*:/i.test(css)) return all;
    if (SYMBOL_RE.test(css)) { symbol = true; return all; }
    sets = true;
    var list = (q === '"' ? "'" + font + "'" : '"' + font + '"') + ", " + FALLBACK;
    css = css.replace(/(^|;)\s*(?:mso-[\w-]*font-family|font-family)\s*:[^;]*/gi, "$1").replace(/;{2,}/g, ";").replace(/^;|;\s*$/g, "");
    return pre + q + (css ? css + ";" : "").replace(/\u0001/g, "&quot;").replace(/\u0002/g, "&#39;") + "font-family:" + list + q;
  });
  out = out.replace(/^(<font\b[^>]*?\sface\s*=\s*)(?:"([^"]*)"|'([^']*)'|([^\s>]+))/i, function (all, pre, a, b, c) {
    if (SYMBOL_RE.test(a || b || c || "")) { symbol = true; return all; }
    sets = true;
    return pre + '"' + font + ", " + FALLBACK + '"';
  });
  return { tag: out, sets: sets, symbol: symbol };
}

/**
 * Change only the user's own text. Tags that also contain the earlier messages are left alone (changing
 * them would restyle the history), and text that no tag gives a font is wrapped in a span.
 */
function changeFont(html, font) {
  var a = analyse(html), tok = a.tok, end = a.end < 0 ? tok.length : a.end, stack = [], raw = null;
  for (var i = 0; i < end; i++) {
    var t = tok[i];
    if (!t) continue;
    var inSig = a.sigFrom >= 0 && i >= a.sigFrom && i <= a.sigTo;
    if (i % 2 === 0) {
      if (raw || inSig || !/[^\s\u00A0\u200B]/.test(t.replace(/&nbsp;/g, ""))) continue;
      var top = stack.length ? stack[stack.length - 1] : null;
      if (!top || !top.font) tok[i] = "<span style=\"font-family:'" + font + "', " + FALLBACK + "\">" + t + "</span>";
      continue;
    }
    if (t.charAt(1) === "!" || t.charAt(1) === "?") continue;
    var n = tagName(t), close = t.charAt(1) === "/";
    if (raw) { if (close && n === raw) raw = null; continue; }
    if (!close && RAW_RE.test(n)) { raw = n; continue; }
    if (close) {
      for (var j = stack.length - 1; j >= 0; j--) if (stack[j].n === n) { stack.length = j; break; }
      continue;
    }
    var parent = stack.length ? stack[stack.length - 1].font : false, has = parent;
    if (a.open[i]) has = false;
    else if (!inSig) {
      var r = fontOnTag(t, font);
      tok[i] = r.tag;
      if (r.sets || r.symbol) has = true;
    }
    if (!VOID_RE.test(n) && !/\/>$/.test(t)) stack.push({ n: n, font: has });
  }
  return tok.join("");
}

// ---------------------------------------------------------------------------------- checks
function historyOf(html) { var a = analyse(html); return a.end < 0 ? "" : a.tok.slice(a.end).join(""); }
function textOf(html) {
  return html.replace(/<!--[\s\S]*?-->/g, "").replace(/<(head|style|script|title)\b[\s\S]*?<\/\1\s*>/gi, "")
    .replace(/<(?:[^>"']|"[^"]*"|'[^']*')*>/g, "")
    .replace(/&nbsp;/g, " ").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, function (m, h) { return String.fromCharCode(parseInt(h, 16)); })
    .replace(/&#(\d+);/g, function (m, d) { return String.fromCharCode(+d); })
    .replace(/&amp;/g, "&").replace(/[\s\u00A0\u200B\u200E\u200F\uFEFF]/g, "");
}
function picturesOf(html) {
  var list = [], re = /<img\b(?:[^>"']|"[^"]*"|'[^']*')*>/gi, m;
  while ((m = re.exec(html))) {
    var s = /\ssrc\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/i.exec(m[0]);
    list.push(s ? (s[1] || s[2] || s[3] || "").replace(/&amp;/g, "&") : "");
  }
  return list;
}
// Outlook's picture bug turns "cid:abc" into "cid:Local.ContentId.blob:..." or "blob:https://...".
function unsettled(src) { return /blob:|Local\.ContentId/i.test(src); }

// A picture kept inside the email (anything but a plain web link). Outlook damages these when an add-in
// writes the body, so since 2.1 an email that has one is never written.
function embedded(src) {
  return !/^https?:\/\//i.test(src) || /attachment/i.test(src) ||
    /^https?:\/\/[^\/?#]*\b(?:office\.net|office\.com|office365\.com|outlook\.com|live\.com|sharepoint\.com)(?=[:\/?#]|$)/i.test(src);
}
function hasEmbedded(html) {
  return picturesOf(html).some(embedded) || /\bcid:|<v:image/i.test(html.replace(/<img\b(?:[^>"']|"[^"]*"|'[^']*')*>/gi, ""));
}

/** null when the email Outlook now holds is the one we meant to write; otherwise what went wrong. */
function problem(before, now) {
  var ha = textOf(historyOf(before)), hb = textOf(historyOf(now));
  if (ha && hb.length < ha.length * 0.998) return "history";
  var a = textOf(before), b = textOf(now);
  if (a !== b && Math.abs(a.length - b.length) > Math.max(2, a.length * 0.002)) return "text";
  var p = picturesOf(before), q = picturesOf(now);
  if (p.length !== q.length) return "pictures";
  for (var i = 0; i < p.length; i++) {
    if (unsettled(q[i])) return "pictures";
    if (/^cid:/i.test(p[i]) && p[i] !== q[i]) return "pictures";
  }
  return null;
}

// ---------------------------------------------------------------------------------- Outlook
function good(r) { return r && r.status === Office.AsyncResultStatus.Succeeded; }
function whole(o) {                                       // always the whole email, never just the reply
  try { if (Office.MailboxEnums.BodyMode) o.bodyMode = Office.MailboxEnums.BodyMode.FullBody; } catch (e) { /* n/a */ }
  return o;
}

/** done(code, info). Codes: changed, same, plain, nomarker, embedded, skipped, readfail, and damaged. */
function run(item, done) {
  var HTML = Office.CoercionType.Html;
  var read = function (cb) { item.body.getAsync(HTML, whole({}), function (r) { cb(good(r) ? r.value : null); }); };
  if (item.conversationId && CONFIG.skip.indexOf(item.conversationId) >= 0) return done("skipped");
  item.body.getTypeAsync(function (t) {
    if (!good(t)) return done("readfail");
    if (t.value !== HTML) return done("plain");
    kind(function (type) {
      (function start() {
        read(function (before) {
          if (before === null) return done("readfail");
          var history = textOf(historyOf(before)).length > 0;
          var info = { type: type, pictures: picturesOf(before).length, history: history };
          if (hasEmbedded(before)) return done("embedded", info);
          if (!history && type !== "newMail") return done("nomarker", info);
          var after = changeFont(before, CONFIG.font);
          if (after === before) return done("same", info);
          // Safety: only fonts above the earlier messages may differ.
          if (historyOf(after) !== historyOf(before) || textOf(after) !== textOf(before)) return done("nomarker", info);
          var began = Date.now();
          item.body.setAsync(after, whole({ coercionType: HTML }), function () { check(before, null, began, info); });
        });
      })();
    });
  });
  function kind(cb) {
    if (!item.getComposeTypeAsync) return cb(item.inReplyTo ? "reply" : "unknown");
    item.getComposeTypeAsync(function (c) {
      var v = good(c) && c.value && c.value.composeType;
      cb(v === "newMail" && item.inReplyTo ? "reply" : v || "unknown");
    });
  }
  // Read back until two reads in a row agree (Outlook can keep editing the body for a moment).
  function check(before, previous, began, info) {
    setTimeout(function () {
      read(function (now) {
        var wrong = now === null ? "text" : problem(before, now), late = Date.now() - began > 3500;
        if (!wrong && (now === previous || late)) { info.ms = Date.now() - began; return done("changed", info); }
        if (wrong && late) { info.wrong = wrong; return done("damaged", info); }
        check(before, now, began, info);
      });
    }, 300);
  }
}

var STOP = {
  pictures: "Outlook damaged a picture in this thread while the font was being set.",
  history: "Outlook dropped earlier messages from this thread while the font was being set.",
  text: "Outlook lost part of this email while the font was being set."
};
function onMessageSend(event) {
  var over = false;
  var finish = function (o) { if (!over) { over = true; event.completed(o); } };
  try {
    loadConfig();
    if (!CONFIG.enabled) return finish({ allowEvent: true });
    var item = Office.context.mailbox.item;
    run(item, function (code, info) {
      CONFIG.last = { at: new Date().toISOString(), code: code, info: info || {}, font: CONFIG.font, v: VERSION };
      var result = { allowEvent: true };
      if (code === "damaged") {
        if (item.conversationId) CONFIG.skip.push(item.conversationId);   // the next reply here goes out untouched
        result = { allowEvent: false, errorMessage: STOP[info.wrong] + " Choose Don't Send, copy your text, discard this draft and reply again. The new reply will be sent without a font change." };
      }
      storeConfig(function () { finish(result); });
      setTimeout(function () { finish(result); }, 1500);
    });
  } catch (e) { finish({ allowEvent: true }); }
}

if (typeof Office !== "undefined") {
  if (Office.onReady) Office.onReady(function () {});
  try { Office.actions.associate("onMessageSend", onMessageSend); } catch (e) { /* settings pane */ }
}
if (typeof module !== "undefined" && module.exports) {
  module.exports = { changeFont: changeFont, historyOf: historyOf, textOf: textOf, picturesOf: picturesOf, problem: problem };
}
