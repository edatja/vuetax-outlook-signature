// VueTax signature on send.
// Runs when you click Send (Outlook Smart Alerts, OnMessageSend, SendMode=PromptUser).
// 1. Reads the body as HTML.
// 2. Looks only at the part you wrote: everything above the quoted thread.
// 3. If that part has no signature, inserts signature.html there (above the quoted thread,
//    or at the end of a new email) and adds logo.png as an inline attachment
//    (cid:vuetax-logo.png), then lets the email send.
// Anything unexpected: Outlook asks "Send anyway / Don't send", so you can always send.
// VUETAX_SIGNATURE_HTML and VUETAX_LOGO_BASE64 are prepended by build.js.

var VUETAX_LOGO_NAME = "vuetax-logo.png";
var VUETAX_WATCHDOG_MS = 12000;

// ---------- pure helpers (unit-tested in test/test.js) ----------

// Index of the <body ...> content start, or 0 if there is no <body> tag.
function vtBodyStart(html) {
  var m = /<body\b[^>]*>/i.exec(html);
  return m ? m.index + m[0].length : 0;
}

// Index of the </body> tag, or html.length.
function vtBodyEnd(html) {
  var i = html.toLowerCase().lastIndexOf("</body>");
  return i >= 0 ? i : html.length;
}

// Start of the nearest block tag (<div, <p, <hr, <table) at or before pos, if only tags
// and whitespace lie between that tag and pos. Used to back up to the start of a header block.
function vtBackUpToBlockStart(html, pos, floor) {
  var best = pos;
  var i = pos;
  for (var guard = 0; guard < 12; guard++) {
    var lt = html.lastIndexOf("<", i - 1);
    if (lt < floor || lt < 0) break;
    var between = html.slice(lt, best);
    // stop if there is visible text between the tag start and what we already have
    if (/>[^<]*[^\s<][^<]*</.test(between.replace(/&nbsp;/gi, " ") + "<")) break;
    var tag = /^<\/?([a-z0-9]+)/i.exec(html.slice(lt, lt + 12));
    if (!tag) break;
    var name = tag[1].toLowerCase();
    var closing = html.charAt(lt + 1) === "/";
    if (closing) break; // previous element ended: the block starts after it
    if (["div", "p", "hr", "table", "tbody", "tr", "td", "span", "b", "font", "strong"].indexOf(name) < 0) break;
    best = lt;
    i = lt;
  }
  return best;
}

// Where the quoted thread starts, as an index into html, or -1 if none.
function vtFindQuoteStart(html) {
  var start = vtBodyStart(html);
  var region = html.slice(start);
  var candidates = [];

  // Outlook on the web / new Outlook: placeholder above the reply header
  var m = /<div\b[^>]*\bid\s*=\s*["']?appendonsend["'\s>]/i.exec(region);
  if (m) candidates.push(start + m.index);

  // Outlook reply/forward header (also x_divRplyFwdMsg inside older quoted mails)
  m = /<div\b[^>]*\bid\s*=\s*["']?(?:x_)*divRplyFwdMsg["'\s>]/i.exec(region);
  if (m) {
    var at = start + m.index;
    // include the <hr> separator Outlook puts right above it
    var hr = html.lastIndexOf("<hr", at);
    if (hr >= start && /^<hr\b[^>]*>\s*$/i.test(html.slice(hr, at))) at = hr;
    candidates.push(at);
  }

  // "____" separator line (classic Outlook)
  m = /_{10,}/.exec(region);
  if (m) candidates.push(vtBackUpToBlockStart(html, start + m.index, start));

  // From: ... Sent: (or Date:) header block
  var re = /From:/g;
  var fm;
  while ((fm = re.exec(region))) {
    var after = region.slice(fm.index, fm.index + 1500).replace(/<[^>]*>/g, " ");
    if (/^From:[\s\S]{1,400}?\b(Sent|Date):/.test(after)) {
      candidates.push(vtBackUpToBlockStart(html, start + fm.index, start));
      break;
    }
  }

  if (!candidates.length) return -1;
  return Math.min.apply(null, candidates);
}

// Visible text of an HTML fragment, with entities that matter here decoded.
function vtText(fragment) {
  return fragment
    .replace(/<(style|script)\b[\s\S]*?<\/\1>/gi, " ")
    .replace(/<[^>]*>/g, " ")
    .replace(/&middot;|&#183;|&#xb7;/gi, "·")
    .replace(/&nbsp;|&#160;|&#xa0;| /gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/\s+/g, " ");
}

// Inner HTML of the element whose start tag begins at tagStart (matches nested tags of the same name).
function vtElementInner(html, tagStart) {
  var open = /^<([a-z0-9]+)\b[^>]*>/i.exec(html.slice(tagStart));
  if (!open) return "";
  var end = vtElementEnd(html, tagStart);
  var close = html.lastIndexOf("</", end - 1);
  return html.slice(tagStart + open[0].length, end === html.length ? end : close);
}

// Index just after the closing tag of the element whose start tag begins at tagStart
// (matches nested tags of the same name), or html.length if it is never closed.
function vtElementEnd(html, tagStart) {
  var open = /^<([a-z0-9]+)\b[^>]*>/i.exec(html.slice(tagStart));
  if (!open) return tagStart;
  var name = open[1].toLowerCase();
  var re = new RegExp("<(/?)" + name + "\\b[^>]*>", "gi");
  re.lastIndex = tagStart + open[0].length;
  var depth = 1, m;
  while ((m = re.exec(html))) {
    if (m[0].slice(-2) === "/>") continue;
    depth += m[1] ? -1 : 1;
    if (depth === 0) return m.index + m[0].length;
  }
  return html.length;
}

// True if an HTML fragment shows nothing: no text, no picture (only tags, <br>, spaces).
function vtIsBlank(fragment) {
  return !/<img\b/i.test(fragment) && vtText(fragment).replace(/\u00a0/g, " ").trim() === "";
}

// Your part of the email, tidied before the signature goes under it:
// - empty Outlook signature blocks (left when you delete the auto-signature) are removed;
// - blank lines at the very end (<div><br></div>, Word's <p><o:p>&nbsp;</o:p></p>) are removed,
//   so the signature always sits exactly one blank line under your text.
function vtTidyMine(mine) {
  var re = /<[a-z0-9]+\b[^>]*\bid\s*=\s*["']?(?:x_)*Signature["'\s>]/g;
  var m, out = "", from = 0;
  while ((m = re.exec(mine))) {
    if (m.index < from) continue;
    var end = vtElementEnd(mine, m.index);
    if (vtIsBlank(mine.slice(m.index, end))) {
      out += mine.slice(from, m.index);
      from = end;
      re.lastIndex = end;
    }
  }
  out += mine.slice(from);
  var blankTail = /<(div|p)\b[^>]*>(?:\s|&nbsp;|&#160;|<br\b[^>]*>|<o:p>(?:\s|&nbsp;)*<\/o:p>|<span\b[^>]*>(?:\s|&nbsp;|<br\b[^>]*>)*<\/span>)*<\/\1>\s*$/i;
  for (var guard = 0; guard < 20; guard++) {
    var t = blankTail.exec(out);
    if (!t || t.index === 0 && vtIsBlank(out)) break;
    out = out.slice(0, t.index);
  }
  return out;
}

// Does this (your-part-only) fragment already contain a signature?
// Outlook's own id="Signature" block counts only if it has text or a picture in it: when you
// delete Outlook's automatic signature, an empty <div id="Signature"> is left behind.
// Outlook prefixes ids with "x_" (once per round trip) when a block is copied from an
// earlier message, so x_Signature and x_x_vuetax-sig count too.
function vtHasSignature(fragment) {
  if (/\bid\s*=\s*["']?(?:x_)*vuetax-sig["'\s>]/.test(fragment)) return true;
  var re = /<[a-z0-9]+\b[^>]*\bid\s*=\s*["']?(?:x_)*Signature["'\s>]/g;
  var m;
  while ((m = re.exec(fragment))) {
    var inner = vtElementInner(fragment, m.index);
    if (/<img\b/i.test(inner) || vtText(inner).trim() !== "") return true;
  }
  return /Founder\s*·\s*Enrolled Agent/i.test(vtText(fragment));
}

// Decide what to do. Returns { action: "skip" } or { action: "insert", html: newHtml }.
function vtPlan(html, signatureHtml) {
  var bodyStart = vtBodyStart(html);
  var quote = vtFindQuoteStart(html);
  var insertAt = quote >= 0 ? quote : vtBodyEnd(html);
  var mine = html.slice(bodyStart, insertAt);
  if (vtHasSignature(mine)) return { action: "skip" };
  var tidy = vtTidyMine(mine);
  var block = "<div><br></div>" + signatureHtml;
  return {
    action: "insert",
    html: html.slice(0, bodyStart) + tidy + block + html.slice(insertAt),
    insertAt: bodyStart + tidy.length,
  };
}

// ---------- Outlook handler ----------

function onMessageSendHandler(event) {
  var finished = false;
  var item = Office.context.mailbox.item;
  var addedAttachmentId = null;

  function finish(ok, why) {
    if (finished) return;
    finished = true;
    clearTimeout(watchdog);
    if (ok) {
      event.completed({ allowEvent: true });
    } else {
      event.completed({
        allowEvent: false,
        errorMessage:
          "The VueTax signature could not be added (" + String(why).slice(0, 200) +
          "). Choose Send Anyway to send without it, or Don't Send to add it yourself.",
      });
    }
  }
  function fail(why) {
    if (addedAttachmentId) {
      var id = addedAttachmentId;
      addedAttachmentId = null;
      item.removeAttachmentAsync(id, function () { finish(false, why); });
    } else {
      finish(false, why);
    }
  }
  var watchdog = setTimeout(function () { fail("timed out"); }, VUETAX_WATCHDOG_MS);

  try {
    item.body.getAsync(Office.CoercionType.Html, function (got) {
      if (got.status !== Office.AsyncResultStatus.Succeeded) return fail("read body: " + got.error.message);
      var plan;
      try {
        plan = vtPlan(got.value, VUETAX_SIGNATURE_HTML);
      } catch (e) {
        return fail("plan: " + e.message);
      }
      if (plan.action === "skip") return finish(true);

      item.addFileAttachmentFromBase64Async(VUETAX_LOGO_BASE64, VUETAX_LOGO_NAME, { isInline: true }, function (att) {
        if (att.status !== Office.AsyncResultStatus.Succeeded) return fail("logo: " + att.error.message);
        addedAttachmentId = att.value;
        item.body.setAsync(plan.html, { coercionType: Office.CoercionType.Html }, function (set) {
          if (set.status !== Office.AsyncResultStatus.Succeeded) return fail("write body: " + set.error.message);
          addedAttachmentId = null;
          finish(true);
        });
      });
    });
  } catch (e) {
    fail(e.message);
  }
}

if (typeof Office !== "undefined") {
  // Office.js must be told the page is ready, or Outlook never hands it the Send event.
  if (Office.onReady) Office.onReady(function () {});
  if (Office.actions) Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}
if (typeof module !== "undefined" && module.exports) {
  module.exports = { vtFindQuoteStart: vtFindQuoteStart, vtHasSignature: vtHasSignature, vtPlan: vtPlan, vtText: vtText, vtTidyMine: vtTidyMine };
}
