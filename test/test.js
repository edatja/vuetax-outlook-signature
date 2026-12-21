// Unit tests for the signature placement logic. Run: node test/test.js
const assert = require("assert");
const fs = require("fs");
const path = require("path");
const { vtPlan, vtHasSignature, vtFindQuoteStart } = require("../src/launchevent.js");

const SIG = fs.readFileSync(path.join(__dirname, "..", "signature.html"), "utf8").replace(/<!--[\s\S]*?-->/g, "").trim();
const wrap = (b) => '<html><head><meta charset="utf-8"></head><body><div class="elementToProof">' + b + "</div></body></html>";
let n = 0;
function t(name, fn) { fn(); n++; console.log("ok - " + name); }

const oldSigQuoted =
  '<div id="x_vuetax-sig"><table><tr><td>Founder &middot; Enrolled Agent</td></tr></table></div>' +
  '<div id="x_Signature">Eri</div>';

t("new email without signature: appended at end, once", () => {
  const html = wrap("<p>Hi Pat,</p><p>Here you go.</p><p>Best,</p>");
  const p = vtPlan(html, SIG);
  assert.equal(p.action, "insert");
  assert.ok(p.html.indexOf('id="vuetax-sig"') > p.html.indexOf("Best,"));
  assert.ok(p.html.indexOf('id="vuetax-sig"') < p.html.indexOf("</body>"));
  assert.equal(vtPlan(p.html, SIG).action, "skip", "second run must not add again");
});

t("connector draft (plain <p> body ending at Best,) gets signature", () => {
  const html = "<html><head></head><body><p>Hi Pat,</p><p>Thanks.</p><p>Best,</p></body></html>";
  const p = vtPlan(html, SIG);
  assert.equal(p.action, "insert");
  assert.ok(/Best,<\/p><div><br><\/div><div id="vuetax-sig">/.test(p.html));
});

t("OWA reply with signature in quoted thread: inserted above appendonsend", () => {
  const html = wrap(
    "<p>Thanks, see below.</p>" +
      '<div id="appendonsend"></div><hr style="display:inline-block;width:98%" tabindex="-1">' +
      '<div id="divRplyFwdMsg" dir="ltr"><b>From:</b> Eri Datja<br><b>Sent:</b> Monday<br></div>' +
      "<div>old text</div>" + oldSigQuoted
  );
  const p = vtPlan(html, SIG);
  assert.equal(p.action, "insert");
  const s = p.html.indexOf('id="vuetax-sig"');
  assert.ok(s > p.html.indexOf("see below") && s < p.html.indexOf("appendonsend"));
  assert.equal(vtPlan(p.html, SIG).action, "skip");
});

t("reply without appendonsend: inserted above the <hr> + divRplyFwdMsg", () => {
  const html = wrap(
    "<p>Reply text</p><hr style=\"display:inline-block;width:98%\" tabindex=\"-1\">" +
      '<div id="divRplyFwdMsg" dir="ltr"><b>From:</b> X<br><b>Sent:</b> Y</div>' + oldSigQuoted
  );
  const p = vtPlan(html, SIG);
  assert.equal(p.action, "insert");
  assert.ok(p.html.indexOf('id="vuetax-sig"') < p.html.indexOf("<hr"));
});

t("classic Outlook reply: ____ separator + From:/Sent: block", () => {
  const html = wrap(
    "<p>My answer</p><div><div style=\"border:none\"><p class=\"MsoNormal\">________________________________</p></div>" +
      "<p><b>From:</b> Client &lt;c@x.com&gt;<br><b>Sent:</b> Tuesday</p></div>" + oldSigQuoted
  );
  const p = vtPlan(html, SIG);
  assert.equal(p.action, "insert");
  const s = p.html.indexOf('id="vuetax-sig"');
  assert.ok(s > p.html.indexOf("My answer") && s < p.html.indexOf("____"));
});

t("From:/Sent: header block without any other marker", () => {
  const html = wrap("<p>Short reply</p><div><b>From:</b> A<br><b>Sent:</b> B<br><b>To:</b> C</div><p>old</p>" + oldSigQuoted);
  const p = vtPlan(html, SIG);
  assert.equal(p.action, "insert");
  const s = p.html.indexOf('id="vuetax-sig"');
  assert.ok(s > p.html.indexOf("Short reply") && s < p.html.indexOf("<b>From:"));
});

t("'From:' in my own text without Sent: is not a quote", () => {
  const html = wrap("<p>From: the IRS notice, you owe nothing.</p><p>Best,</p>");
  assert.equal(vtFindQuoteStart(html), -1);
});

t("draft with Outlook's own id=Signature block: skip", () => {
  const html = wrap('<p>Hi</p><div id="Signature"><p>Eri Datja, EA</p></div>');
  assert.equal(vtPlan(html, SIG).action, "skip");
});

t("empty Outlook Signature block left after deleting the auto-signature: insert", () => {
  const html = wrap('<p>Hi, test.</p></div><div id="Signature"><div style="font-size:12pt"><br></div></div><div>');
  const p = vtPlan(html, SIG);
  assert.equal(p.action, "insert");
  assert.ok(p.html.indexOf('id="vuetax-sig"') > p.html.indexOf("Hi, test."));
});

t("Outlook Signature block with only a picture counts as signed", () => {
  assert.ok(vtHasSignature('<div id="Signature"><div><img src="cid:x"></div></div>'));
});

t("draft with text 'Founder · Enrolled Agent' (entity or nbsp variants): skip", () => {
  assert.ok(vtHasSignature("<p>Founder &middot; Enrolled Agent</p>"));
  assert.ok(vtHasSignature("<p>Founder&nbsp;&#183;&nbsp;Enrolled Agent</p>"));
  assert.ok(vtHasSignature("<p>Founder · Enrolled Agent</p>"));
  assert.ok(!vtHasSignature("<p>Founder of the club</p>"));
});

t("signature only in quoted thread does not count", () => {
  const html = wrap('<p>New reply</p><div id="appendonsend"></div><div id="divRplyFwdMsg"><b>From:</b> a<br><b>Sent:</b> b</div>' +
    '<div id="vuetax-sig">Founder &middot; Enrolled Agent</div><div id="Signature">x</div>');
  assert.equal(vtPlan(html, SIG).action, "insert");
});

t("nothing outside the insertion point changes", () => {
  const html = wrap("<p>A</p>") ;
  const p = vtPlan(html, SIG);
  assert.equal(p.html.slice(0, p.insertAt), html.slice(0, p.insertAt));
  assert.ok(p.html.endsWith(html.slice(p.insertAt)));
});

t("x_-prefixed ids (signature copied from an earlier message) count as signed", () => {
  // Signature block body without the "Founder · Enrolled Agent" text, so only the id can match.
  assert.ok(vtHasSignature('<div id="x_Signature"><table><tr><td>Eri Datja, EA</td></tr></table></div>'));
  assert.ok(vtHasSignature('<div id="x_x_Signature"><div>Eri</div></div>'));
  assert.ok(vtHasSignature('<div id="x_vuetax-sig"><table></table></div>'));
  assert.ok(vtHasSignature('<div id="x_x_vuetax-sig"></div>'));
  assert.ok(!vtHasSignature('<div id="x_Signature"><div><br></div></div>'), "empty x_Signature is not a signature");
  assert.ok(!vtHasSignature('<div id="MySignature">Eri</div>'), "other ids ending in Signature do not count");
});

t("every text block in signature.html sets its own colour (Outlook overrides inherited colour)", () => {
  // Outlook on the web adds color:rgb(0,0,0) to any <div> without its own colour when the
  // add-in writes the body, which turned the navy name and grey lines black (Dec 9 sends).
  const divs = SIG.match(/<div\b[^>]*>/g).filter((d) => !/id="vuetax-sig"/.test(d));
  assert.ok(divs.length >= 7);
  for (const d of divs) assert.ok(/[;"]\s*color\s*:/.test(d), "div without its own colour: " + d);
});

console.log(n + " tests passed");
