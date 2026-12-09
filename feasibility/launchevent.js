// FEASIBILITY TEST ONLY. Can an OnMessageSend handler change the body and add an inline image?
// Approach A: body.getAsync + body.setAsync (+ addFileAttachmentFromBase64Async isInline).
// Approach B (only if A fails): body.setSignatureAsync.
// Result is written into the inserted line so the received email shows what happened.

function onMessageSendHandler(event) {
  var item = Office.context.mailbox.item;
  var started = Date.now();
  var info = "";
  try {
    info = Office.context.diagnostics.platform + " " + Office.context.diagnostics.version;
  } catch (e) {}

  function done(ok, msg) {
    if (ok) event.completed({ allowEvent: true });
    else event.completed({ allowEvent: false, errorMessage: "Feasibility test failed: " + msg });
  }

  item.addFileAttachmentFromBase64Async(VUETAX_LOGO_BASE64, "vuetax-logo.png", { isInline: true }, function (att) {
    var attNote = att.status === "succeeded" ? "attach=ok" : "attach=FAIL(" + (att.error && att.error.message) + ")";
    item.body.getAsync(Office.CoercionType.Html, function (got) {
      if (got.status !== "succeeded") return tryB("getAsync failed: " + got.error.message, attNote);
      var line =
        '<p id="feas-sig" style="color:#1e59b9">FEASIBILITY TEST: method A (getAsync/setAsync), ' + attNote +
        ", " + info + ", " + (Date.now() - started) + 'ms</p><p><img src="cid:vuetax-logo.png" width="140" height="42" alt="VueTax"></p>';
      var html = got.value;
      var i = html.toLowerCase().lastIndexOf("</body>");
      html = i >= 0 ? html.slice(0, i) + line + html.slice(i) : html + line;
      item.body.setAsync(html, { coercionType: Office.CoercionType.Html }, function (set) {
        if (set.status === "succeeded") return done(true);
        tryB("setAsync failed: " + set.error.message, attNote);
      });
    });
  });

  function tryB(whyA, attNote) {
    var line =
      '<p style="color:#1e59b9">FEASIBILITY TEST: method B (setSignatureAsync), A failed: ' + whyA + ", " + attNote +
      ", " + info + '</p><p><img src="cid:vuetax-logo.png" width="140" height="42" alt="VueTax"></p>';
    item.body.setSignatureAsync(line, { coercionType: Office.CoercionType.Html }, function (r) {
      if (r.status === "succeeded") return done(true);
      done(false, whyA + "; setSignatureAsync failed: " + r.error.message);
    });
  }
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
