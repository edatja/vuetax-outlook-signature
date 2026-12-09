// FEASIBILITY TEST ONLY (v2, with a watchdog).
// Can an OnMessageSend handler change the body and add an inline image?
// Steps run one at a time and are logged. If anything stalls for 8 seconds, the handler
// stops and Outlook shows the step log in its "Send anyway / Don't send" prompt.

function onMessageSendHandler(event) {
  var item = Office.context.mailbox.item;
  var t0 = Date.now();
  var log = ["v3 start"];
  var finished = false;
  function step(s) { log.push(s + "@" + (Date.now() - t0) + "ms"); vtCrumb(s); }
  function finish(ok, why) {
    if (finished) return;
    finished = true;
    clearTimeout(watchdog);
    if (ok) event.completed({ allowEvent: true });
    else event.completed({ allowEvent: false, errorMessage: ("TEST: " + why + " | " + log.join(", ")).slice(0, 490) });
  }
  var watchdog = setTimeout(function () { finish(false, "stalled"); }, 8000);

  try {
    try { step("platform=" + Office.context.diagnostics.platform + " " + Office.context.diagnostics.version); } catch (e) { step("nodiag"); }
    item.body.getAsync(Office.CoercionType.Html, function (got) {
      if (got.status !== "succeeded") return finish(false, "getAsync failed: " + got.error.message);
      step("get ok len=" + got.value.length);
      item.addFileAttachmentFromBase64Async(VUETAX_LOGO_BASE64, "vuetax-logo.png", { isInline: true }, function (att) {
        var attNote = att.status === "succeeded" ? "attach=ok" : "attach=FAIL(" + (att.error && att.error.message) + ")";
        step(attNote);
        var line =
          '<p id="feas-sig" style="color:#1e59b9">FEASIBILITY TEST v3: getAsync/setAsync, ' + attNote + ", " + log.join(", ") +
          '</p><p><img src="cid:vuetax-logo.png" width="140" height="42" alt="VueTax"></p>';
        var html = got.value;
        var i = html.toLowerCase().lastIndexOf("</body>");
        html = i >= 0 ? html.slice(0, i) + line + html.slice(i) : html + line;
        item.body.setAsync(html, { coercionType: Office.CoercionType.Html }, function (set) {
          if (set.status !== "succeeded") return finish(false, "setAsync failed: " + set.error.message);
          step("set ok");
          finish(true);
        });
      });
    });
  } catch (e) {
    finish(false, "exception: " + e.message);
  }
}

// Test-only breadcrumbs so the Outlook page can see how far the handler got.
function vtCrumb(s) { try { window.parent.postMessage("vtdebug " + s, "*"); } catch (e) {} }
vtCrumb("v3 script loaded");
Office.onReady(function (info) { vtCrumb("onReady host=" + (info && info.host)); });
Office.actions.associate("onMessageSendHandler", function (event) {
  vtCrumb("handler invoked");
  onMessageSendHandler(event);
});
vtCrumb("associated");
