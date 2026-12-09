// RETIRED feasibility test. Does nothing and lets every email send unchanged,
// in case an Outlook somewhere still has the test add-in loaded.
function onMessageSendHandler(event) {
  event.completed({ allowEvent: true });
}
Office.onReady(function () {});
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
