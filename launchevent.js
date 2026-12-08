// Partner register Outlook panel: runs on its own when recipients change in a new email.
// Shows a one-line bar above the draft with an "Open panel" button.
// In Outlook on the web, the new Outlook and Mac it looks the contact up in the register.
// In classic Outlook on Windows (no lookup available here) it shows a general reminder.

var PR_INTERNAL = "@alsamaproject.com";
var BAR_ID = "partnerRegister";

function prWaitForLookup(ms) {
  return new Promise(function (resolve) {
    if (typeof self !== "undefined" && self.PR) return resolve(self.PR);
    var done = false;
    var finish = function () { if (!done) { done = true; resolve((typeof self !== "undefined" && self.PR) || null); } };
    if (typeof self !== "undefined" && self.addEventListener) self.addEventListener("pr-ready", finish);
    setTimeout(finish, ms);
  });
}

function prGet(field) {
  return new Promise(function (resolve) {
    field.getAsync(function (r) { resolve(r.status === "succeeded" ? r.value : []); });
  });
}

function onRecipientsChanged(event) {
  var item = Office.context.mailbox.item;
  Promise.all([prGet(item.to), prGet(item.cc)]).then(function (lists) {
    var addrs = lists[0].concat(lists[1]).map(function (r) { return (r.emailAddress || "").toLowerCase(); });
    var external = addrs.filter(function (a) { return a.indexOf("@") > 0 && a.slice(-PR_INTERNAL.length) !== PR_INTERNAL; });
    if (!external.length) {
      item.notificationMessages.removeAsync(BAR_ID, function () { event.completed(); });
      return;
    }
    return prWaitForLookup(4000).then(function (PR) {
      if (!PR) return null;
      return PR.lookup(external, { interactive: false }).then(PR.summary).catch(function () { return null; });
    }).then(function (text) {
      var message = text || "Partner register: you're writing to someone outside Alsama. Check who already knows them.";
      item.notificationMessages.replaceAsync(BAR_ID, {
        type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
        message: message.slice(0, 150),
        icon: "Icon.16x16",
        actions: [{
          actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
          actionText: "Open panel",
          commandId: "msgComposeOpenPaneButton",
          contextData: "{}"
        }]
      }, function () { event.completed(); });
    });
  }).catch(function () { event.completed(); });
}

Office.actions.associate("onRecipientsChanged", onRecipientsChanged);
