// Partner register Outlook panel: runs on its own when recipients change in a new email.
// Shows a one-line bar above the draft saying who at Alsama already knows the recipients
// (or that they're new). No general reminder: if the register can't be read, no bar is shown.
// If Outlook refuses the bar with an "Open panel" button here, the same text is shown without the button.
// Temporary: for the accounts in PR_DEBUG_USERS only, a failure is shown in the bar so it can be fixed.

var PR_INTERNAL = "@alsamaproject.com";
var BAR_ID = "partnerRegister";
var PR_DEBUG_USERS = ["madec.lebaccon@alsamaproject.com", "penelope.gelman@alsamaproject.com"];


function prWaitForLookup(ms) {
  return new Promise(function (resolve) {
    if (typeof self !== "undefined" && self.PR) return resolve(self.PR);
    var done = false;
    var finish = function () { if (!done) { done = true; resolve((typeof self !== "undefined" && self.PR) || null); } };
    if (typeof self !== "undefined" && self.addEventListener) self.addEventListener("pr-ready", finish);
    setTimeout(finish, ms);
  });
}

function prWithin(promise, ms, onTimeout) {
  return Promise.race([promise, new Promise(function (resolve) { setTimeout(function () { resolve(onTimeout); }, ms); })]);
}

function prGet(field) {
  return new Promise(function (resolve) {
    field.getAsync(function (r) { resolve(r.status === "succeeded" ? r.value : []); });
  });
}

// Show (or update) the bar: with an "Open panel" button if Outlook allows it, otherwise the same text without it.
function prShow(item, text) {
  var message = text.length > 150 ? text.slice(0, 147) + "..." : text;
  var types = Office.MailboxEnums.ItemNotificationMessageType;
  return new Promise(function (resolve) {
    var withoutButton = function (why) {
      try {
        item.notificationMessages.replaceAsync(BAR_ID, {
          type: types.InformationalMessage, message: message, icon: "Icon.16x16", persistent: false
        }, function (r) { resolve(r.status === "succeeded" ? "no button (" + why + ")" : "bar refused: " + (r.error && r.error.message)); });
      } catch (e) { resolve("bar refused: " + e.message); }
    };
    try {
      item.notificationMessages.replaceAsync(BAR_ID, {
        type: types.InsightMessage, message: message, icon: "Icon.16x16",
        actions: [{ actionType: Office.MailboxEnums.ActionType.ShowTaskPane, actionText: "Open panel", commandId: "msgComposeOpenPaneButton", contextData: "{}" }]
      }, function (r) { if (r.status === "succeeded") resolve("ok"); else withoutButton(r.error && r.error.message); });
    } catch (e) { withoutButton(e.message); }
  });
}

function prMe() {
  try { return Office.context.mailbox.userProfile.emailAddress.toLowerCase(); } catch (e) { return ""; }
}

function prIsDebugUser() {
  return PR_DEBUG_USERS.indexOf(prMe()) !== -1;
}

function onRecipientsChanged(event) {
  var finished = false;
  var finish = function () { if (finished) return; finished = true; try { event.completed(); } catch (e) {} };
  var item = Office.context.mailbox.item;
  Promise.all([prGet(item.to), prGet(item.cc)]).then(function (lists) {
    var addrs = lists[0].concat(lists[1]).map(function (r) { return (r.emailAddress || "").toLowerCase(); });
    var external = addrs.filter(function (a) { return a.indexOf("@") > 0 && a.slice(-PR_INTERNAL.length) !== PR_INTERNAL; });
    if (!external.length) {
      item.notificationMessages.removeAsync(BAR_ID, finish);
      return;
    }
    return prWithin(prWaitForLookup(4000).then(function (PR) {
      if (!PR) return { error: "lookup code did not load" };
      return PR.lookup(external, { interactive: false })
        .then(function (results) { return { text: PR.summary(results, prMe()) }; })
        .catch(function (e) { return { error: "register not read: " + ((e && (e.errorCode || e.message)) || e) }; });
    }), 8000, { error: "register took too long" }).then(function (res) {
      if (res && res.text) return prShow(item, res.text);
      if (prIsDebugUser()) return prShow(item, "Partner register test (only you and Madec see this): " + (res && res.error));
    }).then(finish, finish);
  }).catch(finish);
}

// Outlook on the web only hands the event to the add-in once Office.onReady has been called.
Office.onReady(function () {});
Office.actions.associate("onRecipientsChanged", onRecipientsChanged);
