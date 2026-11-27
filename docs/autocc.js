/*
 * Auto CC (Outlook add-in)
 *
 * Every message you send (new, reply or forward) gets the addresses saved in
 * the add-in's settings in CC, unless they are already on it (To, CC or BCC).
 * They are added when the message opens, so you see them, and again at Send
 * if they went missing.
 *
 * The addresses are kept in the add-in's roaming settings, which Outlook
 * stores in your own mailbox. This file holds no addresses, and the add-in
 * never sends anything anywhere: it only edits the message you are writing.
 */

var AUTOCC_VERSION = "1.0.0.1";   // keep in step with the manifest version
var AUTOCC_KEY = "ccAddresses";   // roaming setting: array of addresses

function autoccErrorText(e) {
  if (!e) return "unknown error";
  return String(e.message || e.name || e);
}

// Shows a short bar at the top of the message. A nicety: it never breaks anything.
function autoccNotify(item, text, isError) {
  try {
    if (!item || !item.notificationMessages || !Office.MailboxEnums) return Promise.resolve();
    var types = Office.MailboxEnums.ItemNotificationMessageType;
    var details = isError
      ? { type: types.ErrorMessage, message: text.slice(0, 150) }
      : { type: types.InformationalMessage, message: text.slice(0, 150), icon: "Icon.16", persistent: false };
    return autoccCall(function (cb) { item.notificationMessages.replaceAsync("autocc", details, cb); })
      .catch(function () {});
  } catch (e) {
    return Promise.resolve();
  }
}

function autoccIsEmail(text) {
  return /^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$/.test(text);
}

function autoccAddresses() {
  var raw = Office.context.roamingSettings.get(AUTOCC_KEY);
  if (!Array.isArray(raw)) return [];
  return raw
    .map(function (a) { return String(a).trim(); })
    .filter(autoccIsEmail);
}

// Turns one of Office's callback APIs into a Promise.
function autoccCall(start) {
  return new Promise(function (resolve, reject) {
    start(function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
      else reject(result.error);
    });
  });
}

// The saved addresses that are not already on the message (To, Cc or Bcc).
function autoccMissing(item, addresses) {
  return Promise.all([
    autoccCall(function (cb) { item.to.getAsync(cb); }),
    autoccCall(function (cb) { item.cc.getAsync(cb); }),
    autoccCall(function (cb) { item.bcc.getAsync(cb); })
  ]).then(function (lists) {
    var present = {};
    lists.forEach(function (list) {
      (list || []).forEach(function (r) {
        present[String(r.emailAddress || "").toLowerCase()] = true;
      });
    });
    var me = String(Office.context.mailbox.userProfile.emailAddress || "").toLowerCase();
    return addresses.filter(function (a) {
      var key = a.toLowerCase();
      return !present[key] && key !== me;
    });
  });
}

function autoccAddCc(item, addresses) {
  if (!addresses.length) return Promise.resolve();
  return autoccCall(function (cb) { item.cc.addAsync(addresses, cb); });
}

// Adds the saved addresses that are missing. Resolves with the ones it added.
function autoccApply(item) {
  var addresses = autoccAddresses();
  if (!addresses.length) return Promise.resolve([]);
  return autoccMissing(item, addresses).then(function (missing) {
    return autoccAddCc(item, missing).then(function () { return missing; });
  });
}

// Calls event.completed exactly once, whatever happens.
function autoccFinisher(event) {
  var done = false;
  return function (result) {
    if (done) return;
    done = true;
    if (result === undefined) event.completed();
    else event.completed(result);
  };
}

// Runs when a new message, reply or forward opens.
function onNewMessageComposeHandler(event) {
  var finish = autoccFinisher(event);
  var item = null;
  try {
    item = Office.context.mailbox.item;
    autoccApply(item)
      .then(function (added) {
        if (added.length) return autoccNotify(item, "Auto CC added " + added.join(", ") + " in CC.");
      }, function (e) {
        console.error("Auto CC (open):", e);
        return autoccNotify(item, "Auto CC couldn't add the CCs: " + autoccErrorText(e), true);
      })
      .then(function () { finish(); });
  } catch (e) {
    console.error("Auto CC (open):", e);
    autoccNotify(item, "Auto CC error: " + autoccErrorText(e), true).then(function () { finish(); });
  }
}

// Runs when you press Send.
function onMessageSendHandler(event) {
  var finish = autoccFinisher(event);
  try {
    autoccSendCheck(Office.context.mailbox.item).then(finish);
  } catch (e) {
    // An add-in error must never stop your mail.
    console.error("Auto CC (send):", e);
    finish({ allowEvent: true });
  }
}

// Resolves with what to tell Outlook at Send.
function autoccSendCheck(item) {
  var addresses = autoccAddresses();
  if (!addresses.length) return Promise.resolve({ allowEvent: true });
  return autoccMissing(item, addresses)
    .then(function (missing) {
      if (!missing.length) return { allowEvent: true };
      // Missing at Send (removed by hand, an old draft, or the open-time
      // step never ran): add them now, then send.
      return autoccAddCc(item, missing).then(
        function () { return { allowEvent: true }; },
        function () {
          return {
            allowEvent: false,
            errorMessage: "Auto CC couldn't add " + missing.join(", ") +
              " in CC. Add them yourself, or choose Send Anyway."
          };
        }
      );
    })
    .catch(function (e) {
      // An add-in error must never stop your mail.
      console.error("Auto CC (send):", e);
      return { allowEvent: true };
    });
}

try {
  Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
} catch (e) {
  // The settings pane loads this file too; there the events are not used.
  console.warn("Auto CC: could not register the event handlers here:", e);
}
