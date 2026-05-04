Office.onReady(function () {

  var item = Office.context.mailbox.item;

  var display   = document.getElementById("aliasDisplay");
  var statusMsg = document.getElementById("statusMsg");

  try {
    // In READ mode, item.to is a direct property (not async)
    var recipients = item.to; // returns array of {displayName, emailAddress}

    if (!recipients || recipients.length === 0) {
      display.innerText = "No recipients found.";
      statusMsg.className = "status-err";
      statusMsg.innerText = "❌ To field is empty.";
      return;
    }

    // Build a clean list of all To addresses
    var addresses = recipients.map(function (r) {
      return r.emailAddress;
    });

    // Show them
    display.innerText = addresses.join("\n");
    statusMsg.className = "status-ok";
    statusMsg.innerText = "✅ " + addresses.length + " recipient(s) found in To field.";

  } catch (err) {
    display.innerText = "Error reading email.";
    statusMsg.className = "status-err";
    statusMsg.innerText = "❌ " + err.message;
  }

});