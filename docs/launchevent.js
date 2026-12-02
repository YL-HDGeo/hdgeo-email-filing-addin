// HD Geo email filing: "File this?" check when an email is sent (Outlook Smart Alerts).
//
// Runs when the person clicks Send. Lets the email go straight through when:
//  - the "ask when I send" setting is off, or the filing flow link isn't set up
//  - the subject already has an HD number
//  - every recipient is inside HD Geo
//  - the thread is already saved to a project (Project Email Register)
// Otherwise Outlook shows a prompt: "File to a project" (opens the panel to pick the
// project, add the HD number, file and send), "Send Anyway" or "Don't Send".
//
// Keep this file plain (no imports, no modern syntax extras): classic Outlook on
// Windows loads it on its own, without a web page.

var HDGEO_DOMAIN = /@hdgeo\.co\.nz$/i;
var HD_IN_SUBJECT = /\bHD\s?\d{3,5}\b/i;

function hdgeoGet(prop, cb) {
  if (!prop || !prop.getAsync) { cb(null); return; }
  prop.getAsync(function (r) { cb(r.status === Office.AsyncResultStatus.Succeeded ? r.value : null); });
}

function hdgeoSetting(key) {
  try { return Office.context.roamingSettings.get(key); } catch (e) { return null; }
}

// Is this thread already saved to a project? cb(true/false). Gives up after 3.5 s.
function hdgeoThreadSaved(flowUrl, conversationId, cb) {
  var done = false;
  var finish = function (v) { if (!done) { done = true; cb(v); } };
  setTimeout(function () { finish(false); }, 3500);
  try {
    fetch(flowUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ checkOnly: true, conversationId: conversationId }),
    })
      .then(function (r) { return r.ok ? r.json() : null; })
      .then(function (res) { finish(!!(res && res.threads && res.threads.length)); })
      .catch(function () { finish(false); });
  } catch (e) { finish(false); }
}

function onMessageSendHandler(event) {
  var allow = function () { event.completed({ allowEvent: true }); };
  try {
    var flowUrl = hdgeoSetting('fileFlowUrl');
    if (hdgeoSetting('askOnSend') === '0' || !flowUrl) { allow(); return; }
    var item = Office.context.mailbox.item;

    hdgeoGet(item.subject, function (subject) {
      if (HD_IN_SUBJECT.test(subject || '')) { allow(); return; }
      hdgeoGet(item.to, function (to) {
        hdgeoGet(item.cc, function (cc) {
          hdgeoGet(item.bcc, function (bcc) {
            var all = [].concat(to || [], cc || [], bcc || []);
            var outside = all.filter(function (a) { return a && a.emailAddress && !HDGEO_DOMAIN.test(a.emailAddress); });
            if (!outside.length) { allow(); return; }

            var ask = function () {
              var plain = 'No HD number in the subject, so this email won\'t be filed to a project. '
                + 'Click "File to a project" to pick one. The HD number is added to the subject, '
                + 'the email is filed and then sent.';
              event.completed({
                allowEvent: false,
                errorMessage: plain,
                errorMessageMarkdown: '**File this email?** There\'s no HD number in the subject, so it won\'t be filed to a project.\n\n'
                  + 'Click **File to a project** to pick one. The HD number is added to the subject, the email is filed and then sent.',
                cancelLabel: 'File to a project',
                commandId: 'hdgeoComposeButton',
                contextData: JSON.stringify({ from: 'send' }),
              });
            };

            var conv = item.conversationId;
            if (!conv) { ask(); return; }
            hdgeoThreadSaved(flowUrl, conv, function (saved) { if (saved) allow(); else ask(); });
          });
        });
      });
    });
  } catch (e) {
    allow();
  }
}

Office.actions.associate('onMessageSendHandler', onMessageSendHandler);
