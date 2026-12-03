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
// Never hold an email up: if anything fails or takes longer than ~3 seconds, the email
// is sent as normal.
//
// Keep this file plain (no imports, no modern syntax extras): classic Outlook on
// Windows loads it on its own, without a web page.

var HDGEO_DOMAIN = /@hdgeo\.co\.nz$/i;
var HD_IN_SUBJECT = /\bHD\s?\d{3,5}\b/i;
var HDGEO_WATCHDOG_MS = 3000;   // give up and send after this long (Outlook warns at ~5 s, load time included)
var HDGEO_THREAD_MS = 1800;     // wait this long for the "already saved?" check

function hdgeoGet(prop, cb) {
  try {
    if (!prop || !prop.getAsync) { cb(null); return; }
    prop.getAsync(function (r) {
      try { cb(r && r.status === Office.AsyncResultStatus.Succeeded ? r.value : null); } catch (e) { cb(null); }
    });
  } catch (e) { cb(null); }
}

function hdgeoSetting(key) {
  // Mailbox settings first; in someone else's inbox they're empty, so fall back to the
  // copy the panel keeps on this computer.
  var v = null;
  try { v = Office.context.roamingSettings.get(key); } catch (e) { v = null; }
  if (v != null && v !== '') return v;
  try { return window.localStorage ? window.localStorage.getItem('hdgeo.' + key) : null; } catch (e) { return null; }
}

// Threads the panel saw saved to a project, kept on this computer (instant answer).
function hdgeoThreadKnown(conversationId) {
  try {
    var list = JSON.parse(window.localStorage.getItem('hdgeo.filedThreads') || '[]');
    for (var i = 0; i < list.length; i++) if (list[i] === conversationId) return true;
  } catch (e) { /* storage off */ }
  return false;
}

// Is this thread already saved to a project? cb(true/false). Gives up after HDGEO_THREAD_MS.
function hdgeoThreadSaved(flowUrl, conversationId, cb) {
  var done = false;
  var finish = function (v) { if (!done) { done = true; cb(v); } };
  setTimeout(function () { finish(false); }, HDGEO_THREAD_MS);
  try {
    if (typeof fetch !== 'function') { finish(false); return; }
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
  // Answer Outlook exactly once.
  var answered = false;
  var answer = function (opts) {
    if (answered) return;
    answered = true;
    try { event.completed(opts); } catch (e) {
      try { event.completed({ allowEvent: true }); } catch (e2) { /* nothing more we can do */ }
    }
  };
  var allow = function () { answer({ allowEvent: true }); };
  setTimeout(allow, HDGEO_WATCHDOG_MS);

  var ask = function () {
    if (answered) return;
    answered = true;
    var plain = 'No HD number in the subject, so this email won\'t be filed to a project. '
      + 'Click "File to a project" to pick one. The HD number is added to the subject, '
      + 'the email is filed and then sent.';
    try {
      event.completed({
        allowEvent: false,
        errorMessage: plain,
        errorMessageMarkdown: '**File this email?** There\'s no HD number in the subject, so it won\'t be filed to a project.\n\n'
          + 'Click **File to a project** to pick one. The HD number is added to the subject, the email is filed and then sent.',
        cancelLabel: 'File to a project',
        commandId: 'hdgeoComposeButton',
        contextData: JSON.stringify({ from: 'send' }),
      });
    } catch (e) {
      // Older Outlook without the "File to a project" button option: plain prompt instead.
      try { event.completed({ allowEvent: false, errorMessage: plain }); } catch (e2) {
        try { event.completed({ allowEvent: true }); } catch (e3) { /* give up */ }
      }
    }
  };

  try {
    var flowUrl = hdgeoSetting('fileFlowUrl');
    if (hdgeoSetting('askOnSend') === '0' || !flowUrl) { allow(); return; }
    var item = Office.context.mailbox.item;

    hdgeoGet(item.subject, function (subject) {
      if (answered) return;
      if (HD_IN_SUBJECT.test(subject || '')) { allow(); return; }
      hdgeoGet(item.to, function (to) {
        hdgeoGet(item.cc, function (cc) {
          hdgeoGet(item.bcc, function (bcc) {
            if (answered) return;
            try {
              var all = [].concat(to || [], cc || [], bcc || []);
              var outside = all.filter(function (a) { return a && a.emailAddress && !HDGEO_DOMAIN.test(a.emailAddress); });
              if (!outside.length) { allow(); return; }
              var conv = item.conversationId;
              if (!conv) { ask(); return; }
              if (hdgeoThreadKnown(conv)) { allow(); return; }
              hdgeoThreadSaved(flowUrl, conv, function (saved) { if (saved) allow(); else ask(); });
            } catch (e) { allow(); }
          });
        });
      });
    });
  } catch (e) {
    allow();
  }
}

try { Office.actions.associate('onMessageSendHandler', onMessageSendHandler); } catch (e) { /* not in an event runtime */ }
