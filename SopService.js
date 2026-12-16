// SOPs shown on the app's SOPs page. The pages and PDFs are copies of docs/JetLearn-*-SOP.
// The web app is open to anyone with the link, so every call needs a signed-in session.
var SOP_FILES = { onboarding: 'Onboarding', migration: 'Migration', kits: 'Kits' };

function _sopFile(token, id, kind) {
  if (!_getSession(token)) throw new Error('Your session has ended. Sign in again to open the SOPs.');
  if (!SOP_FILES.hasOwnProperty(id)) throw new Error('Unknown SOP.');
  return HtmlService.createHtmlOutputFromFile('Sop' + SOP_FILES[id] + kind).getContent();
}

function getSopPage(token, id) { return _sopFile(token, id, 'Page'); }
function getSopPdf(token, id) { return _sopFile(token, id, 'Pdf').trim(); }
