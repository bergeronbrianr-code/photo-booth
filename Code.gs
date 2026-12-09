// Photo Booth backend — paste this into a new Google Apps Script project.
// Saves each strip to a Drive folder, shares it by link (for the QR code),
// and emails it as an attachment from your Gmail.

const KEY = 'bhp2026-booth';                       // must match KEY in the booth page
const FOLDER = 'Bergeron Holiday Party 2026 Photos';

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.key !== KEY) throw new Error('bad key');

    if (d.action === 'upload') {
      const bytes = Utilities.base64Decode(d.image);
      if (bytes.length > 10 * 1024 * 1024) throw new Error('too big');
      const name = String(d.name || 'strip.jpg').replace(/[^\w.-]/g, '');
      const f = folder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', name));
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return out_({ ok: true, id: f.getId(), url: 'https://drive.google.com/file/d/' + f.getId() + '/view' });
    }

    if (d.action === 'email') {
      const to = String(d.email || '').trim();
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(to)) throw new Error('bad email');
      const f = DriveApp.getFileById(d.id);
      if (!inFolder_(f)) throw new Error('not allowed');
      MailApp.sendEmail({
        to: to,
        name: 'Bergeron Holiday Party',
        subject: 'Your photo strip from the Bergeron Holiday Party',
        htmlBody: '<p>Happy holidays! Thanks for coming. Your photo strip is attached.</p>' +
                  '<p>You can also open it here: <a href="' + 'https://drive.google.com/file/d/' + f.getId() + '/view">view photo</a></p>',
        attachments: [f.getBlob()]
      });
      return out_({ ok: true });
    }

    throw new Error('unknown action');
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

// Visit the web app URL in a browser to check it's working and see emails left today.
function doGet() {
  return out_({ ok: true, emailsLeftToday: MailApp.getRemainingDailyQuota() });
}

// Run this once from the editor to grant permissions.
function setup() {
  folder_();
  Logger.log('Emails left today: ' + MailApp.getRemainingDailyQuota());
}

function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
}

function inFolder_(f) {
  const id = folder_().getId(), p = f.getParents();
  while (p.hasNext()) if (p.next().getId() === id) return true;
  return false;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
