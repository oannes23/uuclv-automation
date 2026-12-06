/**
 * Publishing documentation to Google Docs.
 *
 * The guides are written as Markdown in the repo (uuclv-events/docs/), next
 * to the code they describe, and published one way into a Google Doc in the
 * Admin's "Automation" folder, where the office reads and comments on them.
 * Nobody edits the Doc directly: each publish replaces its content (same
 * file, same link). Run scripts/publish-docs.sh, which calls publishDoc.
 *
 * Needs the full Drive scope: the narrower drive.file scope can't create
 * files in a folder the script didn't create itself.
 */

const DOCS_FOLDER_NAME_ = 'Automation';
const GOOGLE_DOC_MIME_ = 'application/vnd.google-apps.document';

/** Config label that stores the Doc ID for a guide, e.g. 'Doc ID: admin-guide'. */
function docConfigLabel_(key) { return 'Doc ID: ' + key; }

/** The Doc's title: 'UUCLV Events: Admin Guide', prefixed 'STAGING – ' from staging. */
function docTitle_(title, spreadsheetName) { return calendarDisplayName_(title, spreadsheetName); }

/**
 * Create or replace the Google Doc for one guide. key names the guide (its
 * Doc ID is kept in Config under docConfigLabel_(key)); markdown is the
 * guide's full text.
 */
function publishDoc(key, title, markdown) {
  const ss = SpreadsheetApp.getActive();
  const config = readConfig_(ss);
  const label = docConfigLabel_(key);
  const name = docTitle_(title, ss.getName());
  const blob = Utilities.newBlob(markdown, 'text/markdown', key + '.md');
  const options = { supportsAllDrives: true, fields: 'id,webViewLink' };
  let file;
  if (config[label.toLowerCase()]) {
    file = Drive.Files.update({ name: name }, config[label.toLowerCase()], blob, options);
  } else {
    file = Drive.Files.create({ name: name, mimeType: GOOGLE_DOC_MIME_, parents: [docsFolderId_(ss, config)] },
      blob, options);
    setConfigValue_(ss, label, file.id);
  }
  return report_('Published "' + name + '": ' + file.webViewLink);
}

/** The Automation folder's ID: from Config "Docs folder ID", or found by name and saved there. */
function docsFolderId_(ss, config) {
  if (config['docs folder id']) return config['docs folder id'];
  const res = Drive.Files.list({
    q: "name = '" + DOCS_FOLDER_NAME_ + "' and mimeType = 'application/vnd.google-apps.folder' and trashed = false",
    corpora: 'allDrives', includeItemsFromAllDrives: true, supportsAllDrives: true,
    fields: 'files(id,name,webViewLink)',
  });
  const folders = res.files || [];
  if (folders.length !== 1) {
    throw new Error('Expected one folder named "' + DOCS_FOLDER_NAME_ + '" shared with this account, found ' +
      folders.length + '. Put the right folder ID in Config "Docs folder ID".');
  }
  setConfigValue_(ss, 'Docs folder ID', folders[0].id);
  return folders[0].id;
}
