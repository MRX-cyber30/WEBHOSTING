/**
 * INKPACT Artwork Approval Portal
 * Google Apps Script + Google Drive (artwork, reports) + Google Sheets (database).
 *
 * SETUP (do this while signed in as 30showing@gmail.com):
 * 1. Set ADMIN_PIN below to your own long, private PIN.
 * 2. Run setup() once from the editor and authorize it. This creates the Drive folder and database sheet.
 * 3. Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 * 4. After ANY later code change: Deploy > Manage deployments > Edit > Version: New version > Deploy.
 *
 * Everything is saved in the Google Drive of the account that deploys the script.
 * Deploy it from 30showing@gmail.com so all artwork, reports and the database live in that Drive.
 *
 * Drive layout:
 *   INKPACT CLIENT APPROVALS / <Client> / <Job ref - Project> /
 *       Artwork (current version) | Revisions (older versions) | Approved (approved versions) | Approval Reports
 */

const ADMIN_PIN = 'CHANGE-THIS-TO-A-LONG-UNIQUE-PIN';
const STAFF_EMAIL = '30showing@gmail.com'; // receives approval / revision notifications and gets edit access
const ROOT_FOLDER_NAME = 'INKPACT CLIENT APPROVALS';
const STAGING_FOLDER_NAME = '_Uploads';
const MAX_FILE_BYTES = 8 * 1024 * 1024; // 8 MB per file
const MAX_FILES_PER_UPLOAD = 5;

const PROP_ROOT = 'INKPACT_ROOT_FOLDER_ID';
const PROP_SHEET = 'INKPACT_SPREADSHEET_ID';

const JOB_HEADERS = [
  'Job ID','Created At','Client Name','Client Email','Company','Job Reference',
  'Project Title','Description','Artwork Type','Client Instructions','Deadline',
  'Job Folder ID','Artwork Folder ID','Revisions Folder ID','Approved Folder ID',
  'Reports Folder ID','Current Files JSON','Version','Access Token','Status',
  'Latest Feedback','Approval Date','Approval Report File ID','Link Revoked'
];
const REV_HEADERS = ['Job ID','Version','Created At','Files JSON','Revision Notes'];
const APPROVAL_HEADERS = [
  'Job ID','Version','Client Full Name','Client Email','Approved At',
  'Confirmation','Client Comments','Report File ID'
];

// Stored as plain text so Sheets never turns "2026-12-01" into a date, "00123" into a number or "=x" into a formula.
const JOB_TEXT_COLS = [3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,19,20,21,23];
const REV_TEXT_COLS = [4,5];
const APPROVAL_TEXT_COLS = [3,4,6,7,8];

/* ------------------------- Setup ------------------------- */

function setup() {
  const props = PropertiesService.getScriptProperties();
  let root = null;
  const rootId = props.getProperty(PROP_ROOT);
  if (rootId) { try { root = DriveApp.getFolderById(rootId); } catch (e) { root = null; } }
  if (!root) {
    root = DriveApp.createFolder(ROOT_FOLDER_NAME);
    props.setProperty(PROP_ROOT, root.getId());
  }

  let ss = null;
  const ssId = props.getProperty(PROP_SHEET);
  if (ssId) { try { ss = SpreadsheetApp.openById(ssId); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('INKPACT Artwork Approval Database');
    props.setProperty(PROP_SHEET, ss.getId());
  }

  ensureSheet_(ss, 'Jobs', JOB_HEADERS, JOB_TEXT_COLS);
  ensureSheet_(ss, 'Revisions', REV_HEADERS, REV_TEXT_COLS);
  ensureSheet_(ss, 'Approvals', APPROVAL_HEADERS, APPROVAL_TEXT_COLS);
  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);

  getOrCreateFolder_(root, STAGING_FOLDER_NAME);

  // Remove the retention trigger left by the previous version, if any.
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'cleanupExpiredArtwork') ScriptApp.deleteTrigger(t);
  });

  // If the script is deployed from another account, give STAFF_EMAIL access to the folder and database.
  try {
    const owner = Session.getEffectiveUser().getEmail().toLowerCase();
    if (STAFF_EMAIL && STAFF_EMAIL.toLowerCase() !== owner) {
      root.addEditor(STAFF_EMAIL);
      DriveApp.getFileById(ss.getId()).addEditor(STAFF_EMAIL);
    }
  } catch (e) { console.error('Could not share with STAFF_EMAIL: ' + e); }

  Logger.log('Setup complete.');
  Logger.log('Drive folder: ' + root.getUrl());
  Logger.log('Spreadsheet: ' + ss.getUrl());
  return {folderUrl: root.getUrl(), spreadsheetUrl: ss.getUrl()};
}

function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  // The token is written into a script block, so only letters and digits are allowed through.
  t.clientToken = String((e && e.parameter && e.parameter.token) || '').replace(/[^a-zA-Z0-9]/g, '').slice(0, 128);
  return t.evaluate()
    .setTitle('INKPACT Artwork Approval Portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ------------------------- Staff actions ------------------------- */

/** Saves one artwork file into the private staging folder in Drive. createJob / uploadRevision then claim it. */
function uploadArtworkFile(pin, name, mimeType, base64) {
  validateAdmin_(pin);
  name = clean_(name || 'artwork');
  const mime = validArtworkMime_(name, mimeType);
  if (!base64) throw new Error('The file ' + name + ' was empty.');
  const bytes = Utilities.base64Decode(base64);
  if (!bytes.length) throw new Error('The file ' + name + ' was empty.');
  if (bytes.length > MAX_FILE_BYTES) throw new Error(name + ' exceeds 8 MB.');
  if (!matchesFileType_(bytes, mime)) throw new Error(name + ' does not look like a valid ' + mime.split('/')[1].toUpperCase() + ' file.');
  const file = getStaging_().createFile(Utilities.newBlob(bytes, mime, safeFileName_(name)));
  return {id: file.getId(), name: name, mimeType: mime, size: bytes.length};
}

function createJob(payload) {
  if (!payload) throw new Error('Missing job details.');
  validateAdmin_(payload.pin);
  validateJobFields_(payload);
  validateUploadedFiles_(payload.files);

  const clientName = clean_(payload.clientName);
  const jobRef = clean_(payload.jobRef);
  const clientFolder = getOrCreateFolder_(getRoot_(), safeFolderName_(clientName));
  const jobFolder = clientFolder.createFolder(safeFolderName_(jobRef + ' - ' + clean_(payload.projectTitle)));
  const artworkFolder = jobFolder.createFolder('Artwork');
  const revisionsFolder = jobFolder.createFolder('Revisions');
  const approvedFolder = jobFolder.createFolder('Approved');
  const reportsFolder = jobFolder.createFolder('Approval Reports');
  const saved = claimFiles_(payload.files, artworkFolder);

  const jobId = Utilities.getUuid();
  const token = newToken_();
  const row = [
    jobId, new Date(), clientName, clean_(payload.clientEmail), clean_(payload.company),
    jobRef, clean_(payload.projectTitle), clean_(payload.description), clean_(payload.artworkType),
    clean_(payload.instructions), clean_(payload.deadline), jobFolder.getId(),
    artworkFolder.getId(), revisionsFolder.getId(), approvedFolder.getId(), reportsFolder.getId(),
    JSON.stringify(saved), 1, token, 'Awaiting Approval', '', '', '', false
  ];

  const ss = getSpreadsheet_();
  ss.getSheetByName('Jobs').appendRow(row);
  ss.getSheetByName('Revisions').appendRow([jobId, 1, new Date(), JSON.stringify(saved), 'Initial artwork']);
  return {jobId: jobId, link: clientLink_(token), status: 'Awaiting Approval'};
}

function getAdminJobs(pin) {
  validateAdmin_(pin);
  const values = getSpreadsheet_().getSheetByName('Jobs').getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(r => r[0]).map(r => ({
    jobId: String(r[0]), createdAt: formatDate_(r[1]), client: String(r[2]), email: String(r[3]),
    company: String(r[4]), reference: String(r[5]), project: String(r[6]), version: Number(r[17]),
    status: String(r[19]), link: clientLink_(r[18]), revoked: r[23] === true,
    folderUrl: r[11] ? 'https://drive.google.com/drive/folders/' + r[11] : ''
  })).reverse();
}

function uploadRevision(pin, jobId, notes, uploads) {
  validateAdmin_(pin);
  validateUploadedFiles_(uploads);
  const job = findJobById_(jobId);
  if (!job) throw new Error('Job not found.');

  const oldFiles = parseFiles_(job.filesJson);
  const saved = claimFiles_(uploads, DriveApp.getFolderById(job.artworkFolderId));
  // Superseded files go to Revisions/V<n>. Files that were already approved stay in the Approved folder.
  if (job.status !== 'Approved') {
    try { moveFiles_(oldFiles, getOrCreateFolder_(DriveApp.getFolderById(job.revisionsFolderId), 'V' + job.version)); }
    catch (e) { console.error('Could not archive previous version: ' + e); }
  }

  const newVersion = job.version + 1;
  const newToken = newToken_();
  const ss = getSpreadsheet_();
  ss.getSheetByName('Revisions').appendRow([job.jobId, newVersion, new Date(), JSON.stringify(saved), clean_(notes)]);
  const sh = ss.getSheetByName('Jobs');
  sh.getRange(job.row, 17).setValue(JSON.stringify(saved));
  sh.getRange(job.row, 18).setValue(newVersion);
  sh.getRange(job.row, 19).setValue(newToken);
  sh.getRange(job.row, 20).setValue('Awaiting Approval');
  sh.getRange(job.row, 21, 1, 3).setValues([['', '', '']]); // feedback, approval date, report id
  sh.getRange(job.row, 24).setValue(false);
  return {link: clientLink_(newToken), version: newVersion};
}

function revokeJobLink(pin, jobId) {
  validateAdmin_(pin);
  const job = findJobById_(jobId);
  if (!job) throw new Error('Job not found.');
  getSpreadsheet_().getSheetByName('Jobs').getRange(job.row, 24).setValue(true);
  return {message: 'Approval link revoked.'};
}

function getReportData(pin, jobId) {
  validateAdmin_(pin);
  const job = findJobById_(jobId);
  if (!job || !job.reportId) throw new Error('No approval report is available for this job.');
  const file = DriveApp.getFileById(job.reportId);
  return {name: file.getName(), base64: Utilities.base64Encode(file.getBlob().getBytes())};
}

/* ------------------------- Client actions ------------------------- */

function getClientJob(token) {
  const job = findJobByToken_(token);
  if (!job || job.revoked) throw new Error('This approval link is invalid or has been revoked. Please contact INKPACT.');
  return {
    clientName: job.clientName, company: job.company, project: job.project,
    reference: job.reference, description: job.description, instructions: job.instructions,
    deadline: job.deadline, version: job.version, status: job.status,
    files: parseFiles_(job.filesJson).map(f => ({id: f.id, name: f.name, mimeType: f.mimeType}))
  };
}

function getArtworkData(token, fileId) {
  const job = findJobByToken_(token);
  if (!job || job.revoked) throw new Error('This approval link is invalid or has been revoked.');
  const item = parseFiles_(job.filesJson).find(f => String(f.id) === String(fileId));
  if (!item) throw new Error('This file is not part of the current artwork version.');
  const blob = DriveApp.getFileById(item.id).getBlob();
  return {name: item.name, mimeType: item.mimeType, base64: Utilities.base64Encode(blob.getBytes())};
}

function submitRevisionRequest(token, feedback) {
  const job = findJobByToken_(token);
  if (!job || job.revoked) throw new Error('This approval link is invalid or has been revoked.');
  if (job.status === 'Approved') throw new Error('This artwork has already been approved. Please contact INKPACT if you need assistance.');
  feedback = clean_(feedback);
  if (!feedback) throw new Error('Please describe the changes you require.');

  getSpreadsheet_().getSheetByName('Jobs').getRange(job.row, 20, 1, 2).setValues([['Revision Requested', feedback]]);

  try {
    MailApp.sendEmail({
      to: staffEmail_(),
      subject: 'INKPACT revision requested: ' + job.reference,
      body: 'A client has requested changes.\n\nClient: ' + job.clientName +
        '\nProject: ' + job.project + '\nReference: ' + job.reference +
        '\nVersion: ' + job.version + '\n\nFeedback:\n' + feedback
    });
  } catch (mailError) {
    console.error('Revision saved, but notification email failed: ' + mailError);
  }
  return {message: 'Thank you. Your revision request has been sent to INKPACT.'};
}

function submitApproval(token, form) {
  const fullName = clean_(form && form.fullName);
  const email = clean_(form && form.email);
  const comments = clean_(form && form.comments);
  if (!fullName || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Enter your full name and a valid email address.');
  if (!form || form.confirmation !== true) throw new Error('Please confirm that you have reviewed and approve this artwork for production.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const job = findJobByToken_(token);
    if (!job || job.revoked) throw new Error('This approval link is invalid or has been revoked.');
    if (job.status === 'Approved') throw new Error('This artwork has already been approved.');

    const approvedAt = new Date();
    const report = createApprovalReport_(job, fullName, email, approvedAt, comments);
    const ss = getSpreadsheet_();
    ss.getSheetByName('Approvals').appendRow([
      job.jobId, job.version, fullName, email, approvedAt,
      'Client confirms reviewed artwork and approves displayed version for production.',
      comments, report.getId()
    ]);
    const sh = ss.getSheetByName('Jobs');
    sh.getRange(job.row, 20).setValue('Approved');
    sh.getRange(job.row, 22).setValue(approvedAt);
    sh.getRange(job.row, 23).setValue(report.getId());

    // Keep the approved files in the job's Approved folder. A failure here never undoes the approval.
    try { moveFiles_(parseFiles_(job.filesJson), getOrCreateFolder_(DriveApp.getFolderById(job.approvedFolderId), 'V' + job.version)); }
    catch (moveError) { console.error('Approved files could not be moved: ' + moveError); }

    const when = Utilities.formatDate(approvedAt, Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm:ss');
    const message = 'Thank you. Your approval has been recorded.\n\n' +
      'Project: ' + job.project + '\n' +
      'Job reference: ' + job.reference + '\n' +
      'Approved version: V' + job.version + '\n' +
      'Approved by: ' + fullName + '\n' +
      'Approval date: ' + when +
      '\n\nThis confirms approval of the displayed artwork version for production.\n\nINKPACT';
    try {
      if (job.clientEmail) MailApp.sendEmail(job.clientEmail, 'INKPACT approval received: ' + job.reference, message);
      MailApp.sendEmail(staffEmail_(), 'Client approved artwork: ' + job.reference,
        message + '\n\nClient email: ' + email + '\nApproval report: ' + report.getUrl());
    } catch (mailError) {
      console.error('Approval saved, but notification email failed: ' + mailError);
    }
    return {message: 'Thank you. Your artwork approval has been recorded and a confirmation email is on its way.'};
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------- Drive and sheet helpers ------------------------- */

function getRoot_() {
  const id = PropertiesService.getScriptProperties().getProperty(PROP_ROOT);
  if (!id) throw new Error('Run setup() once from the Apps Script editor before using the portal.');
  return DriveApp.getFolderById(id);
}
function getStaging_() { return getOrCreateFolder_(getRoot_(), STAGING_FOLDER_NAME); }
function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty(PROP_SHEET);
  if (!id) throw new Error('Run setup() once from the Apps Script editor before using the portal.');
  return SpreadsheetApp.openById(id);
}
function ensureSheet_(ss, name, headers, textCols) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  (textCols || []).forEach(c => sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'));
  return sh;
}
function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/** Checks every uploaded file really is in the staging folder, then moves them into the target folder. */
function claimFiles_(uploads, targetFolder) {
  const stagingId = getStaging_().getId();
  const files = uploads.map(u => {
    let file;
    try { file = DriveApp.getFileById(String(u.id)); } catch (e) { throw new Error('An uploaded file could not be found. Please upload it again.'); }
    let inStaging = false;
    const parents = file.getParents();
    while (parents.hasNext()) { if (parents.next().getId() === stagingId) inStaging = true; }
    if (!inStaging) throw new Error('An uploaded file is no longer available. Please upload it again.');
    return file;
  });
  return files.map(file => {
    file.moveTo(targetFolder);
    return {id: file.getId(), name: file.getName(), mimeType: file.getMimeType(), size: file.getSize()};
  });
}
function moveFiles_(files, folder) {
  files.forEach(f => {
    try { DriveApp.getFileById(f.id).moveTo(folder); } catch (e) { console.error('Could not move file ' + f.id + ': ' + e); }
  });
}

function findJobByToken_(token) {
  token = String(token || '');
  if (token.length < 30) return null;
  return findJob_('Access Token', token);
}
function findJobById_(id) { return findJob_('Job ID', String(id || '')); }

function findJob_(header, value) {
  const rows = getSpreadsheet_().getSheetByName('Jobs').getDataRange().getValues();
  if (rows.length < 2) return null;
  const idx = rows[0].indexOf(header);
  if (idx < 0) throw new Error('The Jobs sheet is missing the required column: ' + header + '. Please do not delete or rename the database headings.');
  const s = v => v instanceof Date ? formatDate_(v) : String(v == null ? '' : v);

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idx]) !== value) continue;
    const r = rows[i];
    return {
      row: i + 1, jobId: s(r[0]), clientName: s(r[2]), clientEmail: s(r[3]), company: s(r[4]),
      reference: s(r[5]), project: s(r[6]), description: s(r[7]), artworkType: s(r[8]),
      instructions: s(r[9]), deadline: s(r[10]), jobFolderId: s(r[11]), artworkFolderId: s(r[12]),
      revisionsFolderId: s(r[13]), approvedFolderId: s(r[14]), reportsFolderId: s(r[15]),
      filesJson: s(r[16]), version: Number(r[17]), token: s(r[18]), status: s(r[19]),
      feedback: s(r[20]), reportId: s(r[22]), revoked: r[23] === true
    };
  }
  return null;
}

function createApprovalReport_(job, fullName, email, date, comments) {
  const doc = DocumentApp.create('INKPACT Approval - ' + job.reference + ' - V' + job.version);
  const body = doc.getBody();
  body.appendParagraph('INKPACT').setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph('CLIENT ARTWORK APPROVED').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('This document confirms that the client named below approved the specific artwork version recorded in this report.');
  body.appendHorizontalRule();
  const rows = [
    ['Client', job.clientName],
    ['Company', job.company || '-'],
    ['Job reference', job.reference],
    ['Project', job.project],
    ['Artwork version', 'Version ' + job.version],
    ['Artwork filename(s)', parseFiles_(job.filesJson).map(f => f.name).join(', ')],
    ['Approved by', fullName],
    ['Client email', email],
    ['Approval date and time', Utilities.formatDate(date, Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm:ss')],
    ['Approval confirmation', 'Client confirms they reviewed the displayed artwork and approve this version for production.'],
    ['Client comments', comments || 'None']
  ];
  const table = body.appendTable(rows);
  for (let i = 0; i < table.getNumRows(); i++) table.getRow(i).getCell(0).editAsText().setBold(true);
  body.appendParagraph('');
  body.appendParagraph('INKPACT | Artwork Approval Record').setItalic(true);
  doc.saveAndClose();

  const docFile = DriveApp.getFileById(doc.getId());
  const pdf = docFile.getAs(MimeType.PDF).setName('Approval Report - ' + job.reference + ' - V' + job.version + '.pdf');
  const report = DriveApp.getFolderById(job.reportsFolderId).createFile(pdf);
  docFile.setTrashed(true);
  return report;
}

/* ------------------------- Validation and small helpers ------------------------- */

function validateAdmin_(pin) {
  if (ADMIN_PIN === 'CHANGE-THIS-TO-A-LONG-UNIQUE-PIN') throw new Error('Set your own ADMIN_PIN in Code.gs before using the portal.');
  if (!pin || String(pin) !== ADMIN_PIN) throw new Error('Incorrect staff PIN.');
}
function validateJobFields_(p) {
  ['clientName', 'clientEmail', 'jobRef', 'projectTitle'].forEach(k => {
    if (!clean_(p[k])) throw new Error('Please complete all required job details.');
  });
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean_(p.clientEmail))) throw new Error('Enter a valid client email address.');
}
function validateUploadedFiles_(files) {
  if (!Array.isArray(files) || !files.length) throw new Error('Please upload at least one artwork file.');
  if (files.length > MAX_FILES_PER_UPLOAD) throw new Error('A maximum of ' + MAX_FILES_PER_UPLOAD + ' files can be uploaded at once.');
  files.forEach(f => { if (!f || !f.id) throw new Error('An uploaded file is missing its reference. Please upload it again.'); });
}
function validArtworkMime_(name, mimeType) {
  const ext = (String(name).split('.').pop() || '').toLowerCase();
  const expected = ext === 'pdf' ? 'application/pdf' : ext === 'png' ? 'image/png' : (ext === 'jpg' || ext === 'jpeg') ? 'image/jpeg' : '';
  if (!expected || (mimeType && String(mimeType).toLowerCase() !== expected)) throw new Error('Only PDF, PNG and JPG/JPEG files are allowed.');
  return expected;
}
/** Checks the first bytes (Apps Script bytes are signed, so 0x89 is -119, 0xFF is -1, 0xD8 is -40). */
function matchesFileType_(b, mime) {
  if (mime === 'application/pdf') return b[0] === 37 && b[1] === 80 && b[2] === 68 && b[3] === 70;
  if (mime === 'image/png') return b[0] === -119 && b[1] === 80 && b[2] === 78 && b[3] === 71;
  if (mime === 'image/jpeg') return b[0] === -1 && b[1] === -40;
  return false;
}
function staffEmail_() { return STAFF_EMAIL || Session.getEffectiveUser().getEmail(); }
function parseFiles_(json) { try { return JSON.parse(json || '[]'); } catch (e) { return []; } }
function clientLink_(token) { return ScriptApp.getService().getUrl() + '?token=' + encodeURIComponent(token); }
function newToken_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); }
function clean_(v) { return String(v == null ? '' : v).replace(/[<>]/g, '').trim().slice(0, 2000); }
function safeFolderName_(v) { return String(v || 'Untitled').replace(/[\\/:*?"<>|#%{}~&]/g, '-').trim().slice(0, 100) || 'Untitled'; }
function safeFileName_(v) { return String(v || 'artwork').replace(/[\\/:*?"<>|]/g, '-').slice(0, 150); }
function formatDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm');
  return String(v == null ? '' : v);
}
