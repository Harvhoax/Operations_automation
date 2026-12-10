// SocialMint tracker helper. Paste into the tracker: Extensions > Apps Script.
// Then pick "setup" in the toolbar, press Run once, and approve Google's prompt.
//
// What it does after that, with no further clicks:
// - When someone changes Stage on the Clients tab, "Stage since" is set to today
//   and the change is written to the History tab.
// - Creates the client onboarding form (send its link to new clients).
// - Creates an internal "Add a client" form, so sales staff can add a client
//   from their phone without touching the sheet.

const CLIENTS = 'Clients';
const HISTORY = 'History';
const COL = { client: 1, stage: 2, waitingOn: 3, stageSince: 10, email: 11, notes: 12, owner: 15, phone: 17 };

// Runs by itself on every edit. Only acts on the Stage column of Clients.
function onEdit(e) {
  const sheet = e.range.getSheet();
  if (sheet.getName() !== CLIENTS || e.range.getColumn() !== COL.stage || e.range.getRow() < 2) return;
  if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;
  const row = e.range.getRow();
  const newStage = e.range.getValue();
  if (newStage === '' || newStage === e.oldValue) return;
  const today = new Date();
  sheet.getRange(row, COL.stageSince).setValue(today);
  const client = sheet.getRange(row, COL.client).getValue();
  const who = Session.getActiveUser().getEmail() || 'someone';
  logHistory_(today, client, e.oldValue || '(new)', newStage, who);
}

function logHistory_(when, client, from, to, who) {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(HISTORY);
  if (!h) {
    h = ss.insertSheet(HISTORY);
    h.appendRow(['When', 'Client', 'From stage', 'To stage', 'Changed by']);
    h.setFrozenRows(1);
    h.getRange('A:A').setNumberFormat('d mmm yyyy, hh:mm');
  }
  h.appendRow([when, client, from, to, who]);
}

// Run once.
function setup() {
  const ss = SpreadsheetApp.getActive();
  const folder = DriveApp.getFileById(ss.getId()).getParents().next();

  // History tab
  logHistory_(new Date(), '(setup)', '', '', 'script');

  // 1. Client onboarding form (for clients)
  const onboard = FormApp.create('SocialMint client onboarding');
  onboard.setDescription('A few details so we can plan your content. Please do not share any passwords.');
  const t = (f, title, req) => f.addTextItem().setTitle(title).setRequired(req);
  const p = (f, title, req) => f.addParagraphTextItem().setTitle(title).setRequired(req);
  t(onboard, 'Business name', true);
  t(onboard, 'Contact person', true);
  t(onboard, 'Email', true);
  t(onboard, 'Phone / WhatsApp', true);
  t(onboard, 'Instagram handle', false);
  p(onboard, 'Address', true);
  onboard.addDateItem().setTitle('Opening date (if not open yet)');
  p(onboard, 'Link to your logo files', false);
  t(onboard, 'Brand colours', false);
  p(onboard, 'Menu, products or services (text or a link)', true);
  p(onboard, 'What should we always do?', false);
  p(onboard, 'What should we never do?', false);
  p(onboard, 'Pages or brands whose content you like', false);
  t(onboard, 'Best days and times for a shoot', false);
  onboard.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  DriveApp.getFileById(onboard.getId()).moveTo(folder);

  // 2. Internal "Add a client" form (for the team)
  const add = FormApp.create('SocialMint: add a client (team only)');
  add.setDescription('Fill this when a deal is won. The client appears on the tracker and the welcome draft follows within 3 hours.');
  t(add, 'Business name', true);
  t(add, 'Client email', true).setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
  t(add, 'WhatsApp number (with 91, digits only)', false);
  add.addListItem().setTitle('Owner').setChoiceValues(['Tushar', 'Sriram', 'Gokul']).setRequired(true);
  p(add, 'Notes', false);
  DriveApp.getFileById(add.getId()).moveTo(folder);
  ScriptApp.newTrigger('onAddClient').forForm(add).onFormSubmit().create();

  // Put both links on the Start here tab
  const guide = ss.getSheetByName('Start here');
  if (guide) {
    guide.getRange('B28').setValue('Links made by setup');
    guide.getRange('B29:C30').setValues([
      ['Client onboarding form (send to clients)', onboard.getPublishedUrl()],
      ['Add a client (team only, works on a phone)', add.getPublishedUrl()],
    ]);
  }
  Logger.log('Onboarding form: ' + onboard.getPublishedUrl());
  Logger.log('Add a client form: ' + add.getPublishedUrl());
}

// Runs by itself when the team submits "Add a client".
function onAddClient(e) {
  const a = {};
  e.response.getItemResponses().forEach(r => { a[r.getItem().getTitle()] = r.getResponse(); });
  const sheet = SpreadsheetApp.getActive().getSheetByName(CLIENTS);
  const names = sheet.getRange(2, COL.client, sheet.getMaxRows() - 1, 1).getValues();
  const i = names.findIndex(r => r[0] === '');
  if (i < 0) throw new Error('Clients tab is full: add more rows.');
  const row = i + 2;
  const today = new Date();
  sheet.getRange(row, COL.client).setValue(a['Business name']);
  sheet.getRange(row, COL.stage).setValue('0 · Deal won');
  sheet.getRange(row, COL.waitingOn).setValue('Us');
  sheet.getRange(row, COL.stageSince).setValue(today);
  sheet.getRange(row, COL.email).setValue(a['Client email']);
  sheet.getRange(row, COL.notes).setValue(a['Notes'] || '');
  sheet.getRange(row, COL.owner).setValue(a['Owner']);
  const phone = String(a['WhatsApp number (with 91, digits only)'] || '').replace(/\D/g, '');
  sheet.getRange(row, COL.phone).setNumberFormat('@').setValue(phone);
  logHistory_(today, a['Business name'], '(new)', '0 · Deal won', 'Add a client form');
}
