// Run once at script.google.com: new project, add config.gs and this file, run createOnboardingForm.
// It creates the onboarding form, moves it to "SocialMint Clients" and
// sends responses to a new tab in the client tracker.

function createOnboardingForm() {
  const form = FormApp.create('SocialMint client onboarding');
  form.setDescription('A few details so we can plan your content. Please do not share any passwords.');

  const short = (title, required) => form.addTextItem().setTitle(title).setRequired(required);
  const long = (title, required) => form.addParagraphTextItem().setTitle(title).setRequired(required);

  short('Business name', true);
  short('Contact person', true);
  short('Email', true);
  short('Phone / WhatsApp', true);
  short('Instagram handle', false);
  long('Address', true);
  form.addDateItem().setTitle('Opening date (if not open yet)');
  long('Link to your logo files (Drive or any shared link)', false);
  short('Brand colours', false);
  long('Menu, products or services (text or a link)', true);
  long('What should we always do?', false);
  long('What should we never do?', false);
  long('Pages or brands whose content you like', false);
  short('Best days and times for a shoot', false);

  form.setDestination(FormApp.DestinationType.SPREADSHEET, TRACKER_ID);
  DriveApp.getFileById(form.getId()).moveTo(DriveApp.getFolderById(CLIENTS_FOLDER_ID));

  Logger.log('Send this link to clients: ' + form.getPublishedUrl());
  Logger.log('Edit the form here: ' + form.getEditUrl());
}
