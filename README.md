# Operations automation

Scripts for SocialMint's internal client operations.

## Tracker helper

`tracker-helper.gs` runs inside the client tracker spreadsheet.

1. Open the tracker, then Extensions > Apps Script.
2. Paste the file, save, choose `setup` in the toolbar and press Run once. Approve Google's permission prompt.

After that it:
- sets "Stage since" and logs to a History tab whenever Stage changes;
- creates the client onboarding form and a team-only "Add a client" form, and puts both links on the Start here tab;
- adds a row to Clients for each "Add a client" submission.
