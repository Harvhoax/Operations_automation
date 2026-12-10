# Operations automation

Scripts for SocialMint's internal client operations.

## Onboarding form

`onboarding-form.gs` creates the client onboarding Google Form and sends its responses to the client tracker spreadsheet.

1. Copy `config.example.gs` to `config.gs` and fill in your Drive IDs.
2. Create a project at script.google.com and add both files.
3. Run `createOnboardingForm` and approve the permission prompt.
