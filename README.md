# Alphabet Support Portal

A Google Apps Script support portal that reads support email, tracks tickets in Google Sheets, proposes calendar calls, and uses DeepSeek to review conversations for escalation.

## Files

- `code.gs` — Apps Script backend and web app handlers
- `index.html` — support portal interface
- `appscript.json` — Apps Script manifest, OAuth scopes, and web app access settings

## Setup

1. Create an Apps Script project and add `code.gs` and `index.html`.
2. Add the contents of `appscript.json` as the project's manifest (`appsscript.json`).
3. Set the script properties `ALPHABET_AI_API_KEY` to your DeepSeek API key and `ALPHABET_MANAGER_EMAIL` to the manager's email. Do not put credentials in source code.
4. Run the project's setup/authorization flow and review the requested Gmail, Sheets, Drive, Calendar, and external request scopes.
5. Deploy as a web app. The manifest currently allows anonymous access; restrict access if the portal should only be used by signed-in users.

The spreadsheet ID is created and stored automatically on first use. The code expects a DeepSeek-compatible chat completions endpoint.

## Security

Keep API keys and other credentials in Apps Script Script Properties. Rotate any key that has been committed or shared. The web app manifest currently uses `ANYONE_ANONYMOUS`, so anyone with the deployed URL may access the app; review that setting before deployment.
