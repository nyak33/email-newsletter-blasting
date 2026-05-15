# Google Apps Script Newsletter Email Automation

A beginner-friendly Google Apps Script project that sends personalized newsletter emails from a Google Sheet using a Gmail draft as the template.

## Features

- Reads recipient details from Google Sheets.
- Uses a Gmail draft as the email template.
- Replaces placeholders such as `{{name}}`, `{{company}}`, `{phone}`, `{wa_text}`, and `{{CtaLabel}}`.
- Sends a test email to the active user before live sending.
- Sends live emails to unsent recipients only.
- Updates each row with send status, sent date, and error message.
- Skips duplicate sends by checking the `Status` column.
- Checks email syntax and highlights invalid emails.
- Shows the remaining daily email quota.
- Uses a script lock to avoid two runs sending at the same time.
- Retries temporary Gmail errors with exponential backoff.

## Tools Used

- Google Apps Script
- Google Sheets
- Gmail Drafts
- GmailApp and SpreadsheetApp services

## Files

- `Code.gs` - Main Apps Script source code.
- `CheckEmailValidity.gs` - Utility for marking invalid email addresses.
- `CheckEmailQuota.gs` - Utility for checking remaining daily email quota.
- `appsscript.json` - Apps Script project manifest.
- `sample_draft_template.html` - Safe sample email template.
- `sample_sheet_structure.md` - Example Google Sheet layout.
- `sample_recipients.csv` - Dummy recipient data for testing the sheet format.
- `.gitignore` - Keeps local credentials and generated files out of Git.

## Setup

1. Create a Google Sheet.
2. Add a sheet named `control_panel`.
3. Add a recipient sheet, for example `recipients`.
4. Copy the structure from `sample_sheet_structure.md`.
5. Create a Gmail draft that contains placeholders such as:

   ```html
   Hi {{name}},

   We would love to introduce our newsletter to {{company}}.

   <a href="https://wa.me/{phone}?text={wa_text}">{{CtaLabel}}</a>
   ```

   You can also use `sample_draft_template.html` as a safe starter template.

6. Open **Extensions > Apps Script** from the Google Sheet.
7. Add the `.gs` files and `appsscript.json` to the Apps Script project.
8. Reload the Google Sheet.
9. Use the **Newsletter Email** menu.
10. Run **Check Email Validity**.
11. Run **Check Email Quota**.
12. Run **Test Run** first.
13. If the test looks correct, run **Send Live**.

## Control Panel Values

| Cell | Purpose | Example |
| --- | --- | --- |
| `B12` | Recipient sheet name | `recipients` |
| `C12` | Sender name | `Your Company` |
| `D12` | WhatsApp phone number | `60123456789` |
| `B14` | CTA button label | `Contact Us` |
| `C14` | Gmail draft subject | `Newsletter Template` |
| `B16` | WhatsApp message text | `Hi, I would like to learn more.` |
| `E12:E20` | Optional subject rotation list | `Quick update for you` |

## Recipient Sheet Columns

| Column | Header | Description |
| --- | --- | --- |
| A | Company | Recipient company name |
| B | Name | Recipient name |
| C | Email | Recipient email address |
| D | Status | Empty, `Sent - runId`, or `Failed` |
| E | Sent At | Date and time the email was sent |
| F | Error Message | Error details if sending failed |
| G | Email Status | Email syntax check result |

## Privacy Note

This repository uses dummy sample data only. Do not commit real recipient emails, Gmail draft content, script IDs, deployment IDs, tokens, API keys, or private Google Sheet links.

Before publishing to GitHub, review the files and confirm that all data is fake or generic.
