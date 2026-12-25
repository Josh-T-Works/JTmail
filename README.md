# JTmail

JTmail is a command-line email automation tool built with Python, Microsoft Outlook, and Google Gemini AI. It streamlines B2B cold outreach and follow-up campaigns by generating personalized icebreakers, attaching marketing assets, tracking sent history, and enforcing Do-Not-Contact lists.

## Features

- **AI-Powered Personalization:** Uses Google Gemini (`gemini-2.5-flash`) to generate concise, natural-sounding opening lines based on each lead's company description and SEO metadata.
- **Cold & Follow-Up Campaigns:** Supports initial outreach and automated follow-ups based on a customizable minimum number of days since last contact.
- **Industry-Specific Templates:** Includes built-in HTML email templates tailored for *Food & Beverage* and *Sports Teams & Organizations*.
- **Outlook Integration:** Sends emails directly through your local Microsoft Outlook client with inline images and PDF attachments.
- **Duplicate & DNC Protection:** Automatically skips previously contacted leads (`sent.csv`) and companies listed in your Do-Not-Contact list (`do_not_contact.txt`).
- **Rate Limiting & Tracking:** Includes a 30-second cooldown between emails to help avoid spam filters, and tracks daily and total sent counts.
- **Optional License Verification:** Includes a Google Sheets integration (`gspread`) to validate authorized users.

## Prerequisites

- **Operating System:** Windows (required for `pywin32` / Outlook COM automation)
- **Email Client:** Microsoft Outlook desktop application configured with your sender account
- **Python:** Python 3.10 or higher (uses `match/case` syntax)
- **API Keys:** A Google Gemini API key

## Installation

1. **Clone or download** this repository to your local machine.

2. **Install the required Python packages:**
   ```bash
   pip install pywin32 pandas python-dotenv google-generativeai gspread google-auth
   ```

3. **Create a `.env` file** in the project root directory:
   ```env
   GOOGLE_API_KEY=your_gemini_api_key_here
   EMAIL_ADDRESS=your_authorized_email@example.com
   ```
   *(Note: `EMAIL_ADDRESS` is only required if you enable the Google Sheets license check.)*

## Required Local Files

Ensure the following files exist in the same directory as the script before running:

| File | Purpose |
| :--- | :--- |
| `sent_data.txt` | Tracks send counts. Initialize with: `0, 0, 01-01-2026` |
| `sent.csv` | Logs sent emails. Initialize with headers: `First Name,Email,Company,Industry,Date,Follow Up` |
| `do_not_contact.txt` | Plain text list of company names to skip (one per line). Created automatically when using menu option `[3]`. |
| `YourPhotoOrLogo.png` | Inline signature image embedded in outgoing emails. |
| `YourProductList.pdf` | PDF attachment sent with each email. |
| `service_account.json` | *(Optional)* Google Cloud service account credentials for license checking via Google Sheets. |

## Input CSV Format

For **Cold Emails**, your input `.csv` spreadsheet should include the following columns:

- `First Name`
- `Email`
- `Company`
- `Company Description`
- `Company SEO Description`

## Usage

Run the script from your terminal:

```bash
python jtmail.py
```

Follow the interactive menu prompts:

1. **Send Cold Emails:** Provide the path to your lead CSV, choose how many emails to send, and select the target industry.
2. **Send Follow-Up Emails:** Reads from `sent.csv` and follows up with leads contacted at least *N* days ago.
3. **Add to Do-Not-Contact List:** Appends a company name to `do_not_contact.txt`.
4. **Exit JTmail:** Closes the application.

## Customization

Before running a live campaign, update the placeholder values in the script:

- **Sender Account:** Replace `"youremail@provider.com"` with the exact SMTP address configured in your Outlook client.
- **Attachments:** Replace `YourPhotoOrLogo.png` and `YourProductList.pdf` with your actual filenames.
- **Email Templates:** Update the sender name, company details, website URLs, and copy inside `generate_email()`.
- **Preview Mode:** To review emails before sending, replace `mail.Send()` with `mail.Display()`.
- **License Check:** Uncomment the `check_license()` block in the main loop and configure `SHEET_NAME` if you want to enforce Google Sheets authorization.

## Compliance Note

Always ensure your outreach complies with applicable email marketing regulations (such as the CAN-SPAM Act), including maintaining an accurate physical mailing address, truthful subject lines, and honoring opt-out/unsubscribe requests promptly.