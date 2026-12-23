# Outlook Drafts Web App

A local Flask web app that prepares a separate Outlook email draft for each recipient, with the same subject, body and attachment. It was built for recruitment work, such as sending a CV to several contacts, where each email should be reviewed before it is sent.

The app never sends an email. It opens the drafts in Outlook, and the user reviews and sends them.

## Tech stack

Python, Flask, pywin32 (Outlook automation), HTML and CSS

## Prerequisites

- Windows
- Classic Outlook for desktop, with an account set up. The "new Outlook" does not support this kind of automation
- Python 3.12 or later

## Installation

```bash
git clone https://github.com/Tamar401/outlook-drafts-webapp-.git
cd outlook-drafts-webapp-
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Usage

```bash
python app.py
```

1. Open http://127.0.0.1:5000
2. Enter a subject, a message and the recipients, separated by commas or semicolons.
3. Attach a file and submit the form.
4. Review the drafts that open in Outlook, and send them.

The app is meant for local use only: it runs in Flask debug mode with a development secret key.
