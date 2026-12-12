# Data backups

The app's data lives in two Google Sheets (see the main README). A dated snapshot of both was taken on **2026-12-12**:

- `AI Messaging Guide - Data` (Messaging + Settings tabs)
- `AI Messaging Guide - Suggestions`

**The files themselves are not committed here** because this repo is currently public and the sheets contain client messaging and staff email addresses. Files are ignored by `.gitignore`. If the repo is made private, drop dated `.xlsx` files into this folder (e.g. `2026-12-12/`) and remove the ignore rule.

Where the 2026-12-12 backup is stored: the project's shared files, `ai-messaging-backup/2026-12-12/`.

## How to take a backup
In each sheet: File > Download > Microsoft Excel (.xlsx). Name it `<sheet name>_YYYY-MM-DD.xlsx`.

## How to restore
Open the backup in Google Sheets, then copy each tab's rows into the matching tab of the live sheet (keep the header row exactly as is). Do not rename tabs; the script finds them by name.
