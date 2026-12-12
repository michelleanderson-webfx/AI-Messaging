# AI Messaging Guide

A Google Apps Script web app (V8) that gives account teams approved client messaging for AI-related concerns. Cards live in a Google Sheet. Anyone in the WebFX domain can view; listed editors can change cards; anyone can submit suggestions. A Friday 8 a.m. trigger emails a digest of new suggestions.

## Files (`src/`)
| File | What it is |
|---|---|
| `Code.gs` | Server code: `doGet`, `setup`, card save/delete, suggestions, weekly digest |
| `Seed.gs` | Starting cards used by `setup()` |
| `Index.html` | The whole front end |
| `appsscript.json` | Manifest: runs as the deploying user, domain-only access, scopes for Sheets, mail, triggers, email |

## Where the data lives
Created by `setup()`, ids stored in Script Properties (`DATA_ID`, `SUGGEST_ID`):
- **AI Messaging Guide - Data**: `Messaging` tab (one row per card) and `Settings` tab (editors, teams, digest recipients)
- **AI Messaging Guide - Suggestions**: one row per suggestion

## Change log
| Date | Change |
|---|---|
| 2026-12-12 | TEST copy only: pink page background so it is easy to tell from live. Not in `src/`; do not copy to live. See "TEST copy" below. |
| 2026-12-12 | First save of the live app into GitHub. Code copied as of the script's last edit on 2026-10-27. No code changes. Data backup taken. Private TEST copy created. |

## How to test
1. Open the **TEST** copy in Drive: "AI Messaging Guide - TEST (private sandbox)".
2. Run `setup()` once so it creates its own TEST sheets (Script Properties are not copied from live).
3. Load the latest data backup into the TEST sheets (see `data-backup/README.md`).
4. Deploy as a web app (domain access) and try it. Never point TEST at the live sheets.
5. When happy, make the same small edit in the live script, publish, and tag the version in GitHub.

## TEST copy (pink background)
The private TEST script has one extra line that is **not** in `src/Index.html`, so live never gets it. In the TEST copy's `Index.html`, directly above `</style>`:

```
body, .searchbar { background: #FFC7E0 !important; }
```

Added 2026-12-12. If you refresh TEST from `src/`, paste this line back in. Never paste it into the live script.

## How to restore
- **Code:** paste each file in `src/` back into the matching file in the Apps Script editor, then Deploy > Manage deployments > edit > new version.
- **Data:** see `data-backup/README.md`.

## Rules for this repo
Never push to `main`; use a branch and PR. Make small edits on top of the live file. Update this README in every PR.
