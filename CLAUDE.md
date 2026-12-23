# Working on this app

## Apps Script backend: always version-stamp it
Keith pastes the Google Apps Script backend by hand, so every backend file you give him must make the version obvious:

1. The very first lines of the file are a header with a version number and the date and time (Central):
   ```
   // ============================================================
   // MASLIN GARAGE BACKEND · vN.N · YYYY-MM-DD HH:MM CT
   // (one line on what changed)
   // ============================================================
   var SCRIPT_VERSION = 'vN.N · YYYY-MM-DD HH:MM';
   ```
2. Bump the number and time on every change, however small.
3. Put the version in the file name you send (e.g. `..._backend_v5.5.gs`).
4. The script returns `SCRIPT_VERSION` in its responses (as `script`), and the app shows it in Settings or the footer, so Keith can confirm which version is actually deployed (not just pasted). If the script doesn't report one, the app says "v? (older script)".
5. Keep the current backend source committed in this repo under `backend/` (no secrets in it: passwords and API keys live in Script Properties), so it's never lost between chats.
6. Remind him that pasting isn't enough: Deploy → Manage deployments → edit → Version: New version → Deploy.

## Weekly parts sweep (scheduled Claude task)
`parts.json` in the repo root maps car id → service item id → parts text (part numbers, spec, amount). It must never
contain a VIN, plate or anything personal: this repo is public.

How the app uses it (`loadParts` in index.html):
- A blank Parts line is filled from the file, and the line's `partsSrc` remembers that text.
- While a line still equals its `partsSrc` (nobody edited it), a newer entry in the file replaces it. So upgrading a
  "(best guess)" to a confirmed number in parts.json updates the app by itself.
- A line someone edited (it no longer equals `partsSrc`) is never overwritten.
- For edited lines, put a suggestion under `"_suggest"`: `{"<car>": {"<item>": {"was": "<the edited text exactly as
  it is in the sheet>", "now": "<confirmed text>", "why": "<source, month checked>"}}}`. The app shows it as a
  "Suggested fix" card with Use it / Keep mine, only while the line still reads `was`. Keep mine is stored in the
  sheet's Schedule column `partsDismiss` (= the `now` text); don't suggest that same text again.
- Mark anything not confirmed with "(best guess)". Remove a `_suggest` entry once its line no longer reads `was`.

The family's current lines (with partsSrc / partsDismiss) are in the Google Sheet "Maslin Garage Backend",
Schedule tab.
