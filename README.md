# Fuse Clause Bank (Word add-in)

A Word task pane that searches Fuse Law's clause library in SharePoint and inserts clauses at the cursor.

## Files

| File | What it is |
|---|---|
| `manifest.xml` | Tells Word where the add-in lives. Replace `https://YOUR-HOST/fuse-clause-bank` throughout before uploading. |
| `config.js` | Entra client ID, tenant ID, SharePoint site and library name. The only file you normally edit. |
| `taskpane.html` / `.css` / `.js` | The pane itself. |
| `demo-clauses.js` | Sample clauses shown in demo mode, before SharePoint is connected. |
| `commands.html` | Required stub for the ribbon button. |
| `lib/` | Microsoft's sign-in library (MSAL) and Mammoth (clause preview). |
| `assets/` | Ribbon and add-in icons. |

## How it works

- Clauses are individual `.docx` files in the SharePoint library named in `config.js`.
- Category comes from a `Category` column if the library has one, otherwise from the subfolder the file sits in.
- `Keywords` and `Notes` columns (optional) are searched and shown.
- Sign-in uses the Microsoft 365 account already signed in to Word (nested app authentication). The add-in can only read what that person can already open in SharePoint.
- Insert replaces the current selection, or drops in at the cursor. Same-named styles in the document win, so clauses saved in the firm template's styles take on the document's numbering.
- After insert, any `[bracketed text]` in the clause is offered as a fill-in form. Blank answers leave the brackets in place.
- Favourites and Recent are stored per user, per computer.

See the setup guide for the step-by-step.
