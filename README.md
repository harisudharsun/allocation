# Account Allocation 2026

A website to view, add and edit records on the **2026 Account Allocation** worksheet of a local Excel workbook, with an optional email notification after each save.

## Run it
    npm install
    npm start
Open http://localhost:3000. The app uses `Copy of Client Account Allocation_2026.xlsx` in this folder.

- **Close the workbook in Excel before saving**, otherwise the app refuses to write.
- A copy of the file is put in `backups/` before every save (the latest 50 are kept).
- Another file can be used by setting the `WORKBOOK` environment variable to its full path.
- **Email:** by default, confirming downloads a draft (`.eml`). Open it in Outlook and press Send. To send directly from the app, set `SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASS` and `SMTP_FROM` before `npm start`.
- The app has no sign-in and only accepts connections from this computer.

## Modules
- **Existing:** search, filter, sort and edit records.
- **Add New:** a form with one field per Excel column.

## How it behaves
| Topic | Behavior |
|---|---|
| Worksheet | Only the 2026 Account Allocation sheet and its table are read or written. |
| Columns | The table and form are built from the sheet's headers, so new columns appear automatically. |
| Editing | Only the cells you changed are written. Formulas and in-cell images are read-only. |
| Adding | The row is appended to the end of the Excel table. |
| Required | Segment, Account Name, Client Service Classification, CS Allocation, Account Manager (change in `config.js`). Older rows that are missing one can still be edited. |
| Duplicates | A repeated Account Name is blocked. A repeated MDM ID asks for confirmation, because the sheet already contains some. |
| Conflicts | If the row changed in Excel while you were editing it, nothing is saved. |
| Sync | Reloads every 60 seconds, when you return to the tab, before each save, and on **Refresh**. |
| Email | Send or Skip, then compose, review, and **Confirm & Create draft** (**Confirm & Send** with a mail server). Nothing is sent or drafted without that last click. |
| Deleting | Not offered. |

## Limits
- One computer only: there is no sign-in, so the app does not accept connections from other machines.
- Another program writing the file at the exact moment of a save could be overwritten; Excel is detected and blocks saving.

## Tests
    npm test          # data rules
    npm run test:ui   # full browser flow on a temporary copy of the workbook (needs Microsoft Edge)
