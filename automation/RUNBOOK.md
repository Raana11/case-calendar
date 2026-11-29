# Automatic sync – runbook

The cloud routine follows these steps twice a day (8 AM and 6 PM IST). Everything it needs
is in this folder; `config.json` has the Google Sheet IDs and the Drive "Excel Inbox" folder.
Officer e-mail addresses are given to the routine privately (CC_EMAILS) and never stored here.

Run commands from the repository root. Stop and report if any step fails; never push a
half-finished change.

1. **Setup.** `cd automation && npm install --silent && cd ..`

2. **Read the three sheets.** For each ROLE in `DEO`, `ALO1`, `ALO2`: Google Sheets `get_values`
   with spreadsheetId `config.sheets[ROLE]` and range `Cases!A:K`. Save the exact JSON result to
   `automation/in/raw_ROLE.json`, then run `node automation/sync.js ingest ROLE automation/in/raw_ROLE.json`.
   If a read or an ingest fails (for example "the header row of the sheet was changed"), STOP: do not
   build, write sheets or push.

3. **New Excel?** Google Drive `search_files` with query
   `parentId = '<config.drive_inbox_folder>' and title contains 'Court_Cases_Report' and trashed = false`,
   `orderBy: "modifiedTime desc"`, `pageSize: 1`. Compare its id and modifiedTime with
   `node automation/sync.js excel-last`. If different, `download_file_content` it; the tool saves the
   .xlsx to a local file and prints the path. Use that path in step 4 and afterwards run
   `node automation/sync.js excel-seen <id> <modifiedTime>`. If there is no new file, skip.

4. **Build.** `CC_EMAILS='<json>' node automation/sync.js build [--excel <path>]`, then read
   `automation/out/summary.json`. If build fails (for example "codes were cleared in the sheet at
   once"), STOP and report the message.

5. **Write the sheets.** For each ROLE: read `automation/out/sheet_ROLE.json`; Google Sheets
   `batch_clear_values` with ranges `[clear]`, then `update_values` with its `range` and `values`
   exactly as in the file; then `node automation/sync.js confirm ROLE`. Never touch the
   "How to fill" tab or formatting.

6. **Publish.** `git add -A data.json cases-info.json history automation && git commit -m "<summary.commitMessage>"`
   (skip if nothing changed) and `git push origin HEAD:main`. If the push is rejected because
   main moved, `git pull --rebase origin main` and push again once.

7. **E-mails – evening run only (after 15:00 IST).** For each `automation/out/email_ROLE.json`, Gmail
   `send_message` with exactly its `to`, `subject`, `htmlBody`, `body`. Never add or change recipients.

8. **Report** in Telugu, 3–6 short lines: Excel used (or "no new Excel"), changes applied per officer,
   cases added by ALO-1, hearings tomorrow and in the next 7 days, sheet rows, e-mails sent, and any
   problem. If the newest Excel in the inbox is more than a day old, remind the owner to upload today's.
