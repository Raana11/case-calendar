# Automatic sync – runbook

The cloud routine follows these steps twice a day: the **morning run** starts at 8 AM IST and the
**evening run** at 7 PM IST. Everything it needs is in this folder; `config.json` has the Google
Sheet IDs and the Drive "Excel Inbox" folder. Officer e-mail addresses (and the owner's copy
address, key `cc`) are given to the routine privately (CC_EMAILS) and never stored here.

Run commands from the repository root. Stop and report if any step fails; never push a
half-finished change. All times are India time (IST, UTC+5:30): check with `TZ=Asia/Kolkata date`.

1. **Setup.** `cd automation && npm install --silent && cd ..`

2. **Latest Excel.** Google Drive `search_files` with query
   `parentId = '<config.drive_inbox_folder>' and title contains 'Court_Cases_Report' and trashed = false`,
   `orderBy: "modifiedTime desc"`, `pageSize: 1`. Compare its id and modifiedTime with
   `node automation/sync.js excel-last`. If different (a NEW Excel), or if this is the evening run,
   `download_file_content` it; the tool saves the .xlsx to a local file and prints the path (EXCEL).
   Remember whether it was new. Officers or the owner may upload it at any time; the newest file wins.

3. **Cause list – evening run only.** Skip on the morning run, and on Saturday evening (no list
   for Sunday). Otherwise repeat until done:
   - Download the daily list (aphc.gov.in needs a browser User-Agent; retry up to 3 times):
     `curl -sS -A "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_0) AppleWebKit/537.36 Chrome/120 Safari/537.36" --max-time 90 -o /tmp/daily.pdf https://aphc.gov.in/Hcdbs/upload/apclist.pdf`
   - `node automation/sync.js causelist /tmp/daily.pdf <EXCEL>`
     - exit 0: the next court day's list was added to data.json. Done.
     - exit 3: that list is already in data.json. Done.
     - exit 2, or the download failed: not published yet. If it is before 23:30 IST, run `sleep 590`
       and try again (keep waiting quietly, about every 10 minutes). At 23:30 IST give up and continue
       with step 4; mention "cause list not published by 23:30" in the report and e-mails are still sent.
     - exit 1: an error. Report it, and continue with step 4 without the cause list.

4. **Read the three sheets** (after step 3, so the officers' latest entries are included). For each
   ROLE in `DEO`, `ALO1`, `ALO2`: Google Sheets `get_values` with spreadsheetId `config.sheets[ROLE]`
   and range `Cases!A:K`. Save the exact JSON result to `automation/in/raw_ROLE.json` (write it with
   a script or the Write tool; do not retype it), then run
   `node automation/sync.js ingest ROLE automation/in/raw_ROLE.json`.
   If a read or an ingest fails (for example "the header row of the sheet was changed"), STOP: do not
   build, write sheets or push.

5. **Build.** `CC_EMAILS='<json>' node automation/sync.js build [--excel <EXCEL>]`; pass `--excel`
   when step 2 downloaded a file. Then read `automation/out/summary.json`. If build fails (for
   example "codes were cleared in the sheet at once"), STOP and report the message. After a
   successful build with a NEW Excel, run `node automation/sync.js excel-seen <id> <modifiedTime>`.

6. **Write the sheets.** For each ROLE: read `automation/out/sheet_ROLE.json`; Google Sheets
   `batch_clear_values` with ranges `[clear]`, then `update_values` with its `range` and `values`
   exactly as in the file (a large sheet may be written in two consecutive row ranges); then
   `node automation/sync.js confirm ROLE`. Never touch the "How to fill" tab or formatting.

7. **Publish.** `git add -A data.json cases-info.json history automation && git commit -m "<summary.commitMessage>"`
   (skip if nothing changed) and `git push origin HEAD:main`. If the push is rejected because
   main moved, `git pull --rebase origin main` and push again once.

8. **E-mails – evening run only.** For each `automation/out/email_ROLE.json`, Gmail
   `send_message` with exactly its `to`, `cc`, `subject`, `htmlBody`, `body`. Never add or change
   recipients. Officers who share one address get one e-mail per role, as the files say.

9. **Report** in Telugu, 3–6 short lines: the cause list added (date, our cases, new cases) or why
   not, Excel used (or "no new Excel"), changes applied per officer, cases added by ALO-1, hearings
   tomorrow and in the next 7 days, sheet rows, e-mails sent (with the time), and any problem. If the
   newest Excel in the inbox is more than a day old, remind the owner to upload today's.
