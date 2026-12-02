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

4. **Read the officers' Google Form responses** (after step 3, so the latest submissions are
   included). The response sheet is `config.form_responses`. For each ROLE and tab:
   `ALO1` = `ALO-1 responses`, `ALO2` = `ALO-2 responses`, `DEO` = `DEO responses`:
   Google Sheets `get_values` with range `'<tab>'!A:E`. Save the exact JSON result to
   `automation/in/forms_ROLE.json` (write it with a script or the Write tool; never retype it; if the
   result is too large for the tool output, export the spreadsheet with Drive `download_file_content`
   as xlsx and convert that tab with the xlsx package), then run
   `node automation/sync.js forms ROLE automation/in/forms_ROLE.json`.
   If a read or this command fails, STOP: do not build or push. Only rows added since the last run are
   applied (the count is kept in `automation/state/forms.json`). The officers' old Google Sheets are no
   longer read or written.

5. **Build.** `CC_EMAILS='<json>' node automation/sync.js build [--excel <EXCEL>]`; pass `--excel`
   when step 2 downloaded a file. Then read `automation/out/summary.json`. If build fails (for
   example "codes were cleared in the sheet at once"), STOP and report the message. After a
   successful build with a NEW Excel, run `node automation/sync.js excel-seen <id> <modifiedTime>`.

6. **Sheets.** Skip: the officer sheets are no longer updated (officers use the Google Forms; the
   forms' case lists are refreshed by the owner's Apps Script every day at 7 PM).

7. **Publish.** `git add -A data.json cases-info.json history automation && git commit -m "<summary.commitMessage>"`
   (skip if nothing changed) and `git push origin HEAD:main`. If the push is rejected because
   main moved, `git pull --rebase origin main` and push again once.

8. **E-mails – evening run only.** First run `node automation/sync.js attach-ready` (it adds the
   cause-list Word file (.docx) to the ALO-1 and ALO-2 e-mails as a Gmail file reference). Then for each
   `automation/out/email_ROLE.json`, Gmail `send_message` with exactly its `to`, `cc`, `subject`,
   `htmlBody`, `body` and, when present, `attachments` (pass the attachment exactly as written: content
   `sha256:<hex>:<path>`, filename, mimeType). If Gmail refuses that file reference, send the attachment
   with content = the output of `base64 -w0 <attachmentBase64File>` instead; never drop the attachment
   silently (if it cannot be attached at all, send the e-mail and say so in the report). Never add or
   change recipients. Officers who share one address get one e-mail per role, as the files say.

9. **Report** in Telugu, 3–6 short lines: the cause list added (date, our cases, new cases) or why
   not, Excel used (or "no new Excel"), form responses applied per officer (summary.forms), unknown case numbers (summary.unknown), cases added by ALO-1, hearings
   tomorrow and in the next 7 days, sheet rows, e-mails sent (with the time) and whether the cause-list Word file was attached, and any problem. If the
   newest Excel in the inbox is more than a day old, remind the owner to upload today's.
