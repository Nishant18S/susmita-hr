# HR Resume Platform

HR uploads a resume -> Python extracts Name / Contact / Apply For / Experience /
Current CTC / Expected CTC / Location -> HR verifies -> resume goes to Google Drive,
row goes to Google Sheet. Interview rounds, remarks, joining date etc. are filled in the
"Candidates" tab and sync to the sheet automatically (and vice-versa).

Files
- app.py            -> whole platform (Flask + HTML + CSS + JS in ONE file)
- Code.gs           -> Google Apps Script (Sheet + Drive backend)
- config.json       -> settings (URL, secret token, optional HR login)
- requirements.txt

## 1. Quick test (no Google needed)
    pip install -r requirements.txt
    python app.py            ->  http://localhost:5000
Runs in LOCAL mode: saves candidates.xlsx + resumes/ folder next to app.py.

## 2. Connect Google Sheet + Drive
1. Create a new Google Sheet.  Extensions > Apps Script.
2. Delete the default code, paste everything from Code.gs.
3. Change CONFIG.TOKEN to your own secret word (same value as apps_script_token in config.json).
4. Select function `setup` > Run. Allow the permissions (Sheet + Drive).
   This writes headers, dropdowns, formats, and creates the Drive folder "HR Resumes".
5. Deploy > New deployment > type: Web app
      Execute as: Me      Who has access: Anyone
   Copy the Web app URL (ends with /exec).
6. Put into config.json:
      "apps_script_url":   "<web app URL>",
      "apps_script_token": "<same secret as in Code.gs>",
      "sheet_url":         "<your sheet link>"   (optional, shows an Open Sheet button)
7. python app.py  -> header badge shows "Connected: Google Sheet + Drive".

If you edit Code.gs later: Deploy > Manage deployments > Edit > New version > Deploy.

## Notes
- Supported for auto-reading: PDF (text based), DOCX, TXT. Scanned image PDFs -> fill manually.
- Auto-detection is rule based; HR always gets to check/edit before saving.
- Set "hr_user"/"hr_pass" in config.json to protect the page with a login.
- Resume links are "anyone with the link can view" (needed so HR can open them);
  change the sharing line in Code.gs if you want stricter privacy.
- To run for a team on a server: python app.py on a PC/VPS, or `pip install waitress`
  and `waitress-serve --port=5000 app:app`.

## Spreadsheet template
HR_Candidates_Template.xlsx -> upload to Google Drive -> Open with Google Sheets, then
Extensions > Apps Script, paste Code.gs and follow the steps above. Keep the tab named "Candidates".
New candidates fill the first empty row; SL NO is automatic.

## Settings via .env
Edit `.env` (same folder as app.py): APPS_SCRIPT_URL, APPS_SCRIPT_TOKEN, SHEET_URL, HR_USER, HR_PASS, PORT.
Priority: real environment variables (e.g. Vercel) > .env > config.json.
On Vercel add the same names under Project > Settings > Environment Variables (do not upload .env).

## Login page
Set HR_USER and HR_PASS in .env to enable the sign-in page (session lasts 12 hours, /logout signs out).
Leave them empty to run without a login (only for your own PC, never on a public URL).
MAX_FILE_MB in .env controls the upload limit shown in the UI and enforced by the server.

## Editing the design
The pages are plain HTML files: templates/index.html (dashboard) and templates/login.html (sign-in).
Edit them directly; refresh the browser to see changes (no restart). If the files are missing,
the copy embedded inside app.py is used.
