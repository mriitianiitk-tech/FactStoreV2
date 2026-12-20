# Fact Store v2 — Netlify HTML PWA + Google Apps Script

## 1. Deploy Google Apps Script (`code.js`)
1. Open [script.google.com](https://script.google.com) -> **New project**.
2. Paste the contents of `code.js` into `Code.gs`.
3. Change `SECRET_PIN` from `"CHANGE_ME_1234"` to your personal PIN.
   - `MASTER_SHEET_ID` (`Fact Store Master`) and `NOTES_FOLDER_ID` (`My Projects/facts-store/notes`) are already pre-filled.
4. Click **Deploy -> New deployment -> Web app**:
   - **Execute as:** Me
   - **Who has access:** Anyone
5. Authorize Drive & Sheets permissions when prompted, and copy the **Web App URL** (ends with `/exec`).

## 2. Hardcode URL (Optional) & Deploy to Netlify
1. Open `index.html` and paste your Web App URL into `DEFAULT_API_URL` near the top of `<script>`.
   - You can also leave it blank and enter/change it anytime inside the app's **Settings** modal.
2. Drag and drop this folder (or the ZIP) onto [app.netlify.com/drop](https://app.netlify.com/drop).
3. Open your Netlify URL on phone or desktop, enter your PIN once, and tap **Sync**.
4. Install to Home Screen as a PWA for instant offline 0 ms Spotlight search.
