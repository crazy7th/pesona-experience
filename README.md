# RFID Player Assignment — Static Frontend + Apps Script API

## Architecture
- `index.html`: static frontend (GitHub Pages or Netlify).
- `netlify/functions/api.mjs`: server-side proxy to Apps Script.
- `apps-script/*.gs`: backend API and Google Sheets logic.

> GitHub Pages cannot execute Netlify Functions. You can host the page on GitHub Pages and the function on Netlify, but set `API_URL` in `index.html` to the full Netlify Function URL. Netlify Function responds with permissive CORS. Or deploy the entire repository to Netlify and keep the default relative API URL.

## 1. Google Sheets
Create/convert a Google spreadsheet with tabs and exact headers:
- `Players`: `player_id`, `player_name`
- `RFID`: `rfid_id`, `team`
- `Assignments`: `timestamp`, `player_id`, `player_name`, `rfid_id`, `team`

Store RFID IDs as Plain text if leading zeroes matter. Check team names: MERAH, BIRU, KUNING, HIJAU.

## 2. Apps Script
1. Open the spreadsheet > Extensions > Apps Script.
2. Copy all `.gs` files from `apps-script/` into the Apps Script project (file names can match).
3. If the Apps Script project is standalone, set `SPREADSHEET_ID` in `Config.gs`; if bound to the spreadsheet, leave it blank.
4. Run `setupSheets()` once and authorize. It only seeds demo data into completely empty tabs.
5. Deploy > New deployment > Web app; Execute as **Me**. Set access according to your operator access needs (for a public static frontend, typically Anyone, with the security implications understood).
6. Copy the deployed `/exec` URL.

## 3. Netlify Function
1. Import this repository into Netlify, or deploy the folder.
2. In Site configuration > Environment variables, add `APPS_SCRIPT_URL` = deployed Apps Script `/exec` URL.
3. Redeploy. Test `https://YOUR-SITE.netlify.app/.netlify/functions/api` using POST; GET returns 405 by design.

## 4. Host frontend on GitHub Pages (optional)
1. Publish repository with `index.html` at the published root.
2. In `index.html`, change `API_URL` to `https://YOUR-SITE.netlify.app/.netlify/functions/api`.
3. The Netlify function allows cross-origin requests from the static GitHub Pages site. For production, replace `*` in CORS with your GitHub Pages/custom domain.

## 5. RFID data repair
You confirmed RFID `12739806` belongs to neither of the two previously listed players. In Apps Script editor, run `repairInvalidRfid12739806()` **once**. It removes every row with that RFID from `Assignments`, leaving the wristband available for reassignment. Verify the execution log and sheet afterward.

## Safeguards
- Assignment writes use `LockService`.
- Backend checks both player and RFID immediately before append.
- A used RFID is rejected during scan and again during assignment.
- The frontend is a 3-step wizard: scan > select player > confirm/save.
- RFID reader accepts Enter suffix or 520 ms idle fallback; raw input is cleared immediately.

## Important security note
The Apps Script Web App endpoint is accessible according to its deployment access setting. Do not put secrets in `index.html`. Netlify environment variable stores the endpoint, but if the web app is public, the API itself is still callable by anyone who can reach it. For a real event, restrict access where practical and consider adding server-side request authentication/rate limiting.


## 6. Participant experience
- Open `participant.html` on the same Netlify site (for example `/participant.html`).
- The participant flow is welcome hand activation → biometric-style intro → RFID portal → player card → automatic return to portal.
- Add `ParticipantService.gs` to the Apps Script project and deploy a **new version**.
- The page calls the `lookupParticipant` API action. It returns only `playerName`, `team`, and `zone`; the RFID ID is never rendered in the participant UI.
- RFID IDs are normalized to a 10-digit string on the backend, so legacy assignment values missing leading zeroes match the 10-digit master RFID.
- A wristband with no assignment or multiple assignment records is rejected with an operator-facing message rather than displaying an ambiguous player.


## Participant experience (separated pages)
- `welcome.html`: minimal editorial welcome screen inspired by the supplied Spirit of the Warrior reference. A large hand silhouette triggers a visible biometric-style scan animation, then reveals "WELCOME TO TEAM WORK PROGRAM" and "Spirit of the Warrior".
- `portal.html`: separate RFID portal page. The reader is handled in the background; RFID is never shown to participants. Successful scans reveal the assigned player's faction card and zone.
- `participant.html` redirects to `welcome.html` for backward compatibility.
- The welcome page transitions automatically to `portal.html` after the title reveal.
