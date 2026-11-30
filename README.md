# Pending Tracker – Natcom

Web app for the Google Sheet "new pending 102026" (goods delivery / pending tracker, 5 departments: ME, Radio, TRAN, INF, NOC).

- `index.html` – the web app (GitHub Pages). Reads/writes the Google Sheet through the Apps Script Web App.
- `apps-script-WebApi.gs` – copy of the Apps Script backend (bound to the sheet). Edit in Apps Script, then Deploy › Manage deployments › New version.

Changes made on the web are written straight into the DEPT sheets; edits made in the sheet show on the web within ~20 seconds.
