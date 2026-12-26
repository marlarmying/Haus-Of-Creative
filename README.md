# Haus Operations UI (GitHub Pages + Google Sheets)

Haus Of Creatives (Marlarmyaing Group) workflow UI connected to Google Sheets via Google Apps Script Web App.

## Files
- `config.js` — Apps Script `/exec` URL and designer list
- `index.html` — Single-file UI (Dashboard, Entry, Raw View, Settings, My Flow)
- `apps-script/Code.gs` — Google Sheets backend API + 1 Main WIP / 1 Minor WIP scheduler

## Deploy
1. Paste `apps-script/Code.gs` into Google Sheets -> Extensions -> Apps Script.
2. Deploy as Web App (Execute as: Me).
3. Put the `/exec` URL into `config.js`.
4. Push to GitHub and enable GitHub Pages (main / root).
