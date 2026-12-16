# Lymm Gate

Guest list and offline QR check-in for Lymm events.

- `index.html` – gate scanner (works offline, syncs when back online)
- `t.html` – a guest's personal ticket page
- `apps-script/Code.gs` – Google Sheet backend (paste into the sheet's Apps Script)

No guest data is stored in this repository.

## Going live with Lymm's registration sheet

1. Lymm shares their form responses sheet with the gate's Google account (Viewer is enough; Editor lets edits arrive instantly).
2. In the gate sheet's Settings tab: paste the link in "Lymm sheet link", set "Lymm sheet tab", and match the column titles (a Google Form usually calls it "Email Address").
3. To send from Lymm's address (e.g. info@lymm.co): in the gate account's Gmail, Settings > Accounts > Send mail as > Add another address, and verify it with Lymm's SMTP details. Then put it in "Send from address" and "Reply-to address".
4. Set "Send tickets from" (default 1 Jan 2027 10:00, Riyadh time). No guest is emailed before then.
5. Set "Email tickets" to On, then Gate > Turn on automatic updates. At the "Send tickets from" time every paid guest is emailed; anyone marked paid after that gets their ticket within seconds.
6. Check-ins: each scan writes YES in the "Check IN" column of Lymm's sheet (Settings: "Check-in column", "Check-in value"), and an undo clears it.
7. At the door: select a guest's row in Guests and use Gate > Send ticket to selected guest(s) now.
