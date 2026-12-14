# Unit sync – one-time setup (unit manager, from a computer)

1. Create a new Google Sheet, e.g. "ASU OG Logbook – Unit 5".
2. Extensions > Apps Script. Delete what is there and paste all of `Code.gs`.
3. Change `UNIT_CODE` (line 6) to your own secret code, e.g. `Unit5-2026`. Save.
4. Deploy > New deployment > gear icon > **Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Deploy > Authorize access (choose your account > Advanced > Go to project > Allow)
5. Copy the **Web app URL** (ends with `/exec`).

Give each resident: the Web app URL + the unit code. They paste both in the app: Profile > Unit sync > Save.

The sheet fills itself with 4 tabs: Residents (one-line dashboard per resident), Progress, Cases, Attendance.
Patient names are never sent – only file numbers.

If you edit Code.gs later: Deploy > Manage deployments > pencil > Version: New version > Deploy (the URL stays the same).
