# Sign-in

Staff and visitor sign-in for a reception tablet or PC. Everything is saved to a Google Sheet, so HR can see attendance and punctuality.

It runs as a free **Google Apps Script web app** attached to the sheet. There's no server to host: reception just opens a link.

## What it does

| Feature | Details |
|---|---|
| **Staff sign in / out** | Staff tap their name (or search by name or staff ID) and enter their PIN. The same button signs them in or out. A double tap won't sign them straight back out. |
| **Visitor sign in / out** | A form for name, company, who they're visiting, reason, phone and car registration. Each visitor gets a badge number (V0001, V0002…). To leave, they tap their name. |
| **Punctuality** | Each person has their own shift times and work days (or uses the defaults). Every sign-in is marked **On time**, **Late** (with minutes late), **Returned** (second sign-in that day) or **Unscheduled** (not a work day). Sign-outs record **minutes left early** and **hours worked**. Night shifts are supported. |
| **On site now** | A fire/evacuation list of every staff member and visitor currently signed in, with counts and a Print button. Protected by an admin PIN. |
| **Forgotten sign-outs** | If someone never signs out, the old record is marked *Missed sign-out* and they aren't shown as on site. |
| **Safety** | Wrong PINs lock that person out for 5 minutes after 5 tries. PINs are never sent to the screen. The screen returns home after 45 seconds of inactivity. |

## The Google Sheet

| Tab | Who edits it | What's in it |
|---|---|---|
| **Staff** | HR | Staff ID, Name, Department, PIN, Shift Start, Shift End, Work Days, Active |
| **Staff Log** | The app | Date, name, sign in/out times, shift, Status, Minutes Late, Minutes Left Early, Hours Worked, Notes |
| **Visitor Log** | The app | Date, badge, visitor details, sign in/out times |
| **Settings** | HR / admin | Company name, PIN on/off, grace minutes, default shift and days, admin PIN |

Tips for the **Staff** tab:
- **Shift Start / Shift End**: 24-hour times like `08:30`. Leave blank to use the defaults in Settings.
- **Work Days**: e.g. `Mon-Fri`, `Mon,Wed,Fri`, `Sat-Sun`, `Every day`. Leave blank for the default.
- **Active**: set to `No` when someone leaves. They disappear from the screen, but their history is kept.
- Use filters on the Staff Log (Data → Create a filter) to see, for example, all *Late* rows for one person or month.

## Setup (about 10 minutes)

1. **Create the sheet.** Go to [sheets.new](https://sheets.new) and give it a name, e.g. *Staff Sign-In*.
2. **Add the code.** In the sheet, choose **Extensions → Apps Script**.
   - Replace everything in `Code.gs` with the contents of [`apps-script/Code.gs`](apps-script/Code.gs).
   - Click **+** next to *Files* → **HTML**, name it exactly `Index`, and paste in [`apps-script/Index.html`](apps-script/Index.html).
   - Click **Save**.
3. **Create the tabs.** In the function drop-down at the top choose `setup`, then click **Run**. Google will ask for permission: choose your account → *Advanced* → *Go to (project name)* → *Allow*. This is normal for your own scripts.
4. **Fill in your details.** Back in the sheet:
   - In **Settings**, set your **Company Name** and **change the Admin PIN** (it starts as `0000`).
   - In **Staff**, replace the sample row with your staff (up to a few hundred is fine). Give each person a PIN.
   - Check the sheet's time zone under **File → Settings**. All times use it.
5. **Publish the screen.** In Apps Script click **Deploy → New deployment** → gear icon → **Web app**:
   - *Execute as*: **Me**
   - *Who has access*: **Anyone**. If your company uses Google Workspace and the tablet is signed in to a work account, choose **Anyone within (your company)** instead, which is more private.
   - Click **Deploy** and copy the **Web app URL**.
6. **Set up the tablet / PC.** Open the URL in Chrome or Safari and add it to the home screen, or use full-screen / kiosk mode. On iPad, *Settings → Accessibility → Guided Access* keeps it locked to this one app.

### Updating the code later
After pasting new code, choose **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy**. The URL stays the same.

## Good to know
- **Who can see what:** the screen shows staff names and departments (to tap), plus names of visitors currently signed in (to sign out). PINs, shift times and the logs never leave the sheet. The *On site now* list needs the admin PIN.
- On free @gmail.com accounts, Google shows a small "created by a Google Apps Script user" banner on the page. Workspace accounts don't show it.
- Visitor details are personal data. Decide how long to keep them (e.g. delete Visitor Log rows older than 12 months) and tell visitors in your privacy notice.

## Development
The backend is tested in Node against a fake spreadsheet and clock:

```
node test/run.js
```
