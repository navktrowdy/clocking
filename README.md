# MaaMadurai Clocking

Clock in / clock out app for MaaMadurai staff.

- **App:** https://navktrowdy.github.io/clocking/ (GitHub Pages, from [`docs/index.html`](docs/index.html))
- **Backend:** Google Apps Script ([`Code.gs`](Code.gs)) bound to a Google Sheet. It stores the data, sends the emails and runs the weekly jobs. Free.

## What it does

**Staff (on their phone)**
- **Clock in**, **Start break** (pick 15/30/45/60 min, with a countdown and alarm), **End break**, **Clock out**, with an optional note.
- Every break's out and back times are recorded, and location is checked at all four taps. A break started or ended away from the restaurant sends the shift to the manager for approval, with the distance shown. Going over the chosen break length is flagged **Long break +N min**.
- GPS is checked at clock in and clock out. Within 150 m of the restaurant the shift is auto-approved. Further away, or with location off, the shift is still saved but goes to the manager to approve.
- Staff can see this week's shifts and hours. **Pay amounts and hourly rates are never shown to staff**: only managers see them, in the app and in emails.

**Manager**
- **Timesheet** tab: opens on the current week, with a view per staff member that includes each break's times. Flagged shifts are highlighted. Tap a shift to fix times, approve or reject it, or add a forgotten shift. Overnight shifts work: if clock-out is earlier than clock-in, it counts as the next day.
- **Approve week**: saves totals to the *Timesheets* tab and emails each staff member their hours (no pay amounts). The manager gets a summary of hours and pay for all staff. In the 2nd week of a pay fortnight, the emails also show fortnight totals for payroll.
- **Staff** tab: add staff with name, email and hourly rate. Their sign-in link is emailed automatically. You can resend or reset links and mark people inactive.
- **Settings** tab: set the restaurant location (stand inside and tap *Use my current location*), the radius, and the pay fortnight start.

**Roster** (manager tab)
- Plan each person's shifts per day for the week (start, finish, optional note). Overnight shifts are supported.
- **Copy previous week** fills the week from last week's roster. **✉️ Email to staff** sends everyone their shifts.
- Shows rostered hours and estimated wages per person.
- Staff see **My roster** (today and the next 2 weeks) on their clock screen.
- The Timesheet compares worked shifts with the roster: **Late**, **Left early**, **Not rostered**, and **No-show** for rostered shifts nobody worked. The grace period is in Settings (default 5 min). Pay is still based on actual clock times.

**Automatic**
- Every day at about 4am, shifts nobody clocked out of are flagged **Missing clock-out** for the manager to fix.
- Every 30 minutes: anyone still clocked in 60 minutes after their rostered finish gets an email with a **Clock out now** link. If you set a *Closing time* in Settings, it is used for staff with no roster entry. Each shift gets at most one reminder every 6 hours, and reminders are logged in the *Events* tab. You can change or turn this off in Settings.
- Every Monday at about 7am, the manager is emailed last week's timesheet with a **Review & approve** button.

**Sign-in**: each person gets a personal link by email. They open it once and add it to their home screen. If they lose it, they enter their email on the app page and a new link is sent, but only to an email the manager registered. The manager can reset a link at any time, and the old one stops working.

## Google Sheet tabs (created automatically)

| Tab | Contents |
|---|---|
| Settings | Restaurant address and GPS, radius, currency, pay fortnight start |
| Staff | Name, email, **hourly rate**, role (Staff/Manager), active |
| Shifts | One row per shift: times, break minutes, hours, pay, GPS result, approval |
| Events | Every button press with raw GPS coordinates |
| Timesheets | Approved weekly totals per staff member |
| Audit log | Every manager change (old value → new value) |
| Roster | Planned shifts: date, staff, start, finish, note |

---

## Setup (about 10 minutes, can be done on a phone)

> **On a phone:** open these pages in Chrome or Safari and switch to **desktop site**. Safari: **aA → Request Desktop Website**. Chrome: **⋮ → Desktop site**. The Apps Script editor doesn't work in phone view.

### 1. Create the Google Sheet
1. Go to **sheets.new** while signed in as **naveentamil@gmail.com**.
2. Name it **MaaMadurai Clocking**.

### 2. Add the code
1. In the sheet: **Extensions → Apps Script**.
2. Rename the project (top left) to **MaaMadurai Clocking**.
3. **Code.gs**: delete everything in it, then paste in all of [`Code.gs`](Code.gs). On GitHub, tap the file, then **Raw**, select all, and copy.
4. Only `Code.gs` is needed in Apps Script. If you added an `Index.html` file earlier, you can delete it.
5. **⚙ Project Settings → Time zone → (GMT+10:00) Sydney**.
6. Click **💾 Save**.

### 3. Deploy as a web app
1. **Deploy → New deployment → ⚙ Select type → Web app**.
2. Set **Execute as: Me (naveentamil@gmail.com)** and **Who has access: Anyone**.
3. Click **Deploy**, then **Authorize access** and choose your Google account.
   - If you see *"Google hasn't verified this app"*: tap **Advanced → Go to MaaMadurai Clocking (unsafe) → Allow**. This is normal for your own script.
4. Copy the **Web app URL** (ends in `/exec`).

### 3b. Publish the app on GitHub Pages
1. If the Web app URL from step 3 is different from the `API_URL` near the top of the script in [`docs/index.html`](docs/index.html), update `API_URL` to match.
2. On GitHub: **Settings → Pages → Build and deployment → Source: Deploy from a branch → Branch: `main` / folder `/docs` → Save**. Free accounts need the repo to be **public**. No passwords or staff data are in the code: everything private stays in your Google Sheet.
3. After a minute, https://navktrowdy.github.io/clocking/ shows the sign-in page.

### 4. First run
1. Open the Web app URL. It sets up all the tabs and shows **Setup complete**.
2. Check **naveentamil@gmail.com** for the email *"your clock in / clock out link"* and open it. This is your manager link, so don't share it.
3. Add it to your home screen.

### 5. Check the restaurant location
The first run finds **19 Aurelia St, Toongabbie NSW 2146 (Portico Plaza)** on Google Maps automatically. To check it, go to **Settings** and tap **view on map**.
1. For the best accuracy, **stand inside the restaurant**, open your manager link, then go to **Settings → 📍 Use my current location** and allow location. GPS indoors in a shopping plaza can be off by 20–50 m. The 150 m radius allows for that.
2. Leave the radius at 150 m, or change it.
3. Set **Pay fortnight starts** to the Monday your current pay fortnight began, then **Save settings**.

### 6. Add your 5 staff
**Staff → + Add staff member**: name, email and hourly rate (AUD). Each person gets an email with their link. Ask them to open it on their phone, tap **Clock in** once to test, allow location, and add it to their home screen.

---

## Updating the code later
- **Code.gs:** after pasting new code, go to **Deploy → Manage deployments → ✏ Edit → Version: New version → Deploy**. The URL stays the same.
- **docs/index.html:** changes go live on GitHub Pages about a minute after they are merged into `main`.
- Everyone's sign-in links keep working through both kinds of update.

## Troubleshooting
- **"Location: No location" every time**: the phone blocked location. iPhone: **Settings → Privacy → Location Services → Safari Websites → While Using**. Android: tap the lock icon in Chrome → **Permissions → Location → Allow**. The shift is still saved, but it goes to the manager to approve.
- **Lost manager link**: open the web app URL, enter your email and tap **Email me my link**. Or in Apps Script, select `resendMyManagerLink` and press **Run**.
- **Staff member left**: Staff → tap them → **Active: No**. Their link stops working.
- **Change someone's hourly rate**: Staff → tap them → edit the rate. It applies to new shifts. Past shifts keep the rate they were worked at.
- **Email limits**: free Gmail accounts can send about 100 emails a day, which is plenty for 5 staff.

## Notes
- Pay is **gross** (hours × hourly rate). It doesn't include tax, super, penalty or overtime rates.
- Break time between *Start break* and *End break* is unpaid.

## Automatic backend deploys (one-time setup)

After this setup, every change to `Code.gs` on `main` is deployed to Apps Script by GitHub Actions ([workflow](.github/workflows/deploy-apps-script.yml)), with the same web app URL. You don't need to paste code again.

**On a computer (once):**
1. Install Node.js (LTS) from https://nodejs.org.
2. Turn on the Apps Script API at https://script.google.com/home/usersettings (signed in as the Sheet owner).
3. Open Terminal (Mac) or Command Prompt (Windows) and run:
   ```
   npx @google/clasp@2.4.2 login
   ```
   A browser opens. Sign in as the Sheet owner and click **Allow**. The terminal says *Authorization successful*.
4. Open the credentials file it created and copy **all** of its text:
   - Mac: in Terminal, run `cat ~/.clasprc.json`
   - Windows: in Command Prompt, run `type %USERPROFILE%\.clasprc.json`

**On GitHub (phone is fine):**
5. Go to **Settings → Secrets and variables → Actions → New repository secret**:
   - Name `CLASPRC_JSON`, value: the text from step 4.
   - Name `SCRIPT_ID`, value: Apps Script editor → **⚙ Project Settings → IDs → Script ID**.
6. Test it: go to **Actions → Deploy Apps Script backend → Run workflow**. A green tick means it's deployed.

Treat `CLASPRC_JSON` like a password: it can change your Apps Script projects. To revoke it, remove "clasp" at https://myaccount.google.com/permissions.
