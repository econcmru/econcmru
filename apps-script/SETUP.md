# edoc backend (reconstructed) — setup

This is **not the original Communication Arts backend**. Only the static
frontend (`index.html`, `app.html`, `config.js`) ever lived in the GitHub
repo — the Apps Script + Google Sheet that actually handles logins,
document numbering and file storage was a separate Google project that was
never published here. `Code.gs` in this folder is a from-scratch
reconstruction, built by reading every network call the frontend makes
(`index.html`'s `lineEnter`/`lineRegister`, `app.html`'s `api_*` calls) and
inferring the server behaviour those calls require.

**Read "Assumptions and gaps" below before relying on this for real
department records.** It has not been tested against the real system and
was never deployed — review it, or have it reviewed, before go-live.

## 1. Create the Google Sheet + Apps Script project

This script needs a Google Sheet as its database. Pick ONE of these two ways:

**A — bound script (simplest, recommended):**
1. Create a new Google Sheet (any name, e.g. "edoc-econ-data").
2. In the Sheet: **Extensions → Apps Script**. This opens a script already tied to that Sheet.
3. Delete the default content and paste in this folder's `Code.gs` as-is — leave `SHEET_ID` blank.

**B — standalone script** (if you created the project at script.google.com / script.new instead):
1. Create a Google Sheet separately and copy its ID from the URL:
   `https://docs.google.com/spreadsheets/d/THIS_PART_HERE/edit`
2. Paste `Code.gs` into your standalone project, then edit the `SHEET_ID` constant
   near the top of the file to that ID.

Either way, the file already has your `LINE_LOGIN_CHANNEL_ID` (`2013226435`) and
`FILES_FOLDER_ID` (`1_4ZrIeiRtwAHeNseimPbH7-MJEENzsa9`) filled in — nothing else
to edit. Save the project (give it a name, e.g. "edoc-econ-backend").

## 2. Run the one-time setup function

In the Apps Script editor, select the `setupSheetsAndConfig` function from
the function dropdown and click **Run**. The first run will ask you to
authorize the script (Sheets, Drive, Gmail scopes) — approve it.

This creates all the sheets (`Config`, `Users`, `Emails`, `LineLinks`,
`Sessions`, `Otp`, `Tickets`, `Docs`, `Enclosures`, `Files`) with headers,
writes `LINE_LOGIN_CHANNEL_ID` and `FILES_FOLDER_ID` into Script
Properties for you (no manual "Add script property" step needed), seeds
default `Config` values, and — if the `Users` sheet is empty — seeds one
placeholder admin user.

**Immediately after running it**, open the Sheet, go to the `Emails` tab,
and replace `CHANGE-ME@g.cmru.ac.th` with a real email address you control
(this is how you first log in — via "เข้าด้วยอีเมล + OTP" on `app.html`, not
LINE, since LINE isn't linked yet).

Check `Config` and adjust if needed: `year_be` (current Buddhist year),
`max_mb`, `max_encl`, `email_domain` (used to validate the
self-registration email in `index.html`, and stripped from login emails
when showing who saved a document).

**Formal name.** Each user sets the name shown as ผู้บันทึก in **บัญชีของฉัน** (it is asked
once after first login). It is stored in the `display_name` column of `Users` (added
automatically) and also appears on that user's older documents. Until a user sets one, the
university email without its domain, then the LINE name, is shown.

**Document numbers** are `อว 0612.05.07/` + a running number
(`อว 0612.05.07/1`, `/2`, …), set by `DOC_NO_PREFIX` near the top of
`Code.gs`. The running number restarts at 1 for each Buddhist year. A new
document takes the lowest number that no active document holds, so a number
freed by deleting a row, or by cancelling (void) a document, is reused. A
cancelled document stays in the list for the record, relabelled
`<number> (ยกเลิก)`, once its number has been taken by a new document.

## 3. Deploy as a Web App

**Deploy → New deployment → Web app**
- Execute as: **Me**
- Who has access: **Anyone**

Copy the URL ending in `/exec` — that's the `API_URL` for `config.js` in
the main repo. Send it to me (or edit `config.js` yourself) along with the
LIFF ID from the LINE Developers Console, per the main `README.md`'s
install steps.

> If you redeploy later, use **Manage deployments → edit (pencil) → New
> version**, not "New deployment" — that keeps the `/exec` URL unchanged so
> you don't have to update `config.js` again (the main README already says
> this).

## 4. Approving a LINE login

Per the main README: when someone opens the LIFF page and isn't linked
yet, they land on the "register" form, type their university email, and a
row appears in the **`LineLinks`** sheet with `status = pending`. To
approve them, edit that row's `status` cell to `active` by hand — the
backend then matches them to a `Users`/`Emails` row by that email address.
**That `Users` row (with the matching email) must already exist** — add
the person first from the app's "ผู้ใช้" (Users) tab, or directly in the
`Users`/`Emails` sheets, *then* approve the `LineLinks` row.

## Assumptions and gaps (read this)

Because the real backend's source was never available, several behaviours
were inferred from the UI rather than confirmed. Known soft spots:

- **Who can edit a document** — assumed: the document's owner, anyone with
  the `edit_all` permission, `admin`, or `head` role. The real rules might
  be stricter or looser.
- **LINE approval flow** — assumed admin approves by hand-editing the
  `LineLinks` sheet (this matches the original README's own wording), with
  no in-app "approve" button. If the real system had an approval UI, this
  reconstruction doesn't have it.
- **Session lifetime** — set to 180 days flat for both "remember this
  device" and not, since the frontend's localStorage-vs-sessionStorage
  choice is a client-side detail the backend can't see. A tighter policy
  (e.g. short session unless "remember" is ticked) isn't implemented.
- **OTP delivery** — uses `MailApp.sendEmail` from the Apps Script owner's
  Gmail quota (100–1500 emails/day depending on account type). Fine for a
  department's scale; keep an eye on quota if usage grows.
- **File storage** — uploaded files go into one flat Drive folder, named
  by their generated file ID, with old versions kept (marked `removed`,
  not deleted) for the "ประวัติเวอร์ชัน" (version history) view. Access
  control on downloads is "any logged-in user", matching the UI (no
  per-document download restriction was visible in the frontend).
- **Validation** — field length/required checks mirror what `app.html`
  already checks client-side; the server repeats only the checks that
  matter for data integrity, not every UI nicety.
- **No automated tests** — this was written by reading the frontend, not
  by exercising a running system. Test the full flow (OTP login, LINE
  registration + approval, create/edit/void a document, file upload/
  replace/remove, user management, CSV export) in a sandbox Sheet before
  pointing the real `config.js` at it.
