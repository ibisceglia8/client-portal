# Client portal setup

The client portal is its own site at `https://app.izzybisceglia.com/`. Clients sign in with their email
(they get a 6-digit code by email), see their workouts from their Google Sheet with
demo videos, mark each workout done with an optional note for you,
and see how consistent they've been week by week. They don't log sets or weights.

Until step 3 below is done, the page runs in **preview mode** with sample data
(code `123456`), so nothing real is shown.

## How it fits together

- **Program sheets** stay exactly as they are. The portal only reads them.
- **One "Client App" sheet** in your Drive holds the list of clients and the workouts
  they mark done. A small script attached to it (`Code.gs`) is the portal's backend. It
  runs as you, so your program sheets never need to be shared with anyone.
- **Costs:** $0. Google Apps Script and GitHub Pages are free at this size.

## One-time setup (about 10 minutes)

1. **Make the Client App sheet.** In Google Drive, create a new Google Sheet and name it
   `Client App`. Open **Extensions → Apps Script**, delete what is there, paste in all of
   `Code.gs`, and put your mobile number in `IZZY_PHONE` near the top
   (for the "Text Izzy" button), and your own email in `COACH_EMAIL` (for your coach
   view). Click **Save**. Running `setup` (next step) remembers these, so later versions of
   the script can be pasted in without filling them in again.
2. **Create the tabs.** In the Apps Script editor pick `setup` in the function menu and
   click **Run**. Google asks you to approve access to your sheets and to send email
   as you; approve it (choose *Advanced → Go to project* if it warns that the app is
   unverified, because it is your own script). The sheet now has `Clients`, `Logs`, `Swaps`
   and `Reminders` tabs, and the hourly reminder check is on.
3. **Publish the script.** Click **Deploy → New deployment**, type **Web app**,
   *Execute as:* **Me**, *Who has access:* **Anyone**. Click **Deploy** and copy the
   web app URL. Put that URL in `API_URL` near the top of the script in
   `index.html` (or send it to Claude to do it).
4. **Add clients.** In the `Clients` tab, one row per client: name, email, the link to
   their program sheet, and `Y` in Active. Use the menu **Client App → Test a client sheet**
   to check every sheet can be read.

"Anyone" in step 3 means anyone can reach the script's address, not your data: every
request except asking for a code needs a sign-in, and each client only ever gets their
own sheet and their own logs.

## Everyday use

- **New client:** add a row in `Clients`. Send them the link
  `https://app.izzybisceglia.com/`. On iPhone they can tap
  Share → *Add to Home Screen* to use it like an app.
- **Client leaves:** change Active to `N`. They are signed out everywhere.
- **Editing a program:** edit their sheet as usual. Clients see changes the next time
  they open the page.
- **Seeing who trained:** the `Logs` tab gets one row per finished workout, with the
  client's email, the day, and their note.
  Filter by email.
- **Coach view:** sign in at the same link with your `COACH_EMAIL`. Your clients sit in
  tabs along the bottom. Each one opens on their workout notes. Tap *See their screen* to
  use the app exactly as that client sees it, with their own bottom tabs, and *Back to
  coach view* to return. You can fill in their Measurements there too. Only the client
  can mark a workout done.

## Swaps, ratings, replies and reminders

- **Exercise swaps:** in the `Swaps` tab, one row per approved swap: the exercise as written in
  the plan, what to swap it for, and optionally a demo link, a coaching note, and a client email
  (to offer that swap to one client only). An exercise can have several rows. Clients see
  "Swap exercise" when they tap it, and the swap shows in your coach view and in the `Swaps`
  column of `Logs`.
- **Ratings:** clients can rate effort and energy 1 to 5 when they mark a workout done. You see
  them under each note in the coach view, and in the `Effort` and `Energy` columns of `Logs`.
- **Replies:** in the coach view, tap *Reply* under a client's note. They get a short email and
  see your reply in the app. Set `EMAIL_REPLIES = false` at the top of the script to skip the email.
- **Reminders:** clients turn them on from the menu (top right → Workout reminders), picking days
  and a time. Their choices are in the `Reminders` tab. The script checks every hour and sends
  one email per training day, and skips it if they've already trained that day. Menu
  **Client App → Send reminders now (test)** runs the check right away.

Email limits: a free Gmail account can send about 100 emails a day from a script, which covers
sign-in codes, replies and reminders for a few dozen clients.

## Speed

Reading a program sheet takes Google a few seconds, so the script keeps a ready copy of each
client's plan (refreshed whenever the sheet is read, and every hour). Signing in returns the first
screen in the same request, and the app shows the ready copy at once, then reads the sheet again
in the background, so your edits still show up the next time a client opens the app.

## How the portal reads a program sheet

It uses the first tab whose name contains "Workout Tracker" and looks for:

- the header row with `EXERCISE` in column B;
- rows with text only in column A: `WEEK …` starts a week, `DAY …` starts a day;
- exercise rows: block (A, blank means same block as above), exercise (B), sets (C),
  reps (D), time (E), coaching notes (F), and column G shown as a setup note when filled in;
- dates written like `11/30` in week and day headers, to open on today's workout;
- `Warm Up A` / `Warm Up B` in a day header, to show that warm-up on the day;
- links in the exercise or notes cells, shown as "Watch demo".

Every other visible tab gets its own button in the bottom bar, in the same order as the sheet (Warm Ups always first), between Workout and Progress. A Measurements tab (any tab named like "Measurements", "Milestones", "Benchmarks" or "Check-in") becomes a clean, fillable page: overview numbers on top, a Baseline / Week 4 / Week 8… picker for body measurements and wellness, a dropdown per strength benchmark, a personal-record list with an Add button, and your notes at the bottom.

Clients can type into any box on that page and it saves straight into the same cell of their sheet. You can type in the sheet too, and the client sees it next time they open the page. Calculated cells (formulas) are never overwritten, and adding a PR inserts a new row under the PR table's header. If you've already deployed the script, redeploy it (see below) to turn on saving.

## After changing Code.gs

1. Paste the new code over the old and click **Save**.
2. Pick `setup` in the function menu and click **Run** (approve if Google asks).
3. **Deploy → Manage deployments → edit (pencil) → Version: New version → Deploy**.
   The URL stays the same.
