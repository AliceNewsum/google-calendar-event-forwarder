# Google Calendar — Event Forwarder

Automatically emails you the moment a new event is added to your Google Calendar.
Each email includes a **.ics attachment** so you can click to add it straight to any calendar app (Google, Apple, Outlook).

No servers. No AWS. No costs. Runs entirely inside your free Google account.

---

## Features

- Instant email notification when a new calendar event is added
- Attaches a .ics file so you can add it to any calendar with one click
- Filters out events by prefix (e.g. skip anything starting with "Pay")
- Skips weekend events automatically
- Skips events starting after 6PM automatically
- Checks every 5 minutes via a built-in Google timer
- Backfill function to catch events already on your calendar
- Runs forever in the background — even when your computer is off
- Completely free — uses Google Apps Script

---

## Prerequisites

- A Google account
- A Google Calendar with events
- That's it

---

## Setup Guide

### Step 1 — Open Google Apps Script

1. Go to [script.google.com](https://script.google.com)
2. Click **New project** (top left)
3. Delete all the placeholder code in the editor

---

### Step 2 — Paste the script

1. Open [calendar_forwarder.gs](./calendar_forwarder.gs) from this repo
2. Copy the entire contents
3. Paste into the Apps Script editor

---

### Step 3 — Set your email address

Near the top of the script find this line:

```javascript
var FORWARD_TO = "your@email.com";
```

Replace `your@email.com` with where you want notifications sent.

---

### Step 4 — Save the project

1. Press **Ctrl+S** / **Cmd+S**
2. Name it something like `Calendar Event Forwarder`

---

### Step 5 — Authorise permissions

1. In the dropdown at the top select **`checkForNewEvents`**
2. Click **▶ Run**
3. A popup will ask you to grant permissions — click through and allow it
   - It needs **Google Calendar** access to read events
   - It needs **Gmail** access to send emails
4. This first run sets your baseline — it won't send any emails yet

> You may see a warning saying "Google hasn't verified this app." This is normal for personal scripts.
> Click **Advanced** then **Go to Calendar Event Forwarder (unsafe)** to proceed.
> The script only ever accesses your own account.

---

### Step 6 — Set the 5-minute timer

1. Switch the dropdown to **`createTrigger`**
2. Click **▶ Run**
3. Done — the script now checks for new events every 5 minutes automatically

**To verify the trigger was created:**
- Click the **clock icon** in the left sidebar (Triggers)
- You should see: `checkForNewEvents` | `Time-driven` | `Every 5 minutes`

---

### Step 7 — Test it

Add a new event to your Google Calendar (not starting with "Pay", not on a weekend, not after 6PM).
Within 5 minutes you'll receive an email like this:

```
Subject: New Event: Team Standup

A new event was added to your Google Calendar.

====================================
Title:       Team Standup
Calendar:    My Calendar
Starts:      Monday, April 7, 2026, 09:00 AM EDT
Ends:        Monday, April 7, 2026, 09:30 AM EDT
Location:    Google Meet
Description: Daily sync
====================================

Open the attached .ics file to add this event to your calendar.
```

The email will have a `.ics` file attached — click it to add the event to any calendar app.

---

## Backfilling Existing Events

To receive emails for events **already on your calendar** from today onwards:

1. Switch the dropdown to **`backfillExistingEvents`**
2. Click **▶ Run**
3. You'll receive one email per existing upcoming event (filtered ones are skipped)

> Only run this once — running it multiple times will send duplicate emails.

---

## How to Add More Exclusions

Find this line near the top of the script:

```javascript
var EXCLUDED_PREFIXES = ["pay"];
```

Add more words inside the brackets, each in quotes, separated by commas:

```javascript
var EXCLUDED_PREFIXES = ["pay", "private", "hold", "cancel"];
```

**Rules:**
- All lowercase — the script handles capitals automatically
- Matches the **start** of the event title only
- `"pay"` will catch "Pay", "PAY", "Payment due" — but NOT "Salary Pay"
- Save with **Ctrl+S** after editing — takes effect on the next 5-minute check, no need to re-run anything

---

## How to Change the After-Hours Cutoff

Find this line in both `checkForNewEvents()` and `backfillExistingEvents()`:

```javascript
if (hour >= 18) {
```

Change `18` to any hour you want using 24-hour format:

| Value | Meaning |
|---|---|
| `17` | After 5PM |
| `18` | After 6PM (default) |
| `19` | After 7PM |
| `20` | After 8PM |

Save with **Ctrl+S** — takes effect immediately.

---

## How to Add More Email Recipients

The forwarder sends to a single address by default. To send to multiple addresses, find this line:

```javascript
var FORWARD_TO = "your@email.com";
```

Replace it with:

```javascript
var RECIPIENTS = ["first@email.com", "second@email.com"];
```

Then find this line in `sendEventEmail()`:

```javascript
GmailApp.sendEmail(FORWARD_TO, subject, body, {
```

Replace it with:

```javascript
RECIPIENTS.forEach(function(recipient) {
  GmailApp.sendEmail(recipient, subject, body, {
    attachments: [icsBlob]
  });
});
```

And remove the closing `});` that was part of the original single send.

---

## How to Change the Check Interval

Find this line in `createTrigger()`:

```javascript
.everyMinutes(5)
```

Change `5` to any interval you want. Valid values are `1`, `5`, `10`, `15`, `30`.
After changing, save and re-run `createTrigger()` to apply.

---

## Troubleshooting

**Not receiving any emails**
- Click the **lines icon** (Executions) in the left sidebar
- Check the last few runs for errors in red
- Make sure `createTrigger` was run and the trigger appears under the clock icon
- Check your spam folder
- Make sure your `FORWARD_TO` address is correct

**Emails sent: 0 on every run but no errors**
- Your calendar may be owned by a Google Workspace account
- Find this line in both functions: `if (cal.isHidden()) return;`
- Make sure it does NOT say `|| !cal.isOwnedByMe()` — remove that part if it does

**Getting emails for old events after a re-paste**
- The `lastChecked` timestamp may have been reset
- Go to **Project Settings** (cog icon) → **Script Properties**
- Delete the `lastChecked` entry and re-run `checkForNewEvents()` once

**Duplicate emails**
- You may have run `backfillExistingEvents()` more than once, or run `createTrigger()` multiple times
- Go to the **Triggers** tab (clock icon), delete all triggers, and re-run `createTrigger()` once

**The "Google hasn't verified this app" warning**
- This is expected for personal scripts — see Step 5 above

---

## Privacy and Security

- This script runs entirely within your own Google account
- No data is sent to any third-party servers
- No API keys or external services required
- Code is only visible to you unless you explicitly share the project

---

## Configuration Reference

| Variable | Default | Description |
|---|---|---|
| `FORWARD_TO` | `"your@email.com"` | Email address to send notifications to |
| `EXCLUDED_PREFIXES` | `["pay"]` | Event title prefixes to skip (case-insensitive) |
| Weekend filter | Saturday + Sunday | Hardcoded — edit `day === 0 \|\| day === 6` to change |
| After-hours filter | After 6PM | Change `18` in `if (hour >= 18)` |
| Timer interval | Every 5 minutes | Change in `createTrigger()` |
| Lookahead window | 60 days | Change `60` in the lookahead date calculation |

---

## Repository Structure

```
calendar-event-forwarder/
├── README.md                ← You are here
└── calendar_forwarder.gs    ← The Apps Script code
```

---

## Licence

MIT — free to use, modify, and share.

---

*Built with Google Apps Script. No servers required.*
