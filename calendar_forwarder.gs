// ============================================================
// Google Calendar — Event Forwarder
// Emails you instantly when a new calendar event is added
// Includes a .ics attachment so you can add it to any calendar
//
// Setup:
//   1. Update FORWARD_TO below
//   2. Save (Ctrl+S / Cmd+S)
//   3. Run checkForNewEvents() once to set baseline
//   4. Run createTrigger() once to set the 5-minute timer
//   5. Optionally run backfillExistingEvents() for existing events
//
// Licence: MIT
// ============================================================


// ============================================================
// CONFIGURATION — Edit these
// ============================================================

var FORWARD_TO = "your@email.com";      // ← Your email address here

var EXCLUDED_PREFIXES = ["pay", "heart", "skip"];        // case-insensitive, matches start of title
                                        // add more e.g. ["pay", "private", "hold"]


// ============================================================
// checkForNewEvents()
// Main function — runs every 5 minutes automatically
// Do not rename this function
// ============================================================
function checkForNewEvents() {
  var props = PropertiesService.getScriptProperties();

  // Get last checked time — default to 5 minutes ago on first run
  var lastChecked = props.getProperty("lastChecked");
  var checkFrom   = lastChecked
    ? new Date(lastChecked)
    : new Date(Date.now() - 5 * 60 * 1000);

  var now          = new Date();
  var lookbackStart = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000);  // 7 days back (catches edits to recent events)
  var lookaheadEnd  = new Date(Date.now() + 60 * 24 * 60 * 60 * 1000); // 60 days ahead

  var calendars  = CalendarApp.getAllCalendars();
  var emailsSent = 0;

  // Load the map of {eventId: {updated, title, start, end, calendar}} we've already notified about
  var seenRaw = props.getProperty("seenEvents");
  var seen    = seenRaw ? JSON.parse(seenRaw) : {};

  // Migrate old format (plain ISO string) to new object format
  Object.keys(seen).forEach(function(k) {
    if (typeof seen[k] === "string") {
      delete seen[k]; // can't recover details — drop it so the event is treated as new
    }
  });

  // Track which seen IDs are still present on the calendar
  var stillPresent = {};

  calendars.forEach(function(cal) {
    // Skip hidden calendars (e.g. public holidays)
    if (cal.isHidden()) return;

    cal.getEvents(lookbackStart, lookaheadEnd).forEach(function(event) {
      var id          = event.getId();
      var lastUpdated = event.getLastUpdated();
      var created     = event.getDateCreated();
      var prevSeen    = seen[id];
      var isNew       = !prevSeen && created >= checkFrom;
      var isUpdated   = prevSeen && lastUpdated > new Date(prevSeen.updated);

      stillPresent[id] = true;

      if (!isNew && !isUpdated) return;

      var title      = event.getTitle().trim();
      var titleLower = title.toLowerCase();

      // Check excluded prefixes
      var excluded = EXCLUDED_PREFIXES.some(function(prefix) {
        return titleLower.startsWith(prefix.toLowerCase());
      });
      if (excluded) {
        Logger.log("Skipped (excluded prefix): " + title);
        return;
      }

      // Skip weekends (0 = Sunday, 6 = Saturday)
      var day = event.getStartTime().getDay();
      if (day === 0 || day === 6) {
        Logger.log("Skipped (weekend): " + title);
        return;
      }

      // Skip events starting after 6PM — change 18 to adjust
      var hour = event.getStartTime().getHours();
      if (hour >= 18) {
        Logger.log("Skipped (after 6PM): " + title);
        return;
      }

      sendEventEmail(event, title, cal.getName(), isUpdated);
      seen[id] = {
        updated:  lastUpdated.toISOString(),
        title:    title,
        start:    event.getStartTime().toISOString(),
        end:      event.getEndTime().toISOString(),
        calendar: cal.getName()
      };
      emailsSent++;
    });
  });

  // Detect deleted events — any seen ID not found on any calendar
  Object.keys(seen).forEach(function(id) {
    if (stillPresent[id]) return;

    var info = seen[id];
    // Only send cancellation if the event hasn't already passed
    if (new Date(info.end) > now) {
      sendCancellationEmail(id, info);
      emailsSent++;
      Logger.log("Cancellation sent for deleted event: " + info.title);
    }
    delete seen[id];
  });

  // Prune seen entries for events that have fallen out of the lookahead window
  // (keeps the property from growing forever)
  var cutoff = checkFrom.getTime();
  Object.keys(seen).forEach(function(k) {
    if (new Date(seen[k].updated).getTime() < cutoff - 90 * 24 * 60 * 60 * 1000) {
      delete seen[k];
    }
  });

  props.setProperty("seenEvents", JSON.stringify(seen));
  // Save current time for next run
  props.setProperty("lastChecked", now.toISOString());
  Logger.log("Check complete. Emails sent: " + emailsSent);
}


// ============================================================
// sendEventEmail()
// Builds and sends a plain-text email with .ics attachment
// ============================================================
function sendEventEmail(event, title, calendarName, isUpdate) {
  var start       = event.getStartTime();
  var end         = event.getEndTime();
  var location    = event.getLocation()    || "";
  var description = event.getDescription() || "";

  // Format times for email body
  var dateOptions = {
    weekday:      "long",
    year:         "numeric",
    month:        "long",
    day:          "numeric",
    hour:         "2-digit",
    minute:       "2-digit",
    timeZoneName: "short"
  };

  var startStr = start.toLocaleString("en-US", dateOptions);
  var endStr   = end.toLocaleString("en-US", dateOptions);

  var subject = (isUpdate ? "Updated Event: " : "New Event: ") + title;

  var body =
    (isUpdate
      ? "An event on your Google Calendar was updated.\n\n"
      : "A new event was added to your Google Calendar.\n\n") +
    "====================================\n" +
    "Title:       " + title                   + "\n" +
    "Calendar:    " + calendarName            + "\n" +
    "Starts:      " + startStr                + "\n" +
    "Ends:        " + endStr                  + "\n" +
    "Location:    " + (location    || "None") + "\n" +
    "Description: " + (description || "None") + "\n" +
    "====================================\n\n" +
    "Open the attached .ics file to add this event to your calendar.";

  // Build ICS invite attachment
  function formatICSDate(date) {
    return date.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}/, "");
  }

  var icsContent =
    "BEGIN:VCALENDAR\n" +
    "VERSION:2.0\n" +
    "PRODID:-//Google Apps Script//Calendar Forwarder//EN\n" +
    "METHOD:REQUEST\n" +
    "BEGIN:VEVENT\n" +
    "UID:"         + event.getId()             + "\n" +
    "SEQUENCE:"    + (isUpdate ? 1 : 0)        + "\n" +
    "DTSTAMP:"     + formatICSDate(new Date()) + "\n" +
    "DTSTART:"     + formatICSDate(start)      + "\n" +
    "DTEND:"       + formatICSDate(end)        + "\n" +
    "SUMMARY:"     + title                     + "\n" +
    "LOCATION:"    + location                  + "\n" +
    "DESCRIPTION:" + description.replace(/\n/g, "\\n") + "\n" +
    "END:VEVENT\n" +
    "END:VCALENDAR";

  var icsBlob = Utilities.newBlob(icsContent, "text/calendar", title + ".ics");

  GmailApp.sendEmail(FORWARD_TO, subject, body, {
    attachments: [icsBlob]
  });

  Logger.log("Email + invite sent for: " + title);
}


// ============================================================
// sendCancellationEmail()
// Sends a cancellation email with METHOD:CANCEL .ics attachment
// so the event is removed from the receiving calendar
// ============================================================
function sendCancellationEmail(eventId, info) {
  var subject = "Cancelled Event: " + info.title;

  var dateOptions = {
    weekday:      "long",
    year:         "numeric",
    month:        "long",
    day:          "numeric",
    hour:         "2-digit",
    minute:       "2-digit",
    timeZoneName: "short"
  };

  var startStr = new Date(info.start).toLocaleString("en-US", dateOptions);
  var endStr   = new Date(info.end).toLocaleString("en-US", dateOptions);

  var body =
    "An event on your Google Calendar was cancelled.\n\n" +
    "====================================\n" +
    "Title:       " + info.title    + "\n" +
    "Calendar:    " + info.calendar + "\n" +
    "Was:         " + startStr      + "\n" +
    "To:          " + endStr        + "\n" +
    "====================================\n\n" +
    "Open the attached .ics file to remove this event from your calendar.";

  function formatICSDate(date) {
    return date.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}/, "");
  }

  var icsContent =
    "BEGIN:VCALENDAR\n" +
    "VERSION:2.0\n" +
    "PRODID:-//Google Apps Script//Calendar Forwarder//EN\n" +
    "METHOD:CANCEL\n" +
    "BEGIN:VEVENT\n" +
    "UID:"         + eventId                              + "\n" +
    "SEQUENCE:2\n" +
    "DTSTAMP:"     + formatICSDate(new Date())            + "\n" +
    "DTSTART:"     + formatICSDate(new Date(info.start))  + "\n" +
    "DTEND:"       + formatICSDate(new Date(info.end))    + "\n" +
    "SUMMARY:"     + info.title                           + "\n" +
    "STATUS:CANCELLED\n" +
    "END:VEVENT\n" +
    "END:VCALENDAR";

  var icsBlob = Utilities.newBlob(icsContent, "text/calendar", info.title + ".ics");

  GmailApp.sendEmail(FORWARD_TO, subject, body, {
    attachments: [icsBlob]
  });

  Logger.log("Cancellation email sent for: " + info.title);
}


// ============================================================
// createTrigger()
// Run this ONCE to set the 5-minute timer
// Safe to re-run — removes old trigger first to avoid duplicates
// ============================================================
function createTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    ScriptApp.deleteTrigger(trigger);
  });

  ScriptApp.newTrigger("checkForNewEvents")
    .timeBased()
    .everyMinutes(5)
    .create();

  Logger.log("Trigger created -- checkForNewEvents runs every 5 minutes.");
}


// ============================================================
// backfillExistingEvents()
// Run this ONCE to catch events already on your calendar
// from today onwards
// WARNING: Running more than once will send duplicate emails
// ============================================================
function backfillExistingEvents() {
  var start = new Date();
  start.setHours(0, 0, 0, 0);

  var end = new Date(Date.now() + 60 * 24 * 60 * 60 * 1000); // 60 days ahead

  var calendars  = CalendarApp.getAllCalendars();
  var emailsSent = 0;

  calendars.forEach(function(cal) {
    if (cal.isHidden()) return;

    cal.getEvents(start, end).forEach(function(event) {
      var title      = event.getTitle().trim();
      var titleLower = title.toLowerCase();

      // Check excluded prefixes
      var excluded = EXCLUDED_PREFIXES.some(function(prefix) {
        return titleLower.startsWith(prefix.toLowerCase());
      });
      if (excluded) {
        Logger.log("Skipped (excluded prefix): " + title);
        return;
      }

      // Skip weekends (0 = Sunday, 6 = Saturday)
      var day = event.getStartTime().getDay();
      if (day === 0 || day === 6) {
        Logger.log("Skipped (weekend): " + title);
        return;
      }

      // Skip events starting after 6PM — change 18 to adjust
      var hour = event.getStartTime().getHours();
      if (hour >= 18) {
        Logger.log("Skipped (after 6PM): " + title);
        return;
      }

      sendEventEmail(event, title, cal.getName());
      emailsSent++;

      Utilities.sleep(500); // pause to avoid Gmail rate limits
    });
  });

  Logger.log("Backfill complete. Emails sent: " + emailsSent);
}
