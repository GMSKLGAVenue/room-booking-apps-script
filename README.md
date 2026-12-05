# room-booking-apps-script

## 1. Purpose

Google Apps Script code that automates room booking for the venue. It runs inside the Google Sheet that collects the booking form responses: it assigns a room, checks for clashes, creates the calendar event, and sends a daily summary.

## 2. Structure

| File | Usage |
|---|---|
| `Code.gs` | Entry point. Runs on every new form submission, then hands the row to `Conflict.gs`. Also holds the shared settings (`CONFIG`) and helper functions. |
| `Conflict.gs` | Assigns a room (Prayer Room, Green Room, Volunteer Room, Eagle Nest, in that order), checks the calendar for clashes, and creates the event. Clashes are marked `BENTROK`. |
| `Digest.gs` | Runs once a day. Logs today's bookings to the `Log Harian` tab and emails a summary. |

## 3. How to Run it

Open the response Sheet, go to **Extensions > Apps Script**, and paste each file into the project. Save, then run the install functions once (pick the function in the dropdown, click **Run**, and approve the permissions).

1. **`Code.gs`**: run `installTrigger`. It creates the "On form submit" trigger for `notifyNewBooking`. Use `testLastRow` to test without sending a form, and `listTriggers` to see active triggers.
2. **`Conflict.gs`**: run `installPendingTrigger`. It creates a 5-minute trigger for `processPending`, which handles rows where `Assigned Room` was filled in by hand or `Status` was set to `AUTO`. Use `testConflictLastRow` to test on the last row.
3. **`Digest.gs`**: run `installDigestTrigger`. It creates a daily trigger (around 17:30) for `dailyDigest`. Run `dailyDigest` manually to test.

After installing, the Triggers page should list exactly 3 triggers: `notifyNewBooking`, `processPending`, and `dailyDigest`.

Before use, set your own email in `CONFIG.NOTIFY_EMAIL` (`Code.gs`) and your calendar ID in `BK.CALENDAR_ID` (`Conflict.gs`).
