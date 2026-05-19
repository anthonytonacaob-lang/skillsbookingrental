# SKILLS Inc. Facility Booking System

A Google Apps Script web application for managing gymnasium facility reservations. Includes a public-facing booking portal and a full-featured admin dashboard.

---

## Features

### Public Portal (`?mode=public`)
- Live court availability grid (color-coded by status)
- Multi-slot booking with sport/package selection
- Smart court filtering based on sport type
- 3-hour advance booking enforcement
- 20-minute reservation countdown after submission
- Estimated cost summary before confirming

### Admin Dashboard (default route)
- **Live Schedule** — real-time court grid with confirmed and pending slots
- **Gate Schedule** — printable security pass with bookable time slots
- **Data Entry** — manual booking form with multi-slot support and billing calculator
- **Pending Approvals** — review, quote, approve, or reject public requests
- **Master Database** — paginated table view of all confirmed bookings
- **Analytics & Reports** — KPI cards + Chart.js charts (peak hours, day-of-week, court utilization, revenue by package)
- Two-copy printable receipt with waiver of liability
- Email confirmation sent automatically on booking confirmation or rejection

---

## Spreadsheet Structure

The script expects an active Google Spreadsheet with two sheets:

### `Master Database`

| Col | Header (Row 1)       | Description                        |
|-----|----------------------|------------------------------------|
| A   | Timestamp            | Date/time the booking was saved    |
| B   | Full Name            |                                    |
| C   | Organization         |                                    |
| D   | Date of Event        | `yyyy-MM-dd`                       |
| E   | Court                | Court 1 / Court 2 / Court 3 / Whole Gym |
| F   | Sport/Package        |                                    |
| G   | Time Started         | `h:mm AM/PM`                       |
| H   | Time Ended           | `h:mm AM/PM`                       |
| I   | Total Hours          |                                    |
| J   | Payment Mode         |                                    |
| K   | Base Amount          |                                    |
| L   | Additional Charges   |                                    |
| M   | Total                |                                    |
| N   | Address              |                                    |
| O   | ID Type              |                                    |
| P   | ID Number            |                                    |
| Q   | Transaction Ref      |                                    |
| R   | Booking ID           | e.g. `BKG-250519-4823`             |
| S   | Email Address        |                                    |

### `Pending Approvals`

| Col | Description                                          |
|-----|------------------------------------------------------|
| A   | Timestamp                                            |
| B   | Request ID (e.g. `REQ-48271`)                        |
| C   | Full Name                                            |
| D   | Organization                                         |
| E   | Email Address                                        |
| F   | Address                                              |
| G   | ID Type                                              |
| H   | ID Number                                            |
| I   | Dates (pipe-separated: `2025-05-19 | 2025-05-20`)   |
| J   | Courts (pipe-separated)                              |
| K   | Sports/Packages (pipe-separated)                     |
| L   | Start Times (pipe-separated)                         |
| M   | End Times (pipe-separated)                           |
| N   | Status: `PENDING` / `APPROVED` / `REJECTED` / `EXPIRED` |
| O   | Payment Mode                                         |
| P   | Transaction Reference                                |

---

## Pricing Logic

| Package       | Day Rate (6 AM–5 PM) | Night Rate (5 PM–10 PM) |
|---------------|---------------------|------------------------|
| Regular Games | PHP 450/hr          | PHP 550/hr             |
| Package A     | PHP 1,500/hr        | PHP 2,500/hr           |
| Package B     | PHP 600/hr          | PHP 700/hr             |
| Package C     | PHP 550/hr          | PHP 650/hr             |

---

## Setup

### 1. Create the Spreadsheet
1. Go to [Google Sheets](https://sheets.google.com) and create a new spreadsheet.
2. Add two sheets named exactly: **`Master Database`** and **`Pending Approvals`**.
3. Add header rows matching the structure above.

### 2. Create the Apps Script Project
1. In your spreadsheet, go to **Extensions → Apps Script**.
2. Delete any existing code in `Code.gs` and paste the contents of `Code.gs` from this repository.
3. Create two new HTML files (**File → New → HTML file**):
   - Name one `Index` — paste the contents of `Index.html`
   - Name the other `Public` — paste the contents of `Public.html`

### 3. Deploy as Web App
1. Click **Deploy → New deployment**.
2. Select **Web app** as the deployment type.
3. Set **Execute as**: `Me`
4. Set **Who has access**: `Anyone` (for the public form) or `Anyone within [your org]` for internal use
5. Click **Deploy** and copy the web app URL.

### 4. Access the App
| URL                        | Interface              |
|----------------------------|------------------------|
| `[your-web-app-url]`       | Admin Dashboard        |
| `[your-web-app-url]?mode=public` | Public Booking Form |

---

## File Structure

```
skills-booking-system/
├── Code.gs        # Backend — all server-side functions
├── Index.html     # Admin dashboard (single-page app)
├── Public.html    # Public booking portal
└── README.md      # This file
```

---

## Permissions Required

When deployed, the script will request the following Google OAuth scopes:

- `spreadsheets` — Read and write booking data
- `gmail.send` — Send confirmation and rejection emails
- `script.external_request` — (not required unless you add external API calls)

---

## Key Functions (`Code.gs`)

| Function | Description |
|---|---|
| `doGet(e)` | Routes requests to the correct HTML page |
| `getBookingsForDate(dateString)` | Returns all bookings for a given date |
| `saveBookingToDatabase(bookingData)` | Validates, saves, and emails a confirmed booking |
| `submitPublicRequest(reqData)` | Saves a new pending request from the public form |
| `getPendingRequests()` | Returns all currently pending requests |
| `rejectRequest(reqID, reason, email, name)` | Marks a request rejected and notifies the client |
| `getAllBookings()` | Returns the full Master Database for the admin table |
| `getAnalyticsData()` | Aggregates data for the Analytics dashboard |
| `cleanExpiredRequests()` | Marks pending requests older than 20 min as EXPIRED |
| `sendEmailReceipt(data)` | Sends an HTML booking confirmation email |

---

## Notes

- The **Gate Schedule** print view is sized for **Legal (8.5" × 14")** paper in portrait orientation.
- The **Receipt** print view produces two copies on a single legal-size page, separated by a cut line.
- Pending requests automatically expire after **20 minutes** of inactivity (enforced on both client and server).
- The public form enforces a **3-hour advance booking** rule to prevent same-hour walk-in reservations.
- `Whole Gym` bookings block all three courts for the reserved time.
