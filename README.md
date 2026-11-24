# SiteControl — Access demo database

A Microsoft Access version of SiteControl: a gate sign-in/sign-out log with an
evacuation muster report, for a single site-control post. This copy is loaded
with **fictional demo data**, so you can open it and try it straight away.

Its sibling is [sitecontrol](https://github.com/jamesfacey-ops/sitecontrol), a
multi-post web program written in Go.

## What's in it

| | |
|---|---|
| Roster (people who have done orientation) | 150 |
| Gate visits | 1,775 (2026-10-14 to 2026-11-24) |
| Companies / workgroups | 15 / 7 |
| On site at the end of the demo day | 28 |

All names, companies and phone numbers (555-01xx) are made up.

## Running it

1. Install **Microsoft Access** (Microsoft 365) or the free
   [Access Runtime](https://www.microsoft.com/en-us/download/details.aspx?id=104473).
   It is Windows only.
2. Download `SiteControl_DEMO.accdb` from this repo or from the
   [latest release](../../releases/latest), and put it in a local folder, e.g. `C:\SiteControl\`.
3. Mark that folder as trusted so the code runs:
   *File → Options → Trust Center → Trust Center Settings → Trusted Locations*.
   With the Runtime, click **Open** at the security prompt.
4. Open the file. The main menu (`frmMain`) starts automatically.

## Features

- **Sign in / sign out** at the gate. People are looked up from the orientation
  roster, and anyone not on the roster is flagged.
- **Muster report** (`rptMuster`, `rptMusterSummary`). It lists everyone
  currently on site, grouped by company and crew, for an evacuation headcount.
- **Search and activity views**, and editing of people and entries.
- **Daily Excel export.** The export template is stored inside the database
  (`tblTemplate`).
- **Settings** in `tblConfig`: site name, operator, shift times and export
  folder. Change `SiteName` / `AppTitle` to rebrand it.

## Notes

- The demo "today" is **2026-11-24**. Viewed on a later date, the 28 people on
  site show up as open visits from that day until you sign them out.
- The export writes to `C:\SiteControl\Exports\` by default (`ExportFolder` in `tblConfig`).
- Access tables shouldn't be shared from SharePoint or OneDrive. Run the file
  from a local disk and back it up to cloud storage.
