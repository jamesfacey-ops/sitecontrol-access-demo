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
| Gate visits | 1,776 (2026-10-14 to 2026-11-24) |
| Companies / workgroups | 15 / 7 |
| On site at the end of the demo day | 26 |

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

The screens are laid out for the right half of a 1920×1080 display.

## Features

- **Sign in / sign out** at the gate (`frmCheckIn`). People are looked up from the
  orientation roster. Anyone not on the roster gets a plain message and can be added
  with **ADD + SIGN IN** (their orientation is marked as not yet done). Times can be
  typed as `0730`, `730`, `6pm`, `17:30`, or `?` for an unknown sign-out time.
  Future sign-in times ask for confirmation.
- **On-site list** with click-to-sort column headings and multi-select sign-out.
- **Orientation Roster** (`frmOrientation`): everyone on the roster, with filters,
  sorting and editing.
- **Search** the daily log by name, company, truck, date and time ranges.
- **Activity counts** for any window (default: the 06:00–06:00 site day): check-ins and
  check-outs, unique individuals and unique companies, orientations done (people added to
  the roster with an orientation date in the window), plus an hour-by-hour breakdown.
  Sign-outs with an unknown time are listed separately.
- **Muster report** (`rptMuster`, `rptMusterSummary`). It lists everyone currently on
  site, grouped by company and crew, with each person's orientation date.
- **Sign Out (backup screen)** (`frmSignOut`): signs out one or more people at a typed
  time, handling overnight visits.
- **Save to SharePoint (backup)**: copies the database to a OneDrive-synced SharePoint
  folder as `SiteControl_DEMO_YYYY-MM-DD.accdb` (later backups the same day get the
  time added, so nothing is overwritten). Set the folder in `tblConfig` →
  `SharePointBackupFolder`.
- **Settings** in `tblConfig`: site name, operator, shift times, activity day start
  (`CountDayStart`) and backup folder. Change `SiteName` / `AppTitle` to rebrand it.

## Source

`src/` holds every form, report, module, macro and query exported as text
(`SaveAsText` / SQL), so changes can be read and compared on GitHub. The `.accdb`
is the working file; `src/` is for reading only.

The `SC_Build` module can rebuild the original forms from scratch, which would undo
the current layouts and fixes. Its build routines ask you to type `REBUILD` first.

## Notes

- The demo "today" is **2026-11-24**. Viewed on a later date, the 26 people on
  site show up as open visits from that day until you sign them out.
- Access tables shouldn't be shared from SharePoint or OneDrive. Run the file
  from a local disk and use **Save to SharePoint** for backups.
