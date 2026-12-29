# Get-MMSSessionContent_GUI 3.1.0

A Windows PowerShell graphical interface for discovering, filtering, and downloading Midwest Management Summit (MMS) session content from Sched.

Built on top of the excellent CopyMMSFiles project created by Andrew Johnson and contributors, this GUI edition simplifies MMS content discovery and download operations through an intuitive Windows interface.

---

## Screenshots

### Main Window

![Main window with the charcoal Sched sidebar, conference and session lists, downloads, and a link to show the activity log](images/InitialLaunch.jpg)

### Activity Log Expanded

![Main window with session dates and times and the optional activity log expanded](images/ActivityLog.jpg)

## What's New in 3.1.0 (2026-12-29)

- Restyled with the Skill-GUI default dark style: neutral charcoal surfaces, high-contrast text, and dark red reserved for primary actions, checked boxes, and the shaded hover on standard buttons.
- Input and button borders meet the WCAG 2.2 3:1 non-text contrast minimum.
- The title bar follows the dark theme (charcoal caption on Windows 11). Windows High Contrast is still respected.
- Fixed oversized text-box frames in PowerShell 7 at high display scaling, which overlapped labels, the Uncheck **Apply** button, and the conference ID hint.
- Refreshed the README screenshots.
- No functional changes.

## What's New in 3.0.0 (2026-12-26)

- A burgundy workspace with rounded controls, muted borders, and an emerald-green verified sign-in button.
- Resizable panels and sortable, resizable columns in both tables.
- Session dates and times with Sched time-zone labels, plus a title-based **Uncheck** action.
- An opt-in activity log with a visible path and a safer **Change Log...** action.
- Fixed reruns after an older GUI version was loaded in the same PowerShell process.
- The download-folder buttons stay visible at minimum window width when the log is hidden.
- A failed session save no longer stops the rest of the download. Attachment filenames are read from the URL path, and hash checks use a separate temporary file.

## Usage

Use the sidebar to sign in or look up conference IDs. The button turns emerald green when sign-in is verified. Check conferences and choose **Query Selected**, then filter and check the sessions you want. Public schedules can be browsed without signing in; sign in to enable downloads.

To remove sessions from your selection, enter comma-separated words or phrases in **Uncheck** (for example, `intune, device management`) and click **Apply**. This clears checked sessions whose titles contain any of those terms, regardless of capitalization or the current filter. It does not hide sessions, prevent you from rechecking them, or affect **Download ALL Sessions of Checked Conferences**.

In either table, click a column header to sort and click it again to reverse the order. Drag a header divider to resize a column. Sorting and custom widths stay in place while you filter or refresh the table.

The Sessions table shows the date and start/end times reported by Sched, including the time-zone label when available. Click **Date** to sort by date and then start time, or **Time** to sort by time of day. Missing schedule details are left blank. Hover over a row to see its full title and timing if the columns are narrow.

Drag the dividers between the main cards to resize them.

> [!NOTE]
> **Activity log** starts hidden and does not record anything at launch. Use **Browse...** to explicitly choose a download folder, then select **Show Activity log** at the bottom to start logging in that folder. Earlier activity is not recorded; hiding an active log does not stop it.

Use **Change Log...** to copy the current log to a different location or filename without overwriting existing files. Download reports still go to `C:\Scripts`.

## Features

- Automatic MMS conference discovery
- Conference accessibility validation
- Sched credential authentication
- Public-content access
- Conference filtering
- Session filtering
- Session selection with checkboxes
- Download all sessions for selected conferences
- Download individual sessions
- Download logging
- Excel export support
- CSV fallback reporting
- PowerShell 5.1 support
- PowerShell 7 support
- Automatic STA relaunch when required

---

## Installation

1. Download the latest release.
2. Open PowerShell.
3. Run:

```powershell
.\Get-MMSSessionContent_GUI.ps1
```

---

## Requirements

- Windows 10 or Windows 11
- Built-in Windows PowerShell 5.1 or an existing PowerShell 7 installation. The GUI uses Windows Forms; no extra GUI packages are needed.
- Internet access
- Valid Sched account with access to the conferences you want to download from
- Write access to `C:\Scripts` and the download destination

> [!TIP]
> ImportExcel is optional. Without it, download reports are exported to CSV automatically.

---

## Credits

This project is based on the CopyMMSFiles project.

Original Project:
https://github.com/AndrewJNet/CopyMMSFiles

Original Author:
Andrew Johnson

Additional credit goes to all contributors of the original project.

---

## Author

Keith Nail

My 02D Cents

https://www.my02dcents.com

---

## License

This script is provided strictly AS-IS, with no guarantees, warranties, or support commitments. 
The author assumes no responsibility for any issues, data loss, service interruptions, or compatibility changes resulting from its use. 
Users should thoroughly test the script in their own environment before relying on it. The 3.0.0 GUI was smoke-tested on Windows 11 with Windows PowerShell 5.1 and PowerShell 7.6.11.
