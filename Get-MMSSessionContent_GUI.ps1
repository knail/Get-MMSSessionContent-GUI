<#
.SYNOPSIS
    GUI for discovering, filtering, and downloading Midwest Management Summit (MMS)
    session content from Sched.

.DESCRIPTION
    This script provides a graphical user interface for discovering,
    selecting, filtering, and downloading Midwest Management Summit (MMS)
    session content from Sched.

    ## What's New in 3.1.0-GUI (2026-12-29)

    - Restyled the workspace with the Skill-GUI default Maroon dark style: neutral
      charcoal surfaces, high-contrast off-white text, and dark red reserved for
      primary actions, checked boxes, and the shaded hover on standard buttons.
      Input and button borders meet the WCAG 2.2 3:1 non-text contrast minimum.
      The title bar now follows the dark theme (charcoal caption on Windows 11).
    - Fixed oversized rounded text-box frames in PowerShell 7 at high display scaling.
      Single-line TextBox heights already follow the real DPI before the form auto-scales,
      so their frames were scaled twice and overlapped labels and the Apply button.
      Functionality, layout, and the green verified sign-in state are unchanged.

    ## What's New in 3.0.0-GUI (2026-12-26)

    - Redesigned the workspace with a burgundy sidebar, rounded controls and cards,
      muted borders, and visible keyboard focus. Verified sign-in turns emerald green.
    - Added draggable panel dividers and sortable, resizable columns in both tables.
    - Added session dates, start/end times, and time-zone labels when supplied by
      Sched. These are read from the existing schedule request.
    - Added an Uncheck action that removes matching titles from the selected-session
      download list without hiding them or changing the bulk-download action.
    - Made activity logging opt-in. The log starts hidden and does not record until
      a download folder is explicitly chosen and Show Activity log is selected.
      The current path is shown when expanded; Change Log copies existing entries
      to a new filename or location without overwriting files.
    - Fixed reruns in an open PowerShell session that had older GUI types loaded.
      No additional GUI packages are required on Windows PowerShell 5.1 or PowerShell 7.
    - Kept the download-folder buttons visible at minimum window width when the log is hidden.
    - Isolated failed session saves so one inaccessible path does not stop the
      rest of the download, and corrected attachment filename and hash-check handling.

    ## Startup and Conference Selection

    The main window opens without a credential popup or automatic network query.
    All 17 preloaded conferences are initially visible with an access status of
    Not queried. Conference checkboxes select query targets and filter the loaded
    session list. Select All includes visible conferences that are not yet queried.

    Query Selected refreshes only checked conferences, including checked past
    years. It retains the catalog and sessions previously loaded for other
    conferences. Refreshing a conference replaces its old sessions and selections.

    ## Authentication

    Public schedules may be queried without signing in, but all conference-file
    downloads require a completed Sign In. Enter a username and password and click
    Sign In. Authentication is verified against
    the first checked conference, or 2026atmoa when none is checked. A successful
    sign-in does not guarantee access to every conference. Before downloading, the
    application verifies authenticated access to every distinct target conference.
    If any check fails or falls back to public mode, the job stops before writing
    session metadata or attachments. Cached anonymous sessions cannot bypass this gate.

    Editing either credential field clears the active credential and web-session
    caches and resets the button to Sign In. Passwords are not written to logs
    or results; query messages may include the username. The masked password
    textbox retains its value in process memory.
    Both download buttons remain disabled until Sign In succeeds and are disabled
    again when either credential field changes. Schedule browsing remains available.

    ## Discovery and Manual Queries

    Discover IDs probes configured year/suffix combinations and appends valid
    conferences without loading their sessions or clearing existing results.
    Discovery uses the Show past years setting to choose its probing year range.

    Add and Query accepts the ID suffix only, such as 2027atmoa or midway, rather
    than a full URL. IDs must contain only letters and numbers. A new ID is appended
    to the catalog, checked, and immediately queried. Existing IDs are reused.
    Manually queried entries remain visible despite year/access visibility filters.

    ## Session Filtering and Downloads

    The session list shows loaded sessions from checked conferences, or all loaded
    sessions not hidden by the year setting when no conferences are checked.
    Text filtering matches session titles or conference IDs without regard to case.
    Filtering changes the display, not the underlying checked-session selections.
    Use Uncheck with comma-separated words or phrases to clear matching selections,
    including matches hidden by the current filter. Matching is case-insensitive.

    Download SELECTED Sessions uses all checked session objects, including checked
    sessions currently outside the text filter. Download ALL Sessions of Checked
    Conferences uses all loaded sessions from checked, accessible, year-visible
    conferences and requests confirmation before starting.

    Files are grouped by conference and sanitized session title. Session Info.txt
    is written unless excluded. Existing files are skipped unless hash comparison
    is enabled; hash comparison downloads a temporary copy and replaces changed
    content. Only Sched hosted-file links are downloaded, not arbitrary linked sites.

    ## Logging, Reporting, and Cancellation

    The status strip is always visible. To start the optional activity log, use
    Browse to choose a download folder and select Show Activity log. Earlier events
    are not recorded. Hiding an active log does not stop it. Reports remain under
    C:\Scripts and use ImportExcel when available, with a UTF-8 CSV fallback.

    Cancel stops the current operation, including an in-flight HTTP request, while
    leaving the window available for a new operation. Closing the window hides it
    immediately if busy, cancels pending requests, and closes it after cleanup.
    Incomplete new files and hash-check temporary files are removed; completed files
    are retained. Cancelled jobs do not begin result export. A report already being
    written finishes before cleanup. Window-close tracking is native WinForms code
    and does not invoke a PowerShell FormClosing callback on a stopped pipeline.

    ## Attribution

    This project is based on Get-MMSSessionContent.ps1 Version 1.7.4 from
    the CopyMMSFiles project and would not exist without the work of the
    original authors and contributors listed below.

    Original Project:
        Andrew Johnson
        https://github.com/AndrewJNet/CopyMMSFiles

    Original Contributors:

        Duncan Russell
        http://www.sysadmintechnotes.com

        Andrew Johnson
        https://github.com/AndrewJNet

        Evan Yeung
        https://www.forevanyeung.com

        Chris Kibble
        https://www.christopherkibble.com

        Jon Warnken
        https://www.mrbodean.net

        Oliver Baddeley
        Desert Edition Contributor

        Benjamin Reynolds
        https://sqlbenjamin.wordpress.com

        Jorge Suarez
        https://github.com/jorgeasaurus

        Nathan Ziehnert
        https://z-nerd.com

        Piotr Gardy
        https://garit.pro

    GUI Edition:

        Keith Nail
        Marion, North Carolina
        https://www.my02dcents.com

    MMS Conference Website:
        https://mmsmoa.sched.com

    GUI Enhancements Include:

        - Dark Windows Forms workspace with a dedicated Sched access and discovery sidebar
        - On-demand MMS conference discovery
        - Conference accessibility validation
        - Conference and session filtering
        - Session selection with checkbox support
        - Bulk conference downloads
        - Individual session downloads
        - In-window sign-in with optional anonymous mode
        - Download logging
        - Results reporting
        - Excel export support with CSV fallback
        - Preloaded conference catalog with on-demand session inventory
        - Automatic STA relaunch when required

    Run with NO parameters:

        1. The GUI opens directly with the preloaded conference catalog.
        2. Query public schedules without signing in; complete Sign In before downloading files.
        3. Select one or more conferences and use Query Selected.
        4. Discover IDs finds additional conferences without querying their sessions.
        5. Manually queried conferences are appended without removing the catalog.
        6. Users can:
             - Download all sessions from selected conferences
             - Download selected sessions only
             - Review session metadata before downloading
        7. Enable activity logging separately if desired.

    Requirements:

        - Windows 10 or Windows 11
        - PowerShell 5.1 or PowerShell 7.x
        - Internet connectivity
        - Valid Sched credentials and conference permissions for protected content
        - Write permission to C:\Scripts and the selected download folder
        - Optional ImportExcel module for Excel reports; otherwise CSV is used

    ## Files Written

    Session Content:
        <DownloadLocation>\mms<ConferenceId>\<SanitizedSessionTitle>\

    Optional Session Metadata:
        <DownloadLocation>\mms<ConferenceId>\<SanitizedSessionTitle>\Session Info.txt

    Default Download Location:
        C:\Scripts\MMSContent

    Log File:
        <SelectedDownloadFolder>\yyyy-MM-dd_HHmm-MMS-Download-Log.txt
        Created only after the download folder is chosen and Activity log is opened.
        If the name is taken, a number is added before .txt, starting with -2.

    Results Export:
        C:\Scripts\yyyy-MM-dd_HHmm-MMS-Download-Results.xlsx

    CSV Fallback:
        C:\Scripts\yyyy-MM-dd_HHmm-MMS-Download-Results.csv

    Result Fields:
        Timestamp, Conference, Session, File, Status, Path

    Result Statuses:
        Downloaded, Updated, Skipped, Failed, Failed (session page),
        Failed (login), Failed (session files), No files

    A result report is started only if the job was not cancelled and has result records.

.INPUTS
    None. The script has no command-line parameters and does not accept pipeline input.
    Conference IDs, credentials, selections, and download options are entered in the GUI.

.OUTPUTS
    None. The script does not emit objects to the pipeline.

.NOTES

    Script Name:           Get-MMSSessionContent_GUI.ps1
    Version:               3.1.0-GUI
    Author:                Keith Nail
    Website:               https://www.my02dcents.com
    Created:               2026-10-23
    Documentation Updated: 2026-12-29

    Based On:
        Get-MMSSessionContent.ps1 Version 1.7.4

    Original Project:
        https://github.com/AndrewJNet/CopyMMSFiles

    Purpose:
        Provide a graphical front-end for discovering,
        browsing, filtering, and downloading MMS session
        content without requiring command-line parameters.

        ## Section Map

        - Prerequisites and Assemblies: Windows/STA checks, assemblies, TLS, progress.
        - Global Settings and State: output locations, caches, selections, operation flags.
        - Conference Catalog: known IDs, conference metadata, year/access visibility.
        - Logging Functions: disk/GUI logging, status updates, result records.
        - Helper Functions: responsive waits, HTTP retry, HTML parsing, credentials.
        - Credential Prompt: retained legacy dialog; not used by the current launch path.
        - Authentication and Conference Query Functions: sign-in, schedules, discovery.
        - Download Functions: per-file handling, session metadata, download jobs.
        - Export Functions: timestamped Excel reports with automatic CSV fallback.
        - GUI Theme: native Windows Forms controls, rounded surfaces, and table sorting.
        - GUI State Functions: selection synchronization, filtering, busy-state controls.
        - Build GUI: credentials, conference/session lists, downloads, status, log.
            - Main Form and Split Layout
            - Credentials and Conference Actions
            - Conference Inventory
            - Loaded Sessions
            - Download Options and Actions
            - Progress, Current Status, and Activity Log
            - Styling and Final Layout
        - Event Handlers: user actions, visibility changes, cancellation, startup display.
            - In-Window Sign In
            - Credential Edits
            - Query Selected Conferences and Discover IDs
            - Query a Manual Conference
            - Conference Selection and Availability
            - Past Conference Visibility
            - Session Filtering and Selection
            - Activity Log Visibility
            - Change Activity Log
            - Browse and Open Download Folder
            - Download Selected Sessions
            - Download All Sessions of Checked Conferences
            - Cancel Active Operation
            - Initial Form Display
        - Launch GUI: modal application loop and form disposal.

        ## Operational Notes

        - Windows Forms requires Windows and a single-threaded apartment (STA).
        - Queries and downloads run synchronously while selected helpers process UI events.
        - HTTP 429 responses receive one delayed retry; other request errors propagate.
        - Sched HTML changes can affect login detection, schedule parsing, and hosted links.
        - Known Private conferences require credentials; public/discovered sites may fall
            back to anonymous access if their login attempt is not accepted.
        - The retained legacy dialog is not invoked by startup or by the Sign In button.

    Version History

    Date          Version       Author          Notes
    ----------    -----------   -------------   -----------------------------------
    2026-12-29    3.1.0-GUI     Keith Nail      Applied the Skill-GUI default Maroon dark style
                                                (charcoal surfaces, dark-red highlights).

    2026-12-26    3.0.0-GUI     Keith Nail      New workspace, session timing and exclusion,
                                                resizable tables and panels, opt-in logging,
                                                and GUI compatibility fixes. See What's New.

    2026-10-23    2.1.1-GUI     Keith Nail      Initial GUI release based on
                                                Get-MMSSessionContent.ps1 v1.7.4

    2026-10-23    2.1.2-GUI     Keith Nail      Updated GUI release with improved functionality
                                                and bug fixes. Not to initially query past years of MMS conferences, but to allow the user to select the year of interest.

    2026-11-02    2.1.2-GUI     Keith Nail      Current workflow documentation: direct GUI
                                                launch, selected queries, in-window sign-in,
                                                manual append, and on-demand discovery.

.EXAMPLE

    .\Get-MMSSessionContent_GUI.ps1

    Launches the GUI with the conference catalog and in-window sign-in controls.

.EXAMPLE

    powershell.exe -STA -ExecutionPolicy Bypass `
        -File .\Get-MMSSessionContent_GUI.ps1

    Launches the GUI directly in Windows PowerShell with an STA thread.

.EXAMPLE

    pwsh.exe -STA -NoProfile -File .\Get-MMSSessionContent_GUI.ps1

    Launches the GUI using PowerShell 7 on Windows. Select conferences in the
    main window, then click Query Selected to retrieve their sessions.

.LINK

    https://www.my02dcents.com

.LINK

    https://github.com/AndrewJNet/CopyMMSFiles

.LINK

    https://mmsmoa.sched.com

#>


# ==================================================
# MARK: Prerequisites and Assemblies
# ==================================================
<#
## Prerequisites and Assemblies
### Purpose
Prepare a Windows Forms-compatible execution environment before creating controls.
### Execution Flow
- Reject an explicitly non-Windows platform before loading Windows-only assemblies.
- Relaunch the saved script with `-STA` when the current thread is not STA, then return.
- Load Windows Forms, Drawing, and Web utilities; enable native visual styles.
- Compile the native MmsContentForm lifecycle type once, using the host's assembly paths.
- Attempt to add TLS 1.2 support and suppress console web-request progress output.
### Dependencies and Limitations
Requires Windows and a saved script path for automatic relaunch. The relaunch preserves
the host executable; it does not authenticate, discover conferences, or show a sign-in popup.
MmsContentForm records ShutdownRequested without a PowerShell event callback. When busy,
it hides and defers closing until CompleteOperation; otherwise it closes immediately.
#>
if ($PSVersionTable.PSObject.Properties.Name -contains 'Platform' -and $PSVersionTable.Platform -and $PSVersionTable.Platform -ne 'Win32NT') {
    Write-Host 'This GUI requires Windows (Windows Forms).' -ForegroundColor Red
    return
}

# Windows Forms requires STA; relaunch the saved script in the same host executable if needed.
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
    if ($PSCommandPath) {
        $HostExe = (Get-Process -Id $PID).Path
        Start-Process -FilePath $HostExe -ArgumentList @('-STA', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
    }
    else {
        Write-Host 'Please run this script from a saved .ps1 file or start PowerShell with the -STA switch.' -ForegroundColor Red
    }
    return
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Web
if (-not ('MmsContentForm' -as [type])) {
    $FormReferences = @(
        [System.Windows.Forms.Form].Assembly.Location
        [System.ComponentModel.Component].Assembly.Location
        [System.ComponentModel.CancelEventArgs].Assembly.Location
    ) | Select-Object -Unique
    Add-Type -ReferencedAssemblies $FormReferences -TypeDefinition @'
public class MmsContentForm : System.Windows.Forms.Form
{
    public bool ShutdownRequested { get; private set; }
    public bool OperationActive { get; set; }

    protected override void OnFormClosing(System.Windows.Forms.FormClosingEventArgs CloseArgs)
    {
        ShutdownRequested = true;
        if (OperationActive)
        {
            CloseArgs.Cancel = true;
            Hide();
        }
        base.OnFormClosing(CloseArgs);
    }

    public void CompleteOperation()
    {
        OperationActive = false;
        if (ShutdownRequested && !IsDisposed)
        {
            Close();
        }
    }
}
'@
}
[System.Windows.Forms.Application]::EnableVisualStyles()

try { [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12 } catch { }

# Suppress console HTTP progress so the GUI's progress bar is the primary progress display.
$ProgressPreference = 'SilentlyContinue'
# ==================================================
# ^^^^^ Prerequisites and Assemblies ^^^^^
# ==================================================

# ==================================================
# MARK: Global Settings and State
# ==================================================
<#
## Global Settings and State
### Purpose
Initialize output defaults and the script-scoped data shared by functions and GUI handlers.
### Output Locations
- `OutputRoot`: `C:\Scripts`, created if missing; receives download-result reports.
- `DefaultDownloadLocation`: `C:\Scripts\MMSContent`; may be overridden in the GUI.
- `RunStamp` prefixes log filenames; `LogFile` tracks the current activity log.
### Data and Operation State
- `Sessions` stores per-conference HTTP sessions; `EventCache` stores parsed schedule entries.
- `SessionList` stores loaded session objects and their download checkbox states.
- `Results` stores the current download job's report records; each new job clears it.
- `Credential`, `CancelRequested`, `IsBusy`, and `SuppressEvents` control authentication,
  cooperative cancellation, overlapping operations, and programmatic checkbox updates.
All state is in memory for this run; previously exported reports are not imported at launch.
#>
$Script:OutputRoot = 'C:\Scripts'
$Script:DefaultDownloadLocation = Join-Path -Path $Script:OutputRoot -ChildPath 'MMSContent'
$Script:RunStamp = Get-Date -Format 'yyyy-MM-dd_HHmm'
$Script:LogFile = ''
$Script:DownloadFolderChosen = $false

if (-not (Test-Path -Path $Script:OutputRoot)) {
    New-Item -ItemType Directory -Force -Path $Script:OutputRoot | Out-Null
}

$Script:RegexIgnoreCase = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
$Script:NewLine = [System.Environment]::NewLine

$Script:Sessions = @{}          # Conference ID -> authenticated or anonymous HTTP session.
$Script:EventCache = @{}        # Conference ID -> cached parsed schedule/session objects.
$Script:SessionList = New-Object -TypeName System.Collections.Generic.List[object]   # Loaded sessions and persistent checkbox states.
$Script:Results = New-Object -TypeName System.Collections.Generic.List[object]       # Result records for the current download job.
$Script:Credential = $null
$Script:CancelRequested = $false
$Script:IsBusy = $false
$Script:SuppressEvents = $false
# ==================================================
# ^^^^^ Global Settings and State ^^^^^
# ==================================================

# ==================================================
# MARK: Conference Catalog
# ==================================================
<#
## Conference Catalog
### Purpose
Maintain an ordered conference inventory independently of whether its schedule has been queried.
### Entry Fields
| Field | Meaning |
| --- | --- |
| `Id`, `Name` | Sched ID suffix and display name; the host is `mms<Id>.sched.com`. |
| `Type`, `Year` | Public/Private/Discovered classification and extracted four-digit year. |
| `Access`, `SessionCount` | Last query outcome and number of loaded sessions. |
| `Checked`, `Queried` | Current selection and whether an access query was attempted. |
| `Manual` | Visibility override for an entry queried through Add and Query. |
### Ordering and Visibility
The 17 known entries are added in source order. New discoveries and manual IDs append to
the same list; lookup is case-insensitive. Legacy IDs without a year return year zero and
are normally considered past. Manual entries bypass the past-year visibility restriction.
Discovery combines configured suffixes with years beginning at `ProbeStartYear` when enabled
by the chosen discovery scope; preloaded entries are not proof that a site is still available.
#>
# Extract the first four-digit 20xx year; return zero for IDs with no embedded year.
function Get-ConferenceYear {
    param([Parameter(Mandatory = $true)][string]$ConfId)

    $YearMatch = [System.Text.RegularExpressions.Regex]::Match($ConfId, '20\d{2}')
    if ($YearMatch.Success) { return [int]$YearMatch.Value }
    return 0
}

# Create a consistent catalog record with no loaded sessions and no initial selection.
function New-ConferenceEntry {
    param(
        [Parameter(Mandatory = $true)][string]$Id,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$Type
    )

    return [PSCustomObject]@{
        Id           = $Id
        Name         = $Name
        Type         = $Type          # Public / Private / Discovered; controls anonymous fallback policy.
        Year         = Get-ConferenceYear -ConfId $Id
        Access       = 'Not queried'
        SessionCount = 0
        Checked      = $false
        Queried      = $false
        Manual       = $false
    }
}

# Preload known conference IDs and access classifications from the original public/private lists.
$Script:ConferenceCatalog = New-Object -TypeName System.Collections.Generic.List[object]
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2015'      -Name 'MMS 2015'                        -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2016'      -Name 'MMS 2016'                        -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2017'      -Name 'MMS 2017'                        -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2018'      -Name 'MMS 2018'                        -Type 'Private'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id 'de2018'    -Name 'MMS 2018 Desert Edition'         -Type 'Private'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2019'      -Name 'MMS 2019'                        -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id 'jazz'      -Name 'MMS Jazz Edition'                -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id 'miami'     -Name 'MMS Miami Edition'               -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2022atmoa' -Name 'MMS 2022 at MOA'                 -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2023atmoa' -Name 'MMS 2023 at MOA'                 -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2023miami' -Name 'MMS 2023 Miami Edition'          -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2024atmoa' -Name 'MMS 2024 at MOA'                 -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2024fll'   -Name 'MMS 2024 Flamingo Edition (FLL)' -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2025atmoa' -Name 'MMS 2025 at MOA'                 -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2025music' -Name 'MMS 2025 Music City Edition'     -Type 'Public'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id '2026atmoa' -Name 'MMS 2026 at MOA'                 -Type 'Private'))
$Script:ConferenceCatalog.Add((New-ConferenceEntry -Id 'midway'    -Name 'MMS 2026 Midway Edition'         -Type 'Public'))


# Discovery candidates combine these suffixes with the requested probing year range.
$Script:ProbeSuffixes = @('atmoa', 'miami', 'fll', 'music')
$Script:ProbeStartYear = 2022

# Return the existing catalog object by case-insensitive ID, or null when it is unknown.
function Get-ConferenceInfo {
    param([Parameter(Mandatory = $true)][string]$ConfId)

    foreach ($Conf in $Script:ConferenceCatalog) {
        if ($Conf.Id -ieq $ConfId) { return $Conf }
    }
    return $null
}

# Compare the stored conference year with the current local year; year-zero legacy entries are past.
function Test-IsPastConference {
    param([Parameter(Mandatory = $true)][object]$Conf)

    return ([int]$Conf.Year -lt (Get-Date).Year)
}

# Apply Show past years; manually queried entries remain visible regardless of their year.
function Test-IsHiddenConference {
    param([Parameter(Mandatory = $true)][object]$Conf)

    if ($Conf.Manual) { return $false }
    if ($Script:ChkPast -and $Script:ChkPast.Checked) { return $false }
    return (Test-IsPastConference -Conf $Conf)
}
# ==================================================
# ^^^^^ Conference Catalog ^^^^^
# ==================================================

# ==================================================
# MARK: Logging Functions
# ==================================================
<#
## Logging Functions
### Purpose
Keep disk logging, the GUI activity log, the status label, and result records consistent.
### Function Responsibilities
- `Write-Log`: prefix messages with `yyyy-MM-dd_HHmmss` and a level, append to the log
    file, and mirror messages to the GUI log when that control exists.
- `Set-Status`: replace the current status-label text without creating a result record.
- `Add-DownloadResult`: append Timestamp/Conference/Session/File/Status/Path fields
    for a file outcome or a session-level failure/no-files outcome.
### UI and Failure Behavior
Logging and status updates process pending UI events. Disk log-write failures show a warning
without aborting the requested operation. Result
records are exported later by the download job, not by these helpers.
#>
# Append a leveled timestamped message to disk and the GUI, then process pending UI events.
function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [string]$Level = 'INFO'
    )

    if ((Test-CancellationRequested) -and $Level -eq 'ERROR') { return }
    if (-not $Script:LogFile) {
        if ($Level -in @('WARN', 'ERROR')) { Write-Warning $Message }
        Update-UiEvents
        return
    }
    $Line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd_HHmmss'), $Level, $Message
    try { Add-Content -LiteralPath $Script:LogFile -Value $Line -ErrorAction Stop }
    catch {
        $LogWarning = 'Could not write to the activity log at "{0}": {1}' -f $Script:LogFile, $_.Exception.Message
        Write-Warning $LogWarning
        if ($Script:TxtLog -and -not $Script:TxtLog.IsDisposed) {
            $Script:TxtLog.AppendText($LogWarning + $Script:NewLine)
        }
    }

    if ($Script:TxtLog -and -not $Script:TxtLog.IsDisposed) {
        $Script:TxtLog.AppendText($Line + $Script:NewLine)
    }
    Update-UiEvents
}

function Set-ActivityLogPath {
    param([string]$Path)

    $Folder = [System.IO.Path]::GetDirectoryName($Path)
    $Name = [System.IO.Path]::GetFileName($Path)
    $Prefix = $Script:RunStamp + '-'
    if (-not $Name.StartsWith($Prefix, [System.StringComparison]::Ordinal)) { $Name = $Prefix + $Name }
    $NewPath = Join-Path -Path $Folder -ChildPath $Name
    if ([string]::Equals($NewPath, $Script:LogFile, [System.StringComparison]::OrdinalIgnoreCase)) { return }

    [System.IO.File]::Copy($Script:LogFile, $NewPath, $false)
    $Script:LogFile = $NewPath
    $Script:TxtLogPath.Text = $NewPath
    Write-Log -Message ('Activity log changed to: ' + $NewPath)
}

# Update the single current-status label when available; this does not append to the log.
function Set-Status {
    param([string]$Text)

    if ($Script:Form -and ($Script:Form.IsDisposed -or $Script:Form.ShutdownRequested)) { return }
    if ($Script:LblStatus -and -not $Script:LblStatus.IsDisposed) {
        $Script:LblStatus.Text = $Text
    }
    Update-UiEvents
}

# Record one file/session outcome using the fixed report schema consumed by the export function.
function Add-DownloadResult {
    param(
        [string]$ConfId,
        [string]$SessionTitle,
        [string]$FileName,
        [string]$Status,
        [string]$Path
    )

    $Script:Results.Add([PSCustomObject]@{
            Timestamp  = Get-Date -Format 'yyyy-MM-dd_HHmmss'
            Conference = $ConfId
            Session    = $SessionTitle
            File       = $FileName
            Status     = $Status
            Path       = $Path
        })
}
# ==================================================
# ^^^^^ Logging Functions ^^^^^
# ==================================================

# ==================================================
# MARK: Helper Functions
# ==================================================
<#
## Helper Functions
### Purpose
Provide shared request handling, HTML normalization, session-link extraction, and credential creation.
### HTTP and Responsiveness
`Wait-WithDoEvents` waits in short intervals and observes cooperative cancellation.
`Get-ErrorStatusCode` extracts an HTTP response status when available, otherwise zero.
`Update-UiEvents` processes messages only while the form is open and maps native shutdown
state to the cancellation flag. `Test-CancellationRequested` checks both operation and
native form state. `Invoke-CancellableWebRequest` runs HTTP work in an isolated PowerShell
runspace, processes GUI events while waiting, stops pending work on cancellation, and
disposes its pipeline in finally. Request parameters and cookie sessions stay in process.
`Invoke-SchedRequest` forwards options with a 30-second timeout and retries HTTP 429 once
after a 20-second wait; cancellation prevents that retry. Discovery probes use 15 seconds.
### Parsing
`Invoke-BasicHTMLParser` converts selected line breaks, links, speaker blocks, and lists
to readable metadata text before stripping remaining tags. `Get-EventLinkPairs` combines
parsed anchors with raw HTML/title fallbacks and deduplicates session URLs. These parsers
target Sched markup and are not general-purpose HTML parsers.
`Get-SchedTimingByUrl` reads session dates and time ranges from the schedule HTML without
making additional requests or converting them to the computer's time zone.
### Credentials
`Get-CurrentCredential` returns null for incomplete GUI credentials or constructs a
PSCredential from the current fields. Construction alone does not authenticate to Sched.
#>
# Process pending UI messages without invoking controls after native shutdown begins.
function Update-UiEvents {
    if ($Script:Form -and -not $Script:Form.IsDisposed -and -not $Script:Form.ShutdownRequested) {
        [System.Windows.Forms.Application]::DoEvents()
    }
    if ($Script:Form -and ($Script:Form.IsDisposed -or $Script:Form.ShutdownRequested)) {
        $Script:CancelRequested = $true
    }
}

# Treat window shutdown/disposal as cancellation even before the script flag is synchronized.
function Test-CancellationRequested {
    return ($Script:CancelRequested -or ($Script:Form -and ($Script:Form.IsDisposed -or $Script:Form.ShutdownRequested)))
}

# Keep the UI responsive during a bounded wait; stop waiting when cancellation is requested.
function Wait-WithDoEvents {
    param([int]$Seconds = 1)

    $EndTime = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $EndTime -and -not (Test-CancellationRequested)) {
        Start-Sleep -Milliseconds 200
        Update-UiEvents
    }
}

# Read an HTTP status from the exception response when supported by the current host.
function Get-ErrorStatusCode {
    param($ErrorRecord)

    try {
        if ($ErrorRecord.Exception.Response) { return [int]$ErrorRecord.Exception.Response.StatusCode }
    }
    catch { }
    return 0
}

# Treat null, empty strings, and whitespace-only values as blank.
function Test-IsBlank {
    param($Value)
    return ([System.String]::IsNullOrWhiteSpace([string]$Value))
}

# Run HTTP work off the UI thread and stop/dispose the worker when cancellation is requested.
function Invoke-CancellableWebRequest {
    param([Parameter(Mandatory = $true)][hashtable]$RequestParameters)

    if (Test-CancellationRequested) { throw [System.OperationCanceledException]::new('Operation cancelled.') }
    $RequestPipeline = [System.Management.Automation.PowerShell]::Create()
    $PendingRequest = $null
    try {
        [void]$RequestPipeline.AddScript('param($RequestParameters) $ProgressPreference = "SilentlyContinue"; Invoke-WebRequest @RequestParameters').AddArgument($RequestParameters)
        $PendingRequest = $RequestPipeline.BeginInvoke()
        while (-not $PendingRequest.IsCompleted) {
            Update-UiEvents
            if (Test-CancellationRequested) {
                $RequestPipeline.Stop()
                throw [System.OperationCanceledException]::new('Operation cancelled.')
            }
            [void]$PendingRequest.AsyncWaitHandle.WaitOne(50)
        }
        if (Test-CancellationRequested) { throw [System.OperationCanceledException]::new('Operation cancelled.') }
        try {
            return $RequestPipeline.EndInvoke($PendingRequest)
        }
        catch {
            if ($RequestPipeline.Streams.Error.Count -gt 0) { throw $RequestPipeline.Streams.Error[0] }
            throw
        }
    }
    finally {
        if ($PendingRequest -and -not $PendingRequest.IsCompleted) { $RequestPipeline.Stop() }
        $RequestPipeline.Dispose()
    }
}

<#
.SYNOPSIS
    Sends a cancellable HTTP request to Sched.

.DESCRIPTION
    Uses the supplied web session and passes a 30-second timeout to Invoke-WebRequest.
    On HTTP 429, waits 20 seconds and retries once unless cancellation is requested.
    Other request errors propagate.

.PARAMETER Uri
    The Sched URL to request.

.PARAMETER WebSession
    The web session that carries cookies for the conference.

.PARAMETER Method
    The HTTP method. Defaults to GET.

.PARAMETER Body
    The optional request body.

.PARAMETER Headers
    Optional request headers.

.PARAMETER OutFile
    The optional path where the response body is saved.

.OUTPUTS
    A web response object when OutFile is omitted. No pipeline output when saving to OutFile.
#>
function Invoke-SchedRequest {
    param(
        [Parameter(Mandatory = $true)][string]$Uri,
        [Parameter(Mandatory = $true)]$WebSession,
        [string]$Method = 'GET',
        [string]$Body,
        [hashtable]$Headers,
        [string]$OutFile
    )

    $Params = @{
        Uri             = $Uri
        WebSession      = $WebSession
        Method          = $Method
        UseBasicParsing = $true
        ErrorAction     = 'Stop'
        TimeoutSec      = 30
    }
    if ($Body) { $Params['Body'] = $Body }
    if ($Headers) { $Params['Headers'] = $Headers }
    if ($OutFile) { $Params['OutFile'] = $OutFile }

    try {
        return (Invoke-CancellableWebRequest -RequestParameters $Params)
    }
    catch {
        $Err = $_
        if (Test-CancellationRequested) { throw [System.OperationCanceledException]::new('Operation cancelled.') }
        if ((Get-ErrorStatusCode -ErrorRecord $Err) -eq 429) {
            Write-Log -Message 'HTTP 429 (Too Many Requests) received. Waiting 20 seconds, then retrying once.' -Level 'WARN'
            Wait-WithDoEvents -Seconds 20
            if (Test-CancellationRequested) { throw [System.OperationCanceledException]::new('Operation cancelled.') }
            return (Invoke-CancellableWebRequest -RequestParameters $Params)
        }
        throw
    }
}

# Convert supported Sched description markup into readable text with Markdown-style links/lists.
function Invoke-BasicHTMLParser {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Html,
        [Parameter(Mandatory = $true)][string]$SchedBaseURL
    )

    $Html = $Html.Replace('<br>', "`r`n").Replace('<br/>', "`r`n").Replace('<br />', "`r`n") # Normalize common HTML line-break variants.

    # Preserve separation between speaker/session blocks in the exported metadata text.
    $Html = $Html.Replace('<div class="sched-person-session">', "`r`n`r`n")

    # Render anchors as [label](URL), resolving relative links against the conference site.
    $LinkRegex = '(?<texttoreplace><a.*?href="(?<link>.*?)".*?>(?<content>.*?)<\/a>)'
    $LinkMatches = [System.Text.RegularExpressions.Regex]::Matches($Html, $LinkRegex, $Script:RegexIgnoreCase)
    foreach ($LinkMatch in $LinkMatches) {
        $LinkTarget = $LinkMatch.Groups['link'].Value
        if (-not $LinkTarget.StartsWith('http')) { $LinkValue = $SchedBaseURL + '/' + $LinkTarget } else { $LinkValue = $LinkTarget }
        $OpenSquare = [System.Char]91
        $CloseSquare = [System.Char]93
        $ReplaceWith = ' ' + $OpenSquare + $LinkMatch.Groups['content'].Value + $CloseSquare + '(' + $LinkValue + ')'
        $Html = $Html.Replace($LinkMatch.Groups['texttoreplace'].Value, $ReplaceWith)
    }

    # Convert supported unordered-list markup to line-separated bullet text.
    $ListRegex = '(?<texttoreplace><ul[^>]?>(?<content>.*?)<\/ul>)'
    $ListMatches = [System.Text.RegularExpressions.Regex]::Matches($Html, $ListRegex, $Script:RegexIgnoreCase)
    foreach ($ListMatch in $ListMatches) {
        $ListContent = $ListMatch.Groups['content'].Value.Replace('<li>', "`r`n* ").Replace('</li>', '')
        $Html = $Html.Replace($ListMatch.Groups['texttoreplace'].Value, $ListContent)
    }

    # Remove the arrow entity, preserve div breaks, and strip remaining HTML tags.
    $Html = $Html.Replace('&rarr;', '')
    $Html = $Html -replace '<div[^>]+>', "`r`n"
    $Html = $Html -replace '<[^>]+>', '' # Leave text after the supported transformations.

    return $Html
}

# Build unique event URL/title pairs, recovering titles from HTML or URL slugs when needed.
function Get-EventLinkPairs {
    param(
        [Parameter(Mandatory = $true)]
        [object]$SchedulePage
    )

    $EventPairs = New-Object -TypeName System.Collections.Generic.List[object]
    $EventTitleByUrl = @{}

    if ($SchedulePage.Content) {
        $EventRegex = '<a[^>]+href="(?<url>event\/[^"#?]+)"[^>]*>(?<title>.*?)<\/a>'
        $FlatContent = $SchedulePage.Content.Replace("`r", '').Replace("`n", '')
        $EventMatches = [System.Text.RegularExpressions.Regex]::Matches($FlatContent, $EventRegex, $Script:RegexIgnoreCase)
        foreach ($EventMatch in $EventMatches) {
            $EventUrlValue = ([string]$EventMatch.Groups['url'].Value).Trim()
            $EventTitleValue = ($EventMatch.Groups['title'].Value -replace '<[^>]+>', '').Trim()
            if (-not (Test-IsBlank $EventUrlValue) -and -not (Test-IsBlank $EventTitleValue) -and -not $EventTitleByUrl.ContainsKey($EventUrlValue)) {
                $EventTitleByUrl[$EventUrlValue] = $EventTitleValue
            }
        }
    }

    # Prefer the response's parsed Links collection, supplementing missing titles from raw HTML.
    if ($SchedulePage.Links) {
        foreach ($Lnk in $SchedulePage.Links) {
            if ($Lnk.href -like 'event/*') {
                $LnkUrl = [string]$Lnk.href
                $LnkTitle = [string]$Lnk.innerText

                if ((Test-IsBlank $LnkTitle) -and $Lnk.outerHTML) {
                    $LnkTitle = ([string]$Lnk.outerHTML -replace '<[^>]+>', '').Trim()
                }

                if ((Test-IsBlank $LnkTitle) -and $EventTitleByUrl.ContainsKey($LnkUrl)) {
                    $LnkTitle = [string]$EventTitleByUrl[$LnkUrl]
                }

                if ((Test-IsBlank $LnkTitle) -and $LnkUrl -match '^event\/[^\/]+\/(?<slug>[^\/?#]+)') {
                    $LnkTitle = [System.Uri]::UnescapeDataString($Matches['slug']) -replace '-', ' '
                }

                $EventPairs.Add([PSCustomObject]@{
                        Url   = $LnkUrl
                        Title = $LnkTitle
                    })
            }
        }
    }

    # Use raw HTML event anchors when the parsed Links collection yielded no event pairs.
    if ($EventPairs.Count -eq 0 -and $SchedulePage.Content) {
        foreach ($Entry in $EventTitleByUrl.GetEnumerator()) {
            $EventPairs.Add([PSCustomObject]@{
                    Url   = [string]$Entry.Key
                    Title = [string]$Entry.Value
                })
        }
    }

    # Deduplicate URLs in their collected order; the HTML-map fallback has no guaranteed source order.
    $Seen = @{}
    $UniquePairs = New-Object -TypeName System.Collections.Generic.List[object]
    foreach ($Pair in $EventPairs) {
        if (Test-IsBlank $Pair.Url) { continue }
        if (-not $Seen.ContainsKey($Pair.Url)) {
            $Seen[$Pair.Url] = $true
            $UniquePairs.Add($Pair)
        }
    }

    return $UniquePairs
}

<#
.SYNOPSIS
    Extracts session dates and times from Sched schedule HTML.

.DESCRIPTION
    Reads timing from each session's own schedule block without making another request.
    Keeps the times and optional time-zone labels as reported by Sched; it does not
    convert them to the computer's time zone.

.PARAMETER Html
    The HTML from the Sched schedule page.

.OUTPUTS
    System.Collections.Hashtable. Keys are relative event URLs. Each value has a Date
    in yyyy-MM-dd format and a Time with the start and optional end in HH:mm:ss format,
    followed by the Sched time-zone label if available. Sessions without a parseable
    date are omitted. If the date is parsed but the start time is not, Time is empty.
#>
function Get-SchedTimingByUrl {
    param([string]$Html)

    $TimingByUrl = @{}
    $Culture = [System.Globalization.CultureInfo]::InvariantCulture
    $Styles = [System.Globalization.DateTimeStyles]::None
    $DateFormats = [string[]]@('MMMM d, yyyy', 'MMM d, yyyy')
    $TimeFormats = [string[]]@('h:mmtt', 'h:mm:sstt', 'H:mm', 'H:mm:ss')
    $Clock = '\d{1,2}:\d{2}(?::\d{2})?(?:\s*[ap]m)?'
    $RangePattern = '(?i)^(?<Start>' + $Clock + ')(?:\s*[-\u2013\u2014]\s*(?<End>' + $Clock + '))?$'

    # A missing timing block must not inherit the next session's time.
    $Sections = [regex]::Split($Html, '(?i)<div\b[^>]*\sclass\s*=\s*["''][^"'']*\bsched-container-inner\b[^"'']*["''][^>]*>')
    for ($Index = 1; $Index -lt $Sections.Count; $Index++) {
        $Section = $Sections[$Index]
        $Link = [regex]::Match($Section, '(?i)<a\b[^>]*\shref\s*=\s*["''](?<Url>event/[^"''#?]+)["''][^>]*>')
        if (-not $Link.Success) { continue }

        $Details = $Section.Substring($Link.Index + $Link.Length)
        $Timing = [regex]::Match($Details, '(?is)<div\b[^>]*\sclass\s*=\s*["''][^"'']*\blist-single__date\b[^"'']*["''][^>]*>(?<Text>.*?)</div\s*>')
        if (-not $Timing.Success) {
            $Timing = [regex]::Match($Details, '(?is)<div\b[^>]*\sclass\s*=\s*["''][^"'']*\bsched-event-details-timeandplace\b[^"'']*["''][^>]*>(?<Text>.*?)(?:<br\b[^>]*>|</div\s*>)')
        }
        if (-not $Timing.Success) { continue }

        $TimingHtml = $Timing.Groups['Text'].Value
        $ZoneMatch = [regex]::Match($TimingHtml, '(?is)<span\b[^>]*\sclass\s*=\s*["''][^"'']*\btz\b[^"'']*["''][^>]*>(?<Zone>.*?)</span\s*>')
        $Zone = [System.Net.WebUtility]::HtmlDecode(($ZoneMatch.Groups['Zone'].Value -replace '<[^>]+>', '')).Trim()
        if ($ZoneMatch.Success) { $TimingHtml = $TimingHtml.Remove($ZoneMatch.Index, $ZoneMatch.Length) }
        $Text = ([System.Net.WebUtility]::HtmlDecode(($TimingHtml -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim()
        $Parts = [regex]::Match($Text, '^(?:[A-Za-z]+,?\s+)?(?<Date>[A-Za-z]+\s+\d{1,2},\s+\d{4})(?:\s+(?<Range>.*))?$')
        $Date = [datetime]::MinValue
        if (-not $Parts.Success -or -not [datetime]::TryParseExact($Parts.Groups['Date'].Value, $DateFormats, $Culture, $Styles, [ref]$Date)) { continue }

        $Time = ''
        $Times = [regex]::Match($Parts.Groups['Range'].Value, $RangePattern)
        $Start = [datetime]::MinValue
        $End = [datetime]::MinValue
        if ($Times.Success -and [datetime]::TryParseExact(($Times.Groups['Start'].Value -replace '\s+', ''), $TimeFormats, $Culture, $Styles, [ref]$Start)) {
            $Time = $Start.ToString('HH:mm:ss', $Culture)
            if ([datetime]::TryParseExact(($Times.Groups['End'].Value -replace '\s+', ''), $TimeFormats, $Culture, $Styles, [ref]$End)) {
                $Time += ' - ' + $End.ToString('HH:mm:ss', $Culture)
            }
            if ($Zone) { $Time += ' ' + $Zone }
        }

        $Url = $Link.Groups['Url'].Value
        if (-not $TimingByUrl.ContainsKey($Url) -or (-not $TimingByUrl[$Url].Time -and $Time)) {
            $TimingByUrl[$Url] = @{ Date = $Date.ToString('yyyy-MM-dd', $Culture); Time = $Time }
        }
    }

    return $TimingByUrl
}

# Read the main-window fields into a PSCredential without performing a sign-in request.
function Get-CurrentCredential {
    if ((Test-IsBlank $Script:TxtUser.Text) -or [System.String]::IsNullOrEmpty($Script:TxtPass.Text)) { return $null }
    $SecurePass = ConvertTo-SecureString -String $Script:TxtPass.Text -AsPlainText -Force
    return (New-Object -TypeName System.Management.Automation.PSCredential -ArgumentList $Script:TxtUser.Text.Trim(), $SecurePass)
}
# ==================================================
# ^^^^^ Helper Functions ^^^^^
# ==================================================

# ==================================================
# MARK: Credential Prompt
# ==================================================
<#
## Credential Prompt
### Purpose and Current Status
Retain the legacy modal credential dialog without changing its implementation. The current
application launch and Sign In button do not call `Show-CredentialPrompt`; authentication
now occurs from the username/password controls in the main window.
### Legacy Contract
If explicitly called, the dialog returns a PSCredential when its OK action is selected
with complete fields, or null when skipped/closed or fields are incomplete. It disposes
its own form before returning and does not itself authenticate or query conferences.
### Maintenance Note
The dialog's historical captions describe the older workflow. They are retained as
legacy UI text, not documentation of the current application startup behavior.
#>
# Retained legacy dialog: returns entered credentials or null; not invoked at startup.
function Show-CredentialPrompt {
    $Dlg = New-Object -TypeName System.Windows.Forms.Form
    $Dlg.Text = 'MMS Sched Sign-in'
    $Dlg.Size = New-Object -TypeName System.Drawing.Size -ArgumentList 430, 250
    $Dlg.StartPosition = 'CenterScreen'
    $Dlg.FormBorderStyle = 'FixedDialog'
    $Dlg.MaximizeBox = $false
    $Dlg.MinimizeBox = $false
    $Dlg.TopMost = $true
    $Dlg.Font = New-Object -TypeName System.Drawing.Font -ArgumentList 'Segoe UI', 9

    $LblInfo = New-Object -TypeName System.Windows.Forms.Label
    $LblInfo.Text = 'Enter your Sched credentials. The script will query current and upcoming MMS conferences and list the ones you can access. Choose Skip for public content only.'
    $LblInfo.Location = New-Object -TypeName System.Drawing.Point -ArgumentList 15, 12
    $LblInfo.Size = New-Object -TypeName System.Drawing.Size -ArgumentList 390, 50
    $Dlg.Controls.Add($LblInfo)

    $LblDlgUser = New-Object -TypeName System.Windows.Forms.Label
    $LblDlgUser.Text = 'Username:'
    $LblDlgUser.Location = New-Object -TypeName System.Drawing.Point -ArgumentList 15, 75
    $LblDlgUser.AutoSize = $true
    $Dlg.Controls.Add($LblDlgUser)

    $TxtDlgUser = New-Object -TypeName System.Windows.Forms.TextBox
    $TxtDlgUser.Location = New-Object -TypeName System.Drawing.Point -ArgumentList 95, 72
    $TxtDlgUser.Size = New-Object -TypeName System.Drawing.Size -ArgumentList 300, 24
    $Dlg.Controls.Add($TxtDlgUser)

    $LblDlgPass = New-Object -TypeName System.Windows.Forms.Label
    $LblDlgPass.Text = 'Password:'
    $LblDlgPass.Location = New-Object -TypeName System.Drawing.Point -ArgumentList 15, 110
    $LblDlgPass.AutoSize = $true
    $Dlg.Controls.Add($LblDlgPass)

    $TxtDlgPass = New-Object -TypeName System.Windows.Forms.TextBox
    $TxtDlgPass.Location = New-Object -TypeName System.Drawing.Point -ArgumentList 95, 107
    $TxtDlgPass.Size = New-Object -TypeName System.Drawing.Size -ArgumentList 300, 24
    $TxtDlgPass.UseSystemPasswordChar = $true
    $Dlg.Controls.Add($TxtDlgPass)

    $BtnDlgOk = New-Object -TypeName System.Windows.Forms.Button
    $BtnDlgOk.Text = 'Sign in and Query'
    $BtnDlgOk.Location = New-Object -TypeName System.Drawing.Point -ArgumentList 95, 150
    $BtnDlgOk.Size = New-Object -TypeName System.Drawing.Size -ArgumentList 140, 32
    $BtnDlgOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $Dlg.Controls.Add($BtnDlgOk)

    $BtnDlgSkip = New-Object -TypeName System.Windows.Forms.Button
    $BtnDlgSkip.Text = 'Skip (Public Only)'
    $BtnDlgSkip.Location = New-Object -TypeName System.Drawing.Point -ArgumentList 245, 150
    $BtnDlgSkip.Size = New-Object -TypeName System.Drawing.Size -ArgumentList 150, 32
    $BtnDlgSkip.DialogResult = [System.Windows.Forms.DialogResult]::Ignore
    $Dlg.Controls.Add($BtnDlgSkip)

    $Dlg.AcceptButton = $BtnDlgOk
    $Dlg.CancelButton = $BtnDlgSkip
    $Dlg.Add_Shown({ $TxtDlgUser.Focus() | Out-Null })

    $DlgResult = $Dlg.ShowDialog()
    $ReturnCred = $null
    if ($DlgResult -eq [System.Windows.Forms.DialogResult]::OK -and -not (Test-IsBlank $TxtDlgUser.Text) -and -not [System.String]::IsNullOrEmpty($TxtDlgPass.Text)) {
        $SecurePass = ConvertTo-SecureString -String $TxtDlgPass.Text -AsPlainText -Force
        $ReturnCred = New-Object -TypeName System.Management.Automation.PSCredential -ArgumentList $TxtDlgUser.Text.Trim(), $SecurePass
    }
    $Dlg.Dispose()
    return $ReturnCred
}
# ==================================================
# ^^^^^ Credential Prompt ^^^^^
# ==================================================

# ==================================================
# MARK: Authentication and Conference Query Functions
# ==================================================
<#
## Authentication and Conference Query Functions
### Purpose
Manage conference-specific HTTP sessions, access checks, schedule caches, and discovery scopes.
### Authentication and Schedule Loading
`Connect-SchedConference` returns Success/Mode/Message and stores successful HTTP sessions.
Known Private entries reject anonymous access. A rejected login on a non-private entry may
fall back to public mode; the Sign In handler accepts only Authenticated mode as verification.
`Get-ConferenceEvents` reads `/list/descriptions`, normalizes titles, omits configured
activity-title patterns, and caches session objects. `Test-ConferenceAccess` refreshes one
conference's HTTP/cache/session data and updates its access status and session count.
### Discovery and Query Modes
| Mode | Targets and State Handling |
| --- | --- |
| `SelectedOnly` | Query checked entries across years; retain other results; do not probe. |
| `DiscoverOnly` | Probe unknown year/suffix IDs and append valid entries; do not load sessions. |
| `PastOnly` | Probe older candidates and query older entries not yet queried; retain loaded results. |
| No switch | Reset loaded sessions/query statuses, probe, then query the year scope. |
The GUI uses SelectedOnly and DiscoverOnly; the remaining modes are retained function paths.
`Test-ConferenceExists` verifies the final response host with a 15-second probe timeout.
`Confirm-ConferenceSession` requires an active verified credential and a fresh Authenticated
connection for download access; cached sessions and public fallback are not sufficient.
### Failure and Cancellation
Access outcomes are stored per conference; request failures are logged. Discovery/query loops
observe cancellation between candidates/conferences and restore busy-state controls in finally.
#>
# Open a conference HTTP session and return its success, access mode, and diagnostic message.
# Supplied credentials trigger login; non-private sites may fall back to anonymous access.
function Connect-SchedConference {
    param(
        [Parameter(Mandatory = $true)][string]$ConfId,
        [Parameter(Mandatory = $true)][string]$Type,
        [System.Management.Automation.PSCredential]$Credential
    )

    $SchedBaseURL = 'https://mms' + $ConfId + '.sched.com'
    $SchedLoginURL = $SchedBaseURL + '/login'
    $LoginFormPattern = '<input[^>]+name=[''"]login[''"]'

    try {
        $WebSess = New-Object -TypeName Microsoft.PowerShell.Commands.WebRequestSession
        $Web = Invoke-SchedRequest -Uri $SchedLoginURL -WebSession $WebSess

        if (-not $Credential) {
            if ($Type -eq 'Private') {
                return [PSCustomObject]@{ Success = $false; Mode = 'Failed'; Message = 'Login required' }
            }
            $Script:Sessions[$ConfId] = $WebSess
            return [PSCustomObject]@{ Success = $true; Mode = 'Public'; Message = 'Anonymous session opened' }
        }

        $UserName = $Credential.UserName
        $Password = $Credential.GetNetworkCredential().Password

        # URL-encode the original script's Sched login fields and release temporary password text.
        $Body = 'landing_conf=' + [System.Uri]::EscapeDataString($SchedBaseURL) + '&username=' + [System.Uri]::EscapeDataString($UserName) + '&password=' + [System.Uri]::EscapeDataString($Password) + '&login='
        $Password = $null

        $Web = Invoke-SchedRequest -Uri $SchedLoginURL -WebSession $WebSess -Method 'POST' -Body $Body -Headers @{ Referer = $SchedLoginURL; Origin = $SchedBaseURL }
        $Body = $null

        # A returned login form indicates rejection; only non-private sites allow anonymous fallback.
        if ($Web.Content -match $LoginFormPattern) {
            if ($Type -ne 'Private') {
                $WebSess = New-Object -TypeName Microsoft.PowerShell.Commands.WebRequestSession
                $Web = Invoke-SchedRequest -Uri $SchedLoginURL -WebSession $WebSess
                $Script:Sessions[$ConfId] = $WebSess
                return [PSCustomObject]@{ Success = $true; Mode = 'Public'; Message = 'Login not accepted, using anonymous session' }
            }
            return [PSCustomObject]@{ Success = $false; Mode = 'Failed'; Message = 'Login failed / no access' }
        }

        $Script:Sessions[$ConfId] = $WebSess
        return [PSCustomObject]@{ Success = $true; Mode = 'Authenticated'; Message = 'Authenticated' }
    }
    catch {
        $Err = $_
        return [PSCustomObject]@{ Success = $false; Mode = 'Failed'; Message = 'Unavailable: ' + $Err.Exception.Message }
    }
}

# Return cached schedule objects unless Refresh is requested; otherwise use the existing HTTP session.
function Get-ConferenceEvents {
    param(
        [Parameter(Mandatory = $true)][string]$ConfId,
        [switch]$Refresh
    )

    if (-not $Refresh -and $Script:EventCache.ContainsKey($ConfId)) { return @($Script:EventCache[$ConfId]) }

    $SchedBaseURL = 'https://mms' + $ConfId + '.sched.com'
    $WebSess = $Script:Sessions[$ConfId]

    $Sched = Invoke-SchedRequest -Uri ($SchedBaseURL + '/list/descriptions') -WebSession $WebSess

    $EventList = New-Object -TypeName System.Collections.Generic.List[object]
    $Pairs = Get-EventLinkPairs -SchedulePage $Sched
    $TimingByUrl = Get-SchedTimingByUrl -Html $Sched.Content

    foreach ($Pair in $Pairs) {
        $EventTitle = [string]$Pair.Title
        $EventUrl = [string]$Pair.Url
        if (Test-IsBlank $EventUrl) { continue }
        if (Test-IsBlank $EventTitle) { $EventTitle = $EventUrl }

        # Remove trailing capacity labels so schedule availability text does not become part of the title.
        $EventTitle = $EventTitle -replace '\s*(FULL|LIMITED|SOLD OUT|WAITLIST|FILLING)\s*$', ''
        $EventTitle = $EventTitle.Trim()

        # Omit configured social/activity title patterns intended to exclude non-content sessions.
        if ($EventTitle -match '^Fishing with' -or $EventTitle -match '^Career Connections' -or
            $EventTitle -match '^Great Big Game Show' -or $EventTitle -match 'Escape Game') { continue }

        $Timing = $TimingByUrl[$EventUrl]
        $EventList.Add([PSCustomObject]@{
                ConfId  = $ConfId
                Title   = $EventTitle
                Url     = $EventUrl
                Date    = [string]$Timing.Date
                Time    = [string]$Timing.Time
                Checked = $false
            })
    }

    $Script:EventCache[$ConfId] = $EventList.ToArray()
    return @($Script:EventCache[$ConfId])
}

# Refresh one conference's connection, schedule, Access, and SessionCount without resetting other entries.
function Test-ConferenceAccess {
    param(
        [Parameter(Mandatory = $true)][object]$Conf,
        [System.Management.Automation.PSCredential]$Credential
    )

    $Conf.Access = 'Checking...'
    $Conf.SessionCount = 0
    $Conf.Queried = $true

    # Replace this conference's loaded sessions, including their old session checkbox states.
    for ($SessIndex = $Script:SessionList.Count - 1; $SessIndex -ge 0; $SessIndex--) {
        if ($Script:SessionList[$SessIndex].ConfId -eq $Conf.Id) { $Script:SessionList.RemoveAt($SessIndex) }
    }

    $Script:Sessions.Remove($Conf.Id)
    $Script:EventCache.Remove($Conf.Id)

    $Connect = Connect-SchedConference -ConfId $Conf.Id -Type $Conf.Type -Credential $Credential
    if (Test-CancellationRequested) { $Conf.Access = 'Cancelled'; return }
    if (-not $Connect.Success) {
        $Conf.Access = $Connect.Message
        Write-Log -Message ($Conf.Id + ': ' + $Connect.Message) -Level 'WARN'
        return
    }

    try {
        $Events = @(Get-ConferenceEvents -ConfId $Conf.Id -Refresh)
        $Conf.SessionCount = $Events.Count
        if ($Events.Count -gt 0) {
            if ($Connect.Mode -eq 'Authenticated') { $Conf.Access = 'Yes (Logged in)' } else { $Conf.Access = 'Yes (Public)' }
            foreach ($EventItem in $Events) { $Script:SessionList.Add($EventItem) }
        }
        else {
            $Conf.Access = 'No sessions found'
        }
        Write-Log -Message ('{0}: {1} - {2} session(s)' -f $Conf.Id, $Conf.Access, $Events.Count)
        $MissingTiming = @($Events | Where-Object { -not $_.Date -or -not $_.Time }).Count
        if ($MissingTiming -gt 0) {
            Write-Log -Level 'WARN' -Message ('{0}: no recognized date or start time for {1} of {2} session(s).' -f $Conf.Id, $MissingTiming, $Events.Count)
        }
    }
    catch {
        $Err = $_
        if (Test-CancellationRequested) { $Conf.Access = 'Cancelled'; return }
        $Conf.Access = 'Unable to read schedule'
        Write-Log -Message ($Conf.Id + ': unable to retrieve session list - ' + $Err.Exception.Message) -Level 'WARN'
    }
}

# Accept a discovery candidate only when the final response host matches mms<ConfId>.sched.com.
function Test-ConferenceExists {
    param([Parameter(Mandatory = $true)][string]$ConfId)

    $ExpectedHost = 'mms' + $ConfId + '.sched.com'
    $Url = 'https://' + $ExpectedHost + '/list/descriptions'
    try {
        $Resp = Invoke-CancellableWebRequest -RequestParameters @{ Uri = $Url; UseBasicParsing = $true; TimeoutSec = 15; ErrorAction = 'Stop' }
        $FinalHost = ''
        if ($Resp.BaseResponse.ResponseUri) { $FinalHost = [string]$Resp.BaseResponse.ResponseUri.Host }
        elseif ($Resp.BaseResponse.RequestMessage.RequestUri) { $FinalHost = [string]$Resp.BaseResponse.RequestMessage.RequestUri.Host }
        return ($FinalHost -ieq $ExpectedHost)
    }
    catch {
        return $false
    }
}

# Probe unknown year/suffix candidates within the supplied range and append matching Sched sites.
function Find-NewConferences {
    param(
        [Parameter(Mandatory = $true)][int]$StartYear,
        [Parameter(Mandatory = $true)][int]$EndYear
    )

    for ($Year = $StartYear; $Year -le $EndYear; $Year++) {
        foreach ($Suffix in $Script:ProbeSuffixes) {
            if (Test-CancellationRequested) { return }
            $ProbeId = [string]$Year + $Suffix
            if (Get-ConferenceInfo -ConfId $ProbeId) { continue }

            Set-Status -Text ('Probing Sched for conference ID ' + $ProbeId + ' ...')
            if (Test-ConferenceExists -ConfId $ProbeId) {
                $Script:ConferenceCatalog.Add((New-ConferenceEntry -Id $ProbeId -Name ('MMS ' + $ProbeId + ' (discovered)') -Type 'Discovered'))
                Write-Log -Message ('Discovered conference ID: ' + $ProbeId)
            }
        }
    }
}

# Coordinate query/discovery scopes; the GUI invokes one mode switch at a time.
#   SelectedOnly: refresh checked conferences across years without probing or clearing other results.
#   DiscoverOnly: append discovered IDs without querying sessions or resetting existing results.
#   PastOnly: probe past years and query past entries not already queried, retaining loaded results.
#   Default: reset query results, probe IDs, and query all years or current/future according to Show past years.
function Invoke-ConferenceDiscovery {
    param([switch]$PastOnly, [switch]$SelectedOnly, [switch]$DiscoverOnly)

    if ($Script:IsBusy -or ($Script:Form -and ($Script:Form.IsDisposed -or $Script:Form.ShutdownRequested))) { return }

    Sync-ConferenceChecks
    $SelectedConferences = @($Script:ConferenceCatalog | Where-Object { $_.Checked })
    if ($SelectedOnly -and $SelectedConferences.Count -eq 0) {
        Set-Status -Text 'No conferences selected.'
        return
    }
    $Script:CancelRequested = $false
    $CurrentYear = (Get-Date).Year
    $IncludePast = [bool]$Script:ChkPast.Checked
    Set-UiBusy -Busy $true

    if (-not $PastOnly -and -not $SelectedOnly -and -not $DiscoverOnly) {
        # Only the retained no-switch path resets loaded sessions and catalog query statuses.
        $Script:SessionList.Clear()
        foreach ($Conf in $Script:ConferenceCatalog) {
            $Conf.Queried = $false
            $Conf.Access = 'Not queried'
            $Conf.SessionCount = 0
        }
        Update-ConferenceListView
        Update-SessionListView
    }

    try {
        if ($SelectedOnly) { $ScopeText = 'selected conferences' }
        elseif ($PastOnly) { $ScopeText = 'past years' }
        elseif ($IncludePast) { $ScopeText = 'all years' }
        else { $ScopeText = ('{0} and later' -f $CurrentYear) }

        if ($Script:Credential) { Write-Log -Message ('Querying MMS conferences (' + $ScopeText + ') as ' + $Script:Credential.UserName + ' ...') }
        else { Write-Log -Message ('Querying MMS conferences (' + $ScopeText + ', public content only) ...') }

        # Selected queries never probe; other modes discover unknown IDs in their configured year scope.
        if (-not $SelectedOnly) {
            if ($PastOnly) { Find-NewConferences -StartYear $Script:ProbeStartYear -EndYear ($CurrentYear - 1) }
            elseif ($IncludePast) { Find-NewConferences -StartYear $Script:ProbeStartYear -EndYear ($CurrentYear + 1) }
            else { Find-NewConferences -StartYear $CurrentYear -EndYear ($CurrentYear + 1) }
        }

        if (Test-CancellationRequested) { Set-Status -Text 'Conference query cancelled.'; return }
        if ($DiscoverOnly) {
            Update-ConferenceListView
            Set-Status -Text 'Conference discovery complete.'
            return
        }

        # Build targets from checked entries, unqueried past entries, or the retained default year scope.
        $Targets = New-Object -TypeName System.Collections.Generic.List[object]
        foreach ($Conf in $Script:ConferenceCatalog) {
            $IsPast = Test-IsPastConference -Conf $Conf
            if ($SelectedOnly) {
                if ($SelectedConferences -contains $Conf) { $Targets.Add($Conf) }
            }
            elseif ($PastOnly) {
                if ($IsPast -and -not $Conf.Queried) { $Targets.Add($Conf) }
            }
            elseif ($IncludePast -or -not $IsPast) {
                $Targets.Add($Conf)
            }
        }

        $Total = $Targets.Count
        $Script:PbMain.Minimum = 0
        $Script:PbMain.Maximum = [System.Math]::Max($Total, 1)
        $Script:PbMain.Value = 0

        for ($Index = 0; $Index -lt $Total; $Index++) {
            if ($Script:CancelRequested) { Write-Log -Message 'Query cancelled by user.' -Level 'WARN'; break }
            $Conf = $Targets[$Index]
            Set-Status -Text ('Checking {0} of {1}: {2} ({3})' -f ($Index + 1), $Total, $Conf.Name, $Conf.Id)
            Test-ConferenceAccess -Conf $Conf -Credential $Script:Credential
            if (Test-CancellationRequested) { Set-Status -Text 'Conference query cancelled.'; return }
            Update-ConferenceListView
            $Script:PbMain.Value = $Index + 1
        }

        $Accessible = @($Script:ConferenceCatalog | Where-Object { $_.Access -like 'Yes*' -and -not (Test-IsHiddenConference -Conf $_) }).Count
        Update-ConferenceListView
        Update-SessionListView
        $StatusText = 'Query complete ({0}). You can access {1} conference(s) with {2} loaded session(s).' -f $ScopeText, $Accessible, $Script:SessionList.Count
        if (-not $IncludePast -and -not $SelectedOnly) { $StatusText += ' Check "Show past years" to display older conferences.' }
        Set-Status -Text $StatusText
        Write-Log -Message ('Query complete ({0}). Conferences queried: {1}. Accessible: {2}. Sessions loaded: {3}' -f $ScopeText, $Total, $Accessible, $Script:SessionList.Count)
    }
    catch {
        $Err = $_
        Write-Log -Message ('Query error: ' + $Err.Exception.Message) -Level 'ERROR'
    }
    finally {
        Set-UiBusy -Busy $false
    }
}

# Verify authenticated conference access before downloading; cached anonymous sessions are insufficient.
function Confirm-ConferenceSession {
    param([Parameter(Mandatory = $true)][string]$ConfId)

    if (-not $Script:Credential) {
        Set-Status -Text 'Sign in before downloading conference files.'
        Write-Log -Message ('Download blocked for ' + $ConfId + ': sign-in required.') -Level 'WARN'
        return $false
    }

    $Conf = Get-ConferenceInfo -ConfId $ConfId
    $ConfType = 'Discovered'
    if ($Conf) { $ConfType = $Conf.Type }

    $Script:Sessions.Remove($ConfId)
    Write-Log -Message ('Verifying authenticated download access for ' + $ConfId + ' ...')
    $Connect = Connect-SchedConference -ConfId $ConfId -Type $ConfType -Credential $Script:Credential
    if (-not $Connect.Success -or $Connect.Mode -ne 'Authenticated') {
        $Script:Sessions.Remove($ConfId)
        Set-Status -Text ('Download blocked for ' + $ConfId + ': sign-in/access not verified.')
        Write-Log -Message ('Download blocked for https://mms' + $ConfId + '.sched.com: ' + $Connect.Message) -Level 'WARN'
        return $false
    }
    return $true
}
# ==================================================
# ^^^^^ Authentication and Conference Query Functions ^^^^^
# ==================================================

# ==================================================
# MARK: Download Functions
# ==================================================
<#
## Download Functions
### Purpose
Download Sched-hosted attachments and optional session metadata, then summarize the job.
### File and Folder Handling
`Save-SessionFile` returns Downloaded, Updated, Skipped, Failed, or Cancelled. Existing
files are skipped by default. Optional hash comparison downloads to a temporary file,
replaces differing content, and removes matching/failed temporary copies. Failed new
downloads are removed.
`Save-ConferenceSession` builds `<DownloadLocation>\mms<Id>\<SanitizedSessionTitle>`,
retrieves the event page, optionally writes Session Info.txt, and deduplicates hosted links.
File names are decoded/sanitized; long output paths are shortened toward 255 characters
while retaining the extension. This is inherited path handling, not a general long-path solution.
### Job Lifecycle and Reporting
`Start-SessionDownload` reads the GUI options, resets the current job's result list,
ensures each conference has an HTTP session, and advances progress per session.
Before any session content is written, authenticate each distinct target conference once.
If any conference fails that preflight, stop the entire job without writing session metadata
or attachments. The shared job entry point also rejects attempts without completed Sign In.
Outcomes include file statuses, session-page/login failures, and sessions without files.
The finally block logs a summary and restores operation controls. It starts a result
export only when the job is not cancelled and has result records.
### Cancellation and Scope
Cancellation is checked between sessions/files and while HTTP requests are pending.
Partial new downloads and hash-check temporary files are removed; completed files remain.
Shutdown avoids further UI updates.
Only discovered hosted-file URLs are downloaded. Writing metadata and discovering attachments
depend on Sched HTML structure, and metadata generation can occur even when no files exist.
#>
# Download or compare one hosted file; clean up incomplete output on failure or cancellation.
function Save-SessionFile {
    param(
        [Parameter(Mandatory = $true)][string]$DownloadUrl,
        [Parameter(Mandatory = $true)][string]$OutputFilePath,
        [Parameter(Mandatory = $true)]$WebSession,
        [bool]$ReDownloadIfHashIsDifferent = $false
    )

    if (Test-CancellationRequested) { return 'Cancelled' }
    $FileLabel = Split-Path -Path $OutputFilePath -Leaf

    if ((Test-Path -LiteralPath $OutputFilePath) -eq $false) {
        Write-Log -Message ('DOWNLOADING: ' + $FileLabel)
        try {
            Invoke-SchedRequest -Uri $DownloadUrl -WebSession $WebSession -OutFile $OutputFilePath | Out-Null
            Unblock-File -LiteralPath $OutputFilePath -ErrorAction SilentlyContinue
            return 'Downloaded'
        }
        catch {
            if (Test-Path -LiteralPath $OutputFilePath) { Remove-Item -LiteralPath $OutputFilePath -Force -ErrorAction SilentlyContinue }
            if (Test-CancellationRequested) { return 'Cancelled' }
            Write-Log -Message ('FAILED: ' + $FileLabel) -Level 'ERROR'
            return 'Failed'
        }
    }

    if ($ReDownloadIfHashIsDifferent) {
        Write-Log -Message ('DOWNLOADING: ' + $FileLabel + ' (hash check)')
        $OldHash = (Get-FileHash -LiteralPath $OutputFilePath).Hash
        $TempPath = Join-Path -Path ([System.IO.Path]::GetDirectoryName($OutputFilePath)) -ChildPath ([System.IO.Path]::GetRandomFileName())
        try {
            Invoke-SchedRequest -Uri $DownloadUrl -WebSession $WebSession -OutFile $TempPath | Out-Null
            Unblock-File -LiteralPath $TempPath -ErrorAction SilentlyContinue
            $NewHash = (Get-FileHash -LiteralPath $TempPath).Hash
            if ($NewHash -ne $OldHash) {
                Move-Item -LiteralPath $TempPath -Destination $OutputFilePath -Force -ErrorAction Stop
                return 'Updated'
            }
            Write-Log -Message ('SKIPPING: ' + $FileLabel)
            Remove-Item -LiteralPath $TempPath -Force
            return 'Skipped'
        }
        catch {
            if (Test-Path -LiteralPath $TempPath) { Remove-Item -LiteralPath $TempPath -Force -ErrorAction SilentlyContinue }
            if (Test-CancellationRequested) { return 'Cancelled' }
            Write-Log -Message ('FAILED: ' + $FileLabel) -Level 'ERROR'
            return 'Failed'
        }
    }

    Write-Log -Message ('SKIPPING: ' + $FileLabel)
    return 'Skipped'
}

# Download a session's hosted attachments and optionally write its description/speaker metadata.
function Save-ConferenceSession {
    param(
        [Parameter(Mandatory = $true)][string]$ConfId,
        [Parameter(Mandatory = $true)][object]$EventItem,
        [Parameter(Mandatory = $true)][string]$DownloadLocation,
        [bool]$ExcludeSessionDetails = $false,
        [bool]$ReDownloadIfHashIsDifferent = $false
    )

    if (Test-CancellationRequested) { return }
    $WebSess = $Script:Sessions[$ConfId]
    $SchedBaseURL = 'https://mms' + $ConfId + '.sched.com'
    $SessionDownloadPath = Join-Path -Path $DownloadLocation -ChildPath ('mms' + $ConfId)

    $EventTitle = [string]$EventItem.Title
    $EventUrl = [string]$EventItem.Url

    # Seed the metadata text and sanitize the title used for this session's destination folder.
    $SessionInfoText = 'Session Title: ' + "`r`n" + $EventTitle + "`r`n`r`n"
    $DownloadTitle = $EventTitle -replace '[^A-Za-z0-9-_. ]', ''
    $DownloadTitle = $DownloadTitle.Trim()
    $DownloadTitle = $DownloadTitle -replace '\W+', '_'
    if (Test-IsBlank $DownloadTitle) {
        $DownloadTitle = [System.Uri]::UnescapeDataString($EventUrl) -replace '\W+', '_'
    }

    # Nest the sanitized session folder under the conference's mms<Id> folder.
    $DownloadPath = $SessionDownloadPath + '\' + $DownloadTitle

    # Read the individual event page containing metadata and hosted attachment links.
    $SessionPage = $null
    try {
        $SessionPage = Invoke-SchedRequest -Uri ($SchedBaseURL + '/' + $EventUrl) -WebSession $WebSess
    }
    catch {
        $SessionPage = $null
    }

    if (Test-CancellationRequested) { return }
    if (-not $SessionPage) {
        Write-Log -Message ('FAILED: ' + $EventTitle) -Level 'ERROR'
        Add-DownloadResult -ConfId $ConfId -SessionTitle $EventTitle -FileName '' -Status 'Failed (session page)' -Path ''
        return
    }

    $SessionLinkInfo = $SessionPage.Content.Replace("`r", '').Replace("`n", '')

    # Extract supported description/speaker blocks and write Session Info.txt unless excluded.
    if (-not $ExcludeSessionDetails) {
        $DescriptionPattern = '<div class="tip-description">(?<description>.*?)(<div class="tip-roles">|<div class="sched-event-details-timeandplace">)'
        $DescriptionMatches = [System.Text.RegularExpressions.Regex]::Matches($SessionLinkInfo, $DescriptionPattern, $Script:RegexIgnoreCase)
        if ($DescriptionMatches.Count -gt 0) {
            $SessionInfoText += (Invoke-BasicHTMLParser -Html $DescriptionMatches[0].Groups['description'].Value -SchedBaseURL $SchedBaseURL) + "`r`n`r`n"
        }

        $RolesPattern = '<div class="tip-roles">(?<roles>.*?)<div class="sched-file">|<div class="sched-event-details-timeandplace">'
        $RolesMatches = [System.Text.RegularExpressions.Regex]::Matches($SessionLinkInfo, $RolesPattern, $Script:RegexIgnoreCase)
        if ($RolesMatches.Count -gt 0) {
            $SessionInfoText += (Invoke-BasicHTMLParser -Html $RolesMatches[0].Groups['roles'].Value -SchedBaseURL $SchedBaseURL) + "`r`n`r`n"
        }

        [void][System.IO.Directory]::CreateDirectory($DownloadPath)
        Out-File -LiteralPath ($DownloadPath + '\Session Info.txt') -InputObject $SessionInfoText -Force -Encoding UTF8 -ErrorAction Stop
    }

    # Collect hosted-file links from parsed anchors, deduplicating by their href values.
    $Downloads = New-Object -TypeName System.Collections.Generic.List[object]
    $SeenHrefs = @{}
    if ($SessionPage.Links) {
        foreach ($Lnk in $SessionPage.Links) {
            $Href = [string]$Lnk.href
            if ($Href -like '*hosted-files*') {
                if (-not $SeenHrefs.ContainsKey($Href)) {
                    $SeenHrefs[$Href] = $true
                    $Downloads.Add([PSCustomObject]@{ href = $Href })
                }
            }
        }
    }

    # Fall back to raw HTML hosted-file URL extraction when parsed anchors found no downloads.
    if ($Downloads.Count -eq 0 -and $SessionPage.Content) {
        $HostedFilesRegex = 'href="((?:https?:)?//hosted-files\.sched\.co/[^"]+)"'
        $HostedMatches = [System.Text.RegularExpressions.Regex]::Matches($SessionPage.Content, $HostedFilesRegex, $Script:RegexIgnoreCase)
        foreach ($HostedMatch in $HostedMatches) {
            $HostedUrl = $HostedMatch.Groups[1].Value
            if (-not $SeenHrefs.ContainsKey($HostedUrl)) {
                $SeenHrefs[$HostedUrl] = $true
                $Downloads.Add([PSCustomObject]@{ href = $HostedUrl })
            }
        }
    }

    if ($Downloads.Count -eq 0) {
        Write-Log -Message ('No files found for: ' + $EventTitle)
        Add-DownloadResult -ConfId $ConfId -SessionTitle $EventTitle -FileName '' -Status 'No files' -Path ''
        return
    }

    foreach ($Download in $Downloads) {
        if (Test-CancellationRequested) { return }

        $DownloadUrl = [string]$Download.href
        if ($DownloadUrl -like '//hosted-files.sched.co/*') {
            $DownloadUrl = 'https:' + $DownloadUrl
        }
        elseif ($DownloadUrl -notmatch '^https?://') {
            $DownloadUrl = $SchedBaseURL + '/' + $DownloadUrl
        }

        $FileName = [System.IO.Path]::GetFileName(([uri]$DownloadUrl).AbsolutePath)
        # Decode URL-encoded filename text, such as %20 for a space.
        $FileName = [System.Uri]::UnescapeDataString($FileName)
        # Keep the inherited filename-safe character set before constructing the output path.
        $FileName = ($FileName -replace '[^A-Za-z0-9\.\-_+ ]', '').Trim().TrimEnd('.')
        if (-not $FileName) { throw 'A hosted attachment did not have a usable Windows filename.' }

        $OutputFilePath = $DownloadPath + '\' + $FileName

        # Shorten paths at or above 255 characters while preserving the file extension.
        $OutputFilePathLen = $OutputFilePath.Length
        if ($OutputFilePathLen -ge 255) {
            $FileExt = [System.IO.Path]::GetExtension($FileName)
            $StemLength = 254 - $DownloadPath.Length - $FileExt.Length
            if ($StemLength -lt 1) { throw ('The download folder path is too long: ' + $DownloadPath) }
            $Stem = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
            $Stem = $Stem.Substring(0, [Math]::Min($Stem.Length, $StemLength)).TrimEnd(' ', '.')
            if (-not $Stem) { throw ('The shortened attachment name is empty in: ' + $DownloadPath) }
            $FileName = $Stem + $FileExt
            $OutputFilePath = $DownloadPath + '\' + $FileName
        }

        [void][System.IO.Directory]::CreateDirectory($DownloadPath)

        $FileStatus = Save-SessionFile -DownloadUrl $DownloadUrl -OutputFilePath $OutputFilePath -WebSession $WebSess -ReDownloadIfHashIsDifferent $ReDownloadIfHashIsDifferent
        if (Test-CancellationRequested) { return }
        Add-DownloadResult -ConfId $ConfId -SessionTitle $EventTitle -FileName $FileName -Status $FileStatus -Path $OutputFilePath
    }
}

# Run the supplied session targets with current GUI options, progress, cancellation, and final export.
function Start-SessionDownload {
    param([Parameter(Mandatory = $true)][object[]]$Targets)

    if ($Script:IsBusy -or ($Script:Form -and ($Script:Form.IsDisposed -or $Script:Form.ShutdownRequested))) { return }
    if (-not $Script:Credential) {
        Set-Status -Text 'Sign in before downloading conference files.'
        Write-Log -Message 'Download blocked: complete Sign In before starting a download.' -Level 'WARN'
        return
    }

    $DownloadLocation = $Script:TxtLocation.Text.Trim()
    if (Test-IsBlank $DownloadLocation) { $DownloadLocation = $Script:DefaultDownloadLocation }
    $ExcludeDetails = [bool]$Script:ChkExclude.Checked
    $ReDownload = [bool]$Script:ChkRehash.Checked

    $Script:CancelRequested = $false
    $Script:Results.Clear()
    Set-UiBusy -Busy $true

    $Script:PbMain.Minimum = 0
    $Script:PbMain.Maximum = [System.Math]::Max($Targets.Count, 1)
    $Script:PbMain.Value = 0

    Write-Log -Message ('Base download folder is ' + $DownloadLocation)
    Write-Log -Message ('Starting download of ' + $Targets.Count + ' session(s).')

    $DownloadAccess = @{}
    $PreflightStatus = $null
    try {
        foreach ($Target in $Targets) {
            if (Test-CancellationRequested) {
                $PreflightStatus = 'Download cancelled during access verification. No conference files were written.'
                return
            }
            if ($DownloadAccess.ContainsKey($Target.ConfId)) { continue }
            Set-Status -Text ('Verifying download access: ' + $Target.ConfId)
            if (-not (Confirm-ConferenceSession -ConfId $Target.ConfId)) {
                if (Test-CancellationRequested) { $PreflightStatus = 'Download cancelled during access verification. No conference files were written.' }
                else { $PreflightStatus = 'Download blocked for ' + $Target.ConfId + ': authenticated access required. No conference files were written.' }
                return
            }
            $DownloadAccess[$Target.ConfId] = $true
        }

        for ($Index = 0; $Index -lt $Targets.Count; $Index++) {
            if ($Script:CancelRequested) { Write-Log -Message 'Download cancelled by user.' -Level 'WARN'; break }

            $Target = $Targets[$Index]
            Set-Status -Text ('Session {0} of {1}: [{2}] {3}' -f ($Index + 1), $Targets.Count, $Target.ConfId, $Target.Title)

            if (-not $DownloadAccess.ContainsKey($Target.ConfId)) {
                Add-DownloadResult -ConfId $Target.ConfId -SessionTitle $Target.Title -FileName '' -Status 'Failed (login)' -Path ''
                $Script:PbMain.Value = $Index + 1
                continue
            }

            try {
                Save-ConferenceSession -ConfId $Target.ConfId -EventItem $Target -DownloadLocation $DownloadLocation -ExcludeSessionDetails $ExcludeDetails -ReDownloadIfHashIsDifferent $ReDownload
            }
            catch {
                if (Test-CancellationRequested) { break }
                Add-DownloadResult -ConfId $Target.ConfId -SessionTitle $Target.Title -FileName '' -Status 'Failed (session files)' -Path ''
                Write-Log -Level 'ERROR' -Message ('Failed to save session "{0}": {1}' -f $Target.Title, $_.Exception.Message)
            }
            if (Test-CancellationRequested) { break }
            $Script:PbMain.Value = $Index + 1
            Update-UiEvents
        }
    }
    catch {
        $Err = $_
        $PreflightStatus = 'Download stopped unexpectedly: ' + $Err.Exception.Message
        Write-Log -Message ('Unexpected error: ' + $Err.Exception.Message) -Level 'ERROR'
    }
    finally {
        $Downloaded = @($Script:Results | Where-Object { $_.Status -eq 'Downloaded' }).Count
        $Updated = @($Script:Results | Where-Object { $_.Status -eq 'Updated' }).Count
        $Skipped = @($Script:Results | Where-Object { $_.Status -eq 'Skipped' }).Count
        $Failed = @($Script:Results | Where-Object { $_.Status -like 'Failed*' }).Count
        $NoFiles = @($Script:Results | Where-Object { $_.Status -eq 'No files' }).Count
        $Summary = 'Finished. Downloaded: {0} | Updated: {1} | Skipped: {2} | Failed: {3} | Sessions without files: {4}' -f $Downloaded, $Updated, $Skipped, $Failed, $NoFiles
        if (Test-CancellationRequested) { $Summary = 'Download cancelled. Completed files were kept; partial downloads were removed.' }
        if ($PreflightStatus) { $Summary = $PreflightStatus }
        Write-Log -Message $Summary
        Set-Status -Text $Summary
        try {
            if (-not (Test-CancellationRequested)) { Export-DownloadResults }
        }
        catch {
            Write-Log -Message ('Result export failed after downloads completed: ' + $_.Exception.Message) -Level 'ERROR'
        }
        finally {
            Set-UiBusy -Busy $false
        }
    }
}
# ==================================================
# ^^^^^ Download Functions ^^^^^
# ==================================================

# ==================================================
# MARK: Export Functions
# ==================================================
<#
## Export Functions
### Purpose
Persist the current download job's result records as a timestamped report under OutputRoot.
### Report Schema and Naming
Reports contain Timestamp, Conference, Session, File, Status, and Path. Their filename
starts with `yyyy-MM-dd_HHmm-MMS-Download-Results`, followed by `.xlsx` or `.csv`.
Snapshot the generic result list with ToArray() to avoid PowerShell array-binder errors;
the same snapshot implementation works in Windows PowerShell 5.1 and PowerShell 7.
### Preferred Export and Fallback
When ImportExcel is available, import it and export the Results worksheet with automatic
column sizing, a frozen header row, and the currently configured Light21 table style.
If the module is absent or Excel export throws, automatically attempt UTF-8 CSV export.
CSV/export errors are logged; no report is attempted when the result collection is empty.
### Destination
Reports always use `OutputRoot`, not the GUI's session-content download folder.
#>
# Export a nonempty result collection to Excel when possible, otherwise fall back to CSV.
function Export-DownloadResults {
    if ($Script:Results.Count -eq 0 -or (Test-CancellationRequested)) { return }

    $Stamp = Get-Date -Format 'yyyy-MM-dd_HHmm'
    $BaseName = $Stamp + '-MMS-Download-Results'
    $Data = $Script:Results.ToArray()
    $Exported = $false

    if (Get-Module -ListAvailable -Name ImportExcel) {
        try {
            Import-Module -Name ImportExcel -ErrorAction Stop
            $XlsxPath = Join-Path -Path $Script:OutputRoot -ChildPath ($BaseName + '.xlsx')
            $Data | Export-Excel -Path $XlsxPath -WorksheetName 'Results' -TableStyle Light21 -AutoSize -FreezeTopRow -ErrorAction Stop
            Write-Log -Message ('Results exported to ' + $XlsxPath)
            $Exported = $true
        }
        catch {
            $Err = $_
            Write-Log -Message ('Export-Excel failed (' + $Err.Exception.Message + '). Falling back to CSV.') -Level 'WARN'
        }
    }

    if (-not $Exported) {
        try {
            $CsvPath = Join-Path -Path $Script:OutputRoot -ChildPath ($BaseName + '.csv')
            $Data | Export-Csv -Path $CsvPath -NoTypeInformation -Encoding UTF8
            Write-Log -Message ('Results exported to ' + $CsvPath)
        }
        catch {
            $Err = $_
            Write-Log -Message ('CSV export failed: ' + $Err.Exception.Message) -Level 'ERROR'
        }
    }
}
# ==================================================
# ^^^^^ Export Functions ^^^^^
# ==================================================

# ==================================================
# MARK: GUI Theme
# ==================================================
# Skill-GUI default Maroon palette: neutral charcoal surfaces, with dark red reserved for
# primary actions, checked boxes, and the shaded hover on standard buttons.
$Script:GuiTheme = @{
    Canvas      = [System.Drawing.ColorTranslator]::FromHtml('#1E1E1E')
    Rail        = [System.Drawing.ColorTranslator]::FromHtml('#252526')
    Card        = [System.Drawing.ColorTranslator]::FromHtml('#2B2B2B')
    Well        = [System.Drawing.ColorTranslator]::FromHtml('#1A1A1A')
    Border      = [System.Drawing.ColorTranslator]::FromHtml('#7A7A7A')
    Divider     = [System.Drawing.ColorTranslator]::FromHtml('#4A4A4A')
    Header      = [System.Drawing.ColorTranslator]::FromHtml('#2D2D30')
    Text        = [System.Drawing.ColorTranslator]::FromHtml('#F2F2F2')
    Muted       = [System.Drawing.ColorTranslator]::FromHtml('#BDBDBD')
    Accent      = [System.Drawing.ColorTranslator]::FromHtml('#FF7A7A')
    Button      = [System.Drawing.ColorTranslator]::FromHtml('#333333')
    Hover       = [System.Drawing.ColorTranslator]::FromHtml('#6E1E1E')
    Pressed     = [System.Drawing.ColorTranslator]::FromHtml('#4A2222')
    Primary     = [System.Drawing.ColorTranslator]::FromHtml('#9B1C1C')
    PrimaryOver = [System.Drawing.ColorTranslator]::FromHtml('#A32E2E')
    PrimaryDown = [System.Drawing.ColorTranslator]::FromHtml('#851818')
    SignedIn    = [System.Drawing.ColorTranslator]::FromHtml('#50C878')
    SignedOver  = [System.Drawing.ColorTranslator]::FromHtml('#43B86C')
    SignedDown  = [System.Drawing.ColorTranslator]::FromHtml('#39A862')
    SignedText  = [System.Drawing.ColorTranslator]::FromHtml('#0C2618')
}
$HighContrast = [System.Windows.Forms.SystemInformation]::HighContrast
if ($HighContrast) {
    foreach ($Key in @('Canvas', 'Rail', 'Card', 'Well', 'Button', 'Hover', 'Pressed', 'Header')) {
        $Script:GuiTheme[$Key] = [System.Drawing.SystemColors]::Window
    }
    foreach ($Key in @('Text', 'Muted', 'Border', 'Divider', 'Accent')) {
        $Script:GuiTheme[$Key] = [System.Drawing.SystemColors]::WindowText
    }
    $Script:GuiTheme.Primary = [System.Drawing.SystemColors]::Highlight
}

# Add-Type cannot replace an older control class in an open PowerShell session.
if (-not ('MmsWorkspaceV2.MmsWorkspaceFrame' -as [type])) {
    $ThemeReferences = @(
        [System.Windows.Forms.Control].Assembly.Location
        [System.Windows.Forms.Padding].Assembly.Location
        [System.ComponentModel.Component].Assembly.Location
        [System.ComponentModel.CancelEventArgs].Assembly.Location
        [System.Drawing.Color].Assembly.Location
        [System.Drawing.Graphics].Assembly.Location
    ) | Select-Object -Unique
    Add-Type -ErrorAction Stop -ReferencedAssemblies $ThemeReferences -TypeDefinition @'
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace MmsWorkspaceV2
{
internal static class MmsRoundedSurface
{
    public static void Paint(Graphics Graphics, Rectangle Bounds, int Diameter, Color Background, Color FillColor, Color BorderColor)
    {
        Graphics.Clear(Background);
        int Width = Bounds.Width - 1;
        int Height = Bounds.Height - 1;
        Diameter = System.Math.Min(Diameter, System.Math.Min(Width, Height));
        if (Diameter < 2)
            return;

        GraphicsState State = Graphics.Save();
        try
        {
            Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (GraphicsPath Shape = new GraphicsPath())
            using (SolidBrush Fill = new SolidBrush(FillColor))
            using (Pen Outline = new Pen(BorderColor))
            {
                Shape.AddArc(0, 0, Diameter, Diameter, 180, 90);
                Shape.AddArc(Width - Diameter, 0, Diameter, Diameter, 270, 90);
                Shape.AddArc(Width - Diameter, Height - Diameter, Diameter, Diameter, 0, 90);
                Shape.AddArc(0, Height - Diameter, Diameter, Diameter, 90, 90);
                Shape.CloseFigure();
                Graphics.FillPath(Fill, Shape);
                Graphics.DrawPath(Outline, Shape);
            }
        }
        finally { Graphics.Restore(State); }
    }
}

public sealed class MmsWorkspaceCard : Panel
{
    public Color BorderColor { get; set; }

    public MmsWorkspaceCard()
    {
        SetStyle(ControlStyles.ResizeRedraw | ControlStyles.OptimizedDoubleBuffer, true);
    }

    protected override void OnPaintBackground(PaintEventArgs Args)
    {
        if (Parent == null)
            base.OnPaintBackground(Args);
        else
            MmsRoundedSurface.Paint(Args.Graphics, ClientRectangle, 20, Parent.BackColor, BackColor, BorderColor);
    }
}

// Keep native editing, masking, selection, scrolling, and accessibility inside the painted frame.
public sealed class MmsWorkspaceFrame : Panel
{
    public Color BorderColor { get; set; }
    public Color FocusColor { get; set; }

    public MmsWorkspaceFrame()
    {
        SetStyle(ControlStyles.ResizeRedraw | ControlStyles.OptimizedDoubleBuffer, true);
    }

    protected override void OnLayout(LayoutEventArgs Args)
    {
        base.OnLayout(Args);
        if (Controls.Count == 0)
            return;
        Control Input = Controls[0];
        bool SingleLine = Input is TextBox && !((TextBox)Input).Multiline;
        int Height = SingleLine ? Input.Height : System.Math.Max(0, ClientSize.Height - Padding.Vertical);
        int Y = SingleLine ? System.Math.Max(0, (ClientSize.Height - Height) / 2) : Padding.Top;
        Input.SetBounds(Padding.Left, Y, System.Math.Max(0, ClientSize.Width - Padding.Horizontal), Height);
    }

    protected override void OnEnter(System.EventArgs Args) { base.OnEnter(Args); Invalidate(); }
    protected override void OnLeave(System.EventArgs Args) { base.OnLeave(Args); Invalidate(); }

    protected override void OnPaintBackground(PaintEventArgs Args)
    {
        if (Parent == null)
            base.OnPaintBackground(Args);
        else
        {
            Color Outline = ContainsFocus ? FocusColor : BorderColor;
            MmsRoundedSurface.Paint(Args.Graphics, ClientRectangle, 12, Parent.BackColor, BackColor, Outline);
        }
    }
}

// Theme the headers while keeping the native row selection, checkboxes, and keyboard navigation.
public sealed class MmsWorkspaceList : ListView
{
    private bool FitPending;
    private int FittedWidth;
    private bool FittingColumns;
    private bool ColumnsResized;
    private int SortColumn = -1;
    private bool SortDescending;

    public Color HeaderBackColor { get; set; }
    public Color HeaderBorderColor { get; set; }
    public bool BalanceConferenceColumns { get; set; }

    public MmsWorkspaceList()
    {
        DoubleBuffered = true;
    }

    protected override void OnColumnClick(ColumnClickEventArgs Args)
    {
        SortDescending = SortColumn == Args.Column && !SortDescending;
        SortColumn = Args.Column;
        ListViewItemSorter = new ColumnSorter(SortColumn, SortDescending,
            BalanceConferenceColumns && SortColumn == 3, !BalanceConferenceColumns && SortColumn >= 2);
        Invalidate(true);
        base.OnColumnClick(Args);
    }

    protected override void OnColumnWidthChanging(ColumnWidthChangingEventArgs Args)
    {
        base.OnColumnWidthChanging(Args);
        if (!FittingColumns && !Args.Cancel)
            ColumnsResized = true;
    }

    protected override void OnHandleCreated(System.EventArgs Args)
    {
        base.OnHandleCreated(Args);
        QueueColumnFit();
    }

    protected override void OnClientSizeChanged(System.EventArgs Args)
    {
        base.OnClientSizeChanged(Args);
        QueueColumnFit();
    }

    // Wait for the native list to finish laying out its scrollbars before measuring the viewport.
    public void QueueColumnFit()
    {
        if (FitPending || ColumnsResized || !IsHandleCreated || Disposing || IsDisposed)
            return;
        FitPending = true;
        BeginInvoke(new MethodInvoker(FitColumns));
    }

    private void FitColumns()
    {
        FitPending = false;
        if (ColumnsResized || !IsHandleCreated || Disposing || IsDisposed || Columns.Count < 2)
            return;

        int Width = ClientSize.Width - 1;
        if (Width == FittedWidth)
            return;
        FittedWidth = Width;

        FittingColumns = true;
        try
        {
            if (BalanceConferenceColumns)
            {
                int CountWidth = Font.Height * 4;
                int VariableWidth = Width - Columns[1].Width - CountWidth;
                if (VariableWidth <= 100)
                    return;
                int NameWidth = (int)(VariableWidth * 0.57);
                SetColumnWidth(0, NameWidth);
                SetColumnWidth(2, VariableWidth - NameWidth);
                SetColumnWidth(3, CountWidth);
            }
            else if (Columns.Count == 4)
            {
                int RemainingWidth = Width - Columns[0].Width - Columns[2].Width;
                if (RemainingWidth <= 1)
                    return;
                int TimeWidth = System.Math.Min(RemainingWidth / 2, Font.Height * 10);
                SetColumnWidth(1, RemainingWidth - TimeWidth);
                SetColumnWidth(3, TimeWidth);
            }
        }
        finally
        {
            FittingColumns = false;
        }
    }

    private void SetColumnWidth(int Index, int Width)
    {
        if (Columns[Index].Width != Width)
            Columns[Index].Width = Width;
    }

    protected override void OnDrawColumnHeader(DrawListViewColumnHeaderEventArgs Args)
    {
        Rectangle Bounds = Args.Bounds;
        using (SolidBrush Fill = new SolidBrush(HeaderBackColor))
        using (Pen Outline = new Pen(HeaderBorderColor))
        {
            Args.Graphics.FillRectangle(Fill, Bounds);
            Args.Graphics.DrawLine(Outline, Bounds.Left, Bounds.Bottom - 1, Bounds.Right, Bounds.Bottom - 1);
            Args.Graphics.DrawLine(Outline, Bounds.Right - 1, Bounds.Top + 3, Bounds.Right - 1, Bounds.Bottom - 4);
        }
        if (Bounds.Width <= 8)
            return;
        Bounds.Inflate(-4, 0);
        using (SolidBrush Text = new SolidBrush(ForeColor))
        using (StringFormat Format = new StringFormat())
        {
            if (Args.ColumnIndex == SortColumn && Bounds.Width > 14)
            {
                int X = Bounds.Right - 5;
                int Y = Bounds.Top + Bounds.Height / 2;
                int Direction = SortDescending ? 1 : -1;
                Args.Graphics.FillPolygon(Text, new[] {
                    new Point(X - 4, Y - 2 * Direction), new Point(X + 4, Y - 2 * Direction),
                    new Point(X, Y + 3 * Direction)
                });
                Bounds.Width -= 13;
            }
            Format.LineAlignment = StringAlignment.Center;
            Format.Trimming = StringTrimming.EllipsisCharacter;
            Format.FormatFlags = StringFormatFlags.NoWrap;
            Args.Graphics.DrawString(Args.Header.Text, Font, Text, Bounds, Format);
        }
    }

    protected override void OnDrawItem(DrawListViewItemEventArgs Args) { Args.DrawDefault = true; }
    protected override void OnDrawSubItem(DrawListViewSubItemEventArgs Args) { Args.DrawDefault = true; }

    private sealed class ColumnSorter : System.Collections.IComparer
    {
        private readonly int Column;
        private readonly bool Descending;
        private readonly bool Numeric;
        private readonly bool ScheduleColumn;

        public ColumnSorter(int Column, bool Descending, bool Numeric, bool ScheduleColumn)
        {
            this.Column = Column;
            this.Descending = Descending;
            this.Numeric = Numeric;
            this.ScheduleColumn = ScheduleColumn;
        }

        public int Compare(object Left, object Right)
        {
            ListViewItem FirstItem = (ListViewItem)Left;
            ListViewItem SecondItem = (ListViewItem)Right;
            if (ScheduleColumn)
            {
                bool FirstMissing = string.IsNullOrEmpty(FirstItem.SubItems[Column].Text);
                bool SecondMissing = string.IsNullOrEmpty(SecondItem.SubItems[Column].Text);
                if (FirstMissing != SecondMissing)
                    return FirstMissing ? 1 : -1;
            }
            if (Descending)
            {
                ListViewItem Swap = FirstItem;
                FirstItem = SecondItem;
                SecondItem = Swap;
            }
            string First = FirstItem.SubItems[Column].Text;
            string Second = SecondItem.SubItems[Column].Text;
            if (ScheduleColumn)
            {
                int Order = string.CompareOrdinal(First, Second);
                return Order == 0 && Column == 2
                    ? string.CompareOrdinal(FirstItem.SubItems[3].Text, SecondItem.SubItems[3].Text)
                    : Order;
            }
            int FirstCount, SecondCount;
            if (Numeric && int.TryParse(First, out FirstCount) && int.TryParse(Second, out SecondCount))
                return FirstCount.CompareTo(SecondCount);
            return string.Compare(First, Second, System.StringComparison.CurrentCultureIgnoreCase);
        }
    }
}

public sealed class MmsWorkspaceProgress : ProgressBar
{
    public MmsWorkspaceProgress()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
    }

    public new int Minimum { get { return base.Minimum; } set { base.Minimum = value; Invalidate(); } }
    public new int Maximum { get { return base.Maximum; } set { base.Maximum = value; Invalidate(); } }
    public new int Value { get { return base.Value; } set { base.Value = value; Invalidate(); } }

    protected override void OnPaint(PaintEventArgs Args)
    {
        double Range = Maximum - Minimum;
        if (Range <= 0 || Value <= Minimum)
            return;

        int FillWidth = (int)(ClientSize.Width * (Value - Minimum) / Range);
        using (SolidBrush Fill = new SolidBrush(ForeColor))
            Args.Graphics.FillRectangle(Fill, 0, 0, FillWidth, ClientSize.Height);
    }
}

public sealed class MmsWorkspaceButton : Button
{
    public Color DisabledBackColor { get; set; }
    public Color DisabledTextColor { get; set; }
    public Color DisabledBorderColor { get; set; }

    protected override void OnMouseEnter(System.EventArgs Args) { base.OnMouseEnter(Args); Invalidate(); }
    protected override void OnMouseLeave(System.EventArgs Args) { base.OnMouseLeave(Args); Invalidate(); }
    protected override void OnMouseDown(MouseEventArgs Args) { base.OnMouseDown(Args); Invalidate(); }
    protected override void OnMouseUp(MouseEventArgs Args) { base.OnMouseUp(Args); Invalidate(); }

    protected override void OnPaint(PaintEventArgs Args)
    {
        if (FlatStyle != FlatStyle.Flat || Parent == null)
        {
            base.OnPaint(Args);
            return;
        }

        Rectangle Bounds = ClientRectangle;
        bool Hover = Enabled && Bounds.Contains(PointToClient(Cursor.Position));
        Color Background = !Enabled ? DisabledBackColor : !Hover ? BackColor :
            Capture && MouseButtons == MouseButtons.Left ? FlatAppearance.MouseDownBackColor : FlatAppearance.MouseOverBackColor;
        Color TextColor = Enabled ? ForeColor : DisabledTextColor;
        Color Outline = Enabled ? FlatAppearance.BorderColor : DisabledBorderColor;
        MmsRoundedSurface.Paint(Args.Graphics, Bounds, 12, Parent.BackColor, Background, Outline);
        using (SolidBrush Caption = new SolidBrush(TextColor))
        using (StringFormat Format = new StringFormat())
        {
            Format.Alignment = StringAlignment.Center;
            Format.LineAlignment = StringAlignment.Center;
            Format.Trimming = StringTrimming.EllipsisCharacter;
            Format.FormatFlags = StringFormatFlags.NoWrap;
            Bounds.Inflate(-4, 0);
            Args.Graphics.DrawString(Text, Font, Caption, Bounds, Format);
        }
        if (Focused && ShowFocusCues)
        {
            Rectangle Focus = ClientRectangle;
            Focus.Inflate(-4, -4);
            ControlPaint.DrawFocusRectangle(Args.Graphics, Focus, TextColor, Background);
        }
    }
}
}
'@
}

function New-MmsGuiLabel {
    param(
        [string]$Text, [int]$X, [int]$Y, [int]$Width, [int]$Height,
        [System.Drawing.Font]$Font, [switch]$Muted
    )
    $Label = New-Object -TypeName System.Windows.Forms.Label
    $Label.Text = $Text
    $Label.Location = [System.Drawing.Point]::new($X, $Y)
    $Label.Size = [System.Drawing.Size]::new($Width, $Height)
    $Label.UseMnemonic = $false
    if ($Font) { $Label.Font = $Font }
    if ($Muted) { $Label.ForeColor = $Script:GuiTheme.Muted }
    return $Label
}

function New-MmsGuiCard {
    param([string]$Title, [int]$Width, [int]$Height, [System.Drawing.Font]$HeaderFont)

    $Card = [MmsWorkspaceV2.MmsWorkspaceCard]::new()
    $Card.Size = [System.Drawing.Size]::new($Width, $Height)
    $Card.BackColor = $Script:GuiTheme.Card
    $Card.BorderColor = $Script:GuiTheme.Divider
    $Card.AccessibleName = $Title
    $Card.AccessibleRole = 'Grouping'
    $Card.Controls.Add((New-MmsGuiLabel -Text $Title -X 14 -Y 11 -Width 260 -Height 25 -Font $HeaderFont))
    $Card.Dock = 'Fill'
    return $Card
}

function Add-MmsGuiFrame {
    param(
        [System.Windows.Forms.Control]$Control,
        [System.Windows.Forms.Padding]$Padding,
        [System.Drawing.Rectangle]$Bounds
    )

    $Parent = $Control.Parent
    $Index = $Parent.Controls.GetChildIndex($Control)
    $Frame = [MmsWorkspaceV2.MmsWorkspaceFrame]::new()
    $Frame.Bounds = $Bounds
    $Frame.Anchor = $Control.Anchor
    $Frame.Padding = $Padding
    $Frame.TabIndex = $Control.TabIndex
    $Frame.BackColor = $Script:GuiTheme.Well
    $Frame.BorderColor = $Script:GuiTheme.Border
    $Frame.FocusColor = $Script:GuiTheme.Accent
    $Control.Anchor = 'Top, Left'
    $Frame.Controls.Add($Control)
    $Parent.Controls.Add($Frame)
    $Parent.Controls.SetChildIndex($Frame, $Index)
}

function Set-MmsTitleBarTheme {
    <#
    .SYNOPSIS
        Matches the Windows title bar to the dark workspace (immersive dark mode and, on
        Windows 11, the charcoal caption color). Skipped under Windows High Contrast.
    #>
    param([Parameter(Mandatory)][System.Windows.Forms.Form]$Form)

    if ($HighContrast) { return }
    try {
        if (-not ('MmsNative.Dwm' -as [type])) {
            Add-Type -Namespace MmsNative -Name Dwm -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("dwmapi.dll")]
public static extern int DwmSetWindowAttribute(System.IntPtr Hwnd, int Attribute, ref int Value, int Size);
'@
        }
        $UseDark = 1
        if ([MmsNative.Dwm]::DwmSetWindowAttribute($Form.Handle, 20, [ref]$UseDark, 4) -ne 0) {
            $Null = [MmsNative.Dwm]::DwmSetWindowAttribute($Form.Handle, 19, [ref]$UseDark, 4)
        }
        # DWM expects COLORREF (0x00BBGGRR); attributes 35/36 are ignored before Windows 11.
        $CaptionColor = $Script:GuiTheme.Rail.B * 65536 + $Script:GuiTheme.Rail.G * 256 + $Script:GuiTheme.Rail.R
        $CaptionText = $Script:GuiTheme.Text.B * 65536 + $Script:GuiTheme.Text.G * 256 + $Script:GuiTheme.Text.R
        $Null = [MmsNative.Dwm]::DwmSetWindowAttribute($Form.Handle, 35, [ref]$CaptionColor, 4)
        $Null = [MmsNative.Dwm]::DwmSetWindowAttribute($Form.Handle, 36, [ref]$CaptionText, 4)
    }
    catch {
        Write-Verbose -Message "Title bar theming was not applied: $($_.Exception.Message)"
    }
}
# ==================================================
# ^^^^^ GUI Theme ^^^^^
# ==================================================

# ==================================================
# MARK: GUI State Functions
# ==================================================
<#
## GUI State Functions
### Purpose
Synchronize checkbox state with underlying objects and rebuild list views without recursive handlers.
### Selection and Filtering
`Sync-ConferenceChecks` and `Sync-SessionChecks` copy displayed checkbox states to each
item's tagged model object before a refresh. `Update-ConferenceListView` keeps catalog
order and applies year/access visibility settings, except that manual entries stay visible.
`Update-SessionListView` applies year visibility, checked-conference scope, and the title/ID
text filter. With no conferences checked, it shows loaded sessions not hidden by year.
Session checkbox state belongs to the model; changing text filters does not clear it.
### Operation Controls
`Set-UiBusy` guards concurrent operations, disables the listed action/credential controls,
and enables Cancel while busy. Download actions additionally require an active verified
credential, including after an operation finishes. List rebuilding temporarily sets SuppressEvents and uses
BeginUpdate/EndUpdate. `Get-CheckedConferences` additionally requires an accessible status
for bulk conference downloads; it is not the target selector used by Query Selected.
#>
# Save conference checkbox state from visible rows to their catalog objects.
function Sync-ConferenceChecks {
    if (-not $Script:LvConf) { return }
    foreach ($Item in $Script:LvConf.Items) { $Item.Tag.Checked = [bool]$Item.Checked }
}

# Save displayed session checkbox state before rebuilding or starting a download.
function Sync-SessionChecks {
    if (-not $Script:LvSess) { return }
    foreach ($Item in $Script:LvSess.Items) { $Item.Tag.Checked = [bool]$Item.Checked }
}

# Rebuild the ordered catalog display using Show past years/access filters, preserving manual entries.
function Update-ConferenceListView {
    if (-not $Script:LvConf -or $Script:LvConf.IsDisposed -or $Script:Form.ShutdownRequested) { return }

    $Script:SuppressEvents = $true
    Sync-ConferenceChecks
    $Script:LvConf.BeginUpdate()
    $Script:LvConf.Items.Clear()
    foreach ($Conf in $Script:ConferenceCatalog) {
        if (Test-IsHiddenConference -Conf $Conf) { continue }
        $IsAccessible = ([string]$Conf.Access -like 'Yes*')
        if (-not $IsAccessible -and -not $Script:ChkShowAll.Checked -and -not $Conf.Manual) { continue }

        $Item = New-Object -TypeName System.Windows.Forms.ListViewItem -ArgumentList $Conf.Name
        [void]$Item.SubItems.Add($Conf.Id)
        [void]$Item.SubItems.Add([string]$Conf.Access)
        [void]$Item.SubItems.Add([string]$Conf.SessionCount)
        $Item.ToolTipText = '{0} [{1}] - {2}' -f $Conf.Name, $Conf.Id, $Conf.Access
        if (-not $IsAccessible) { $Item.ForeColor = $Script:GuiTheme.Muted }
        $Item.Tag = $Conf
        $Item.Checked = [bool]$Conf.Checked
        [void]$Script:LvConf.Items.Add($Item)
    }
    $Script:LvConf.EndUpdate()
    $Script:LvConf.QueueColumnFit()
    $Script:SuppressEvents = $false
    Update-UiEvents
}

# Show loaded sessions in the checked/year-visible conference scope, then apply the title/ID filter.
function Update-SessionListView {
    if (-not $Script:LvSess -or $Script:LvSess.IsDisposed -or $Script:Form.ShutdownRequested) { return }

    $Script:SuppressEvents = $true
    Sync-SessionChecks

    $CheckedIds = @{}
    $HiddenIds = @{}
    foreach ($Conf in $Script:ConferenceCatalog) {
        if (Test-IsHiddenConference -Conf $Conf) { $HiddenIds[$Conf.Id] = $true; continue }
        if ($Conf.Checked) { $CheckedIds[$Conf.Id] = $true }
    }

    $Filter = $Script:TxtFilter.Text.Trim()
    $ShownCount = 0

    $Script:LvSess.BeginUpdate()
    $Script:LvSess.Items.Clear()
    foreach ($Sess in $Script:SessionList) {
        if ($HiddenIds.ContainsKey($Sess.ConfId)) { continue }
        if ($CheckedIds.Count -gt 0 -and -not $CheckedIds.ContainsKey($Sess.ConfId)) { continue }
        if ($Filter) {
            $InTitle = ($Sess.Title.IndexOf($Filter, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
            $InConf = ($Sess.ConfId.IndexOf($Filter, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
            if (-not $InTitle -and -not $InConf) { continue }
        }
        $Item = New-Object -TypeName System.Windows.Forms.ListViewItem -ArgumentList $Sess.ConfId
        [void]$Item.SubItems.Add($Sess.Title)
        [void]$Item.SubItems.Add([string]$Sess.Date)
        [void]$Item.SubItems.Add([string]$Sess.Time)
        $Item.ToolTipText = $Sess.Title
        if ($Sess.Date) {
            $Item.ToolTipText += $Script:NewLine + ('{0} {1}' -f $Sess.Date, $Sess.Time).Trim()
        }
        $Item.Tag = $Sess
        $Item.Checked = [bool]$Sess.Checked
        [void]$Script:LvSess.Items.Add($Item)
        $ShownCount++
    }
    $Script:LvSess.EndUpdate()
    $Script:LvSess.QueueColumnFit()
    $Script:SuppressEvents = $false

    $SelectedCount = @($Script:SessionList | Where-Object { $_.Checked }).Count
    $Script:LblSessCount.Text = 'Showing {0} of {1} session(s) | {2} selected' -f $ShownCount, $Script:SessionList.Count, $SelectedCount
    Update-UiEvents
}

# Guard overlapping operations and switch the listed action/credential controls and Cancel button.
function Set-UiBusy {
    param([bool]$Busy)

    $Script:IsBusy = $Busy
    if ($Script:Form -is [MmsContentForm]) {
        $Script:Form.OperationActive = $Busy
        if (-not $Busy) { $Script:Form.CompleteOperation() }
        if ($Script:Form.IsDisposed -or $Script:Form.ShutdownRequested) { $Script:CancelRequested = $true; return }
    }
    foreach ($Ctrl in @($Script:BtnSignIn, $Script:TxtUser, $Script:TxtPass, $Script:BtnQuery, $Script:BtnDiscover, $Script:BtnAddConf, $Script:BtnDlSelected, $Script:BtnDlAll, $Script:BtnBrowse, $Script:BtnChangeLog, $Script:ChkPast)) {
        if ($Ctrl -and -not $Ctrl.IsDisposed) { $Ctrl.Enabled = -not $Busy }
    }
    foreach ($Ctrl in @($Script:BtnDlSelected, $Script:BtnDlAll)) {
        if ($Ctrl -and -not $Ctrl.IsDisposed) { $Ctrl.Enabled = (-not $Busy -and $null -ne $Script:Credential) }
    }
    if ($Script:BtnCancel -and -not $Script:BtnCancel.IsDisposed) { $Script:BtnCancel.Enabled = $Busy }
    Update-UiEvents
}

# Return checked, accessible conferences not hidden by year for the bulk-download action.
function Get-CheckedConferences {
    Sync-ConferenceChecks
    return @($Script:ConferenceCatalog | Where-Object { $_.Checked -and ([string]$_.Access -like 'Yes*') -and -not (Test-IsHiddenConference -Conf $_) })
}
# ==================================================
# ^^^^^ GUI State Functions ^^^^^
# ==================================================

# ==================================================
# MARK: Build GUI
# ==================================================
<#
## Build GUI
### Purpose
Construct the main Windows Forms interface and retain references used by state functions/handlers.
### Layout
The window opens at up to 1280 x 848 with a 980 x 700 minimum. A charcoal sidebar contains
Sched sign-in and conference discovery. In the workspace, the conference and session cards
grow with the window, above the download controls, activity log, and status strip.
### Initial State
Show past years and Show unavailable conferences start checked, exposing all catalog entries.
No sessions are preloaded. The password textbox is masked, the default download destination
is populated, and Cancel starts disabled. Event handlers are registered in the next section;
constructing the controls does not itself sign in, discover IDs, or query schedules.
#>

# ========================================
# MARK: Main Form and Split Layout
# ========================================
$Script:Form = New-Object -TypeName MmsContentForm
$Script:Form.Text = 'MMS Session Content Downloader (Sched)'
$Script:Form.SuspendLayout()
$Script:Form.MinimumSize = [System.Drawing.Size]::new(980, 700)
$WorkArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$Script:Form.Size = [System.Drawing.Size]::new([Math]::Min(1280, $WorkArea.Width), [Math]::Min(848, $WorkArea.Height))
$Script:Form.StartPosition = 'CenterScreen'
$Script:Form.Font = [System.Drawing.Font]::new('Segoe UI', 9)
$Script:Form.AutoScaleMode = 'Dpi'
$Script:Form.AutoScaleDimensions = [System.Drawing.SizeF]::new(96, 96)
$Script:Form.BackColor = $Script:GuiTheme.Canvas
$Script:Form.ForeColor = $Script:GuiTheme.Text

$SectionFont = [System.Drawing.Font]::new('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
$HeadingFont = [System.Drawing.Font]::new('Segoe UI', 21, [System.Drawing.FontStyle]::Bold)
$CaptionFont = [System.Drawing.Font]::new('Segoe UI', 8, [System.Drawing.FontStyle]::Bold)

$Layout = New-Object -TypeName System.Windows.Forms.TableLayoutPanel
$Layout.SuspendLayout()
$Layout.Dock = 'Fill'
$Layout.ColumnCount = 2
$Layout.RowCount = 1
[void]$Layout.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new('Absolute', 220))
[void]$Layout.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new('Percent', 100))
[void]$Layout.RowStyles.Add([System.Windows.Forms.RowStyle]::new('Percent', 100))

$Workspace = New-Object -TypeName System.Windows.Forms.TableLayoutPanel
$Workspace.SuspendLayout()
$Workspace.Dock = 'Fill'
$Workspace.Margin = [System.Windows.Forms.Padding]::new(0)
$Workspace.Padding = [System.Windows.Forms.Padding]::new(18, 0, 18, 0)
$Workspace.ColumnCount = 1
$Workspace.RowCount = 3
[void]$Workspace.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new('Percent', 100))
[void]$Workspace.RowStyles.Add([System.Windows.Forms.RowStyle]::new('Absolute', 86))
[void]$Workspace.RowStyles.Add([System.Windows.Forms.RowStyle]::new('Percent', 100))
[void]$Workspace.RowStyles.Add([System.Windows.Forms.RowStyle]::new('Absolute', 40))

$Header = New-Object -TypeName System.Windows.Forms.Panel
$Header.Dock = 'Fill'
$Header.Margin = [System.Windows.Forms.Padding]::new(0)
$Header.Controls.Add((New-MmsGuiLabel -Text 'Session Content Downloader' -X 0 -Y 14 -Width 630 -Height 42 -Font $HeadingFont))
$Header.Controls.Add((New-MmsGuiLabel -Text 'Find MMS conferences, browse their schedules, and download session files.' -X 2 -Y 57 -Width 630 -Height 20 -Muted))
$Workspace.Controls.Add($Header, 0, 0)

$MainSplit = New-Object -TypeName System.Windows.Forms.SplitContainer
$MainSplit.Orientation = 'Horizontal'
$MainSplit.Dock = 'Fill'
$MainSplit.Margin = [System.Windows.Forms.Padding]::new(0)
$MainSplit.Size = [System.Drawing.Size]::new(1000, 650)
$MainSplit.SplitterWidth = 8
$MainSplit.SplitterDistance = 502
$MainSplit.Panel1MinSize = 235
$MainSplit.Panel2MinSize = 140
$MainSplit.FixedPanel = 'Panel2'

$Inventory = New-Object -TypeName System.Windows.Forms.SplitContainer
$Inventory.Dock = 'Fill'
$Inventory.Size = [System.Drawing.Size]::new(1000, 502)
$Inventory.SplitterWidth = 10
$Inventory.SplitterDistance = 460
$Inventory.Panel1MinSize = 300
$Inventory.Panel2MinSize = 270

$LowerSplit = New-Object -TypeName System.Windows.Forms.SplitContainer
$LowerSplit.Orientation = 'Horizontal'
$LowerSplit.Dock = 'Fill'
$LowerSplit.Size = [System.Drawing.Size]::new(1000, 280)
$LowerSplit.SplitterWidth = 8
$LowerSplit.SplitterDistance = 142
$LowerSplit.Panel1MinSize = 140
$LowerSplit.Panel2MinSize = 85
$LowerSplit.FixedPanel = 'Panel1'
$LowerSplit.Panel2Collapsed = $true
$Script:ActivityHeight = 130
# WinForms can leave Panel1 at its old width while Panel2 is collapsed.
$LowerSplit.Add_ClientSizeChanged({
        if ($This.Panel2Collapsed) { $This.Panel1.Size = $This.ClientSize }
    })
# ========================================
# ^^^^^ Main Form and Split Layout ^^^^^
# ========================================

# ========================================
# MARK: Credentials and Conference Actions
# ========================================
<#
### Credentials and Conference Actions
Place Sign In immediately after the masked password field. The discovery section keeps
ID-only manual entry, Add and Query, Discover IDs, and the Show past years toggle together.
Discover IDs appends candidates without loading sessions; Query Selected is in the conference card.
#>
$GrpCreds = New-Object -TypeName System.Windows.Forms.Panel
$GrpCreds.Size = [System.Drawing.Size]::new(220, 710)
$GrpCreds.Dock = 'Fill'
$GrpCreds.Margin = [System.Windows.Forms.Padding]::new(0)
$GrpCreds.BackColor = $Script:GuiTheme.Rail
$GrpCreds.AccessibleName = 'Sched access and conference discovery'
$GrpCreds.AccessibleRole = 'Grouping'

$BrandMark = New-MmsGuiLabel -Text 'MMS' -X 18 -Y 22 -Width 42 -Height 34 -Font $CaptionFont
$BrandMark.TextAlign = 'MiddleCenter'
$BrandMark.BackColor = $Script:GuiTheme.Primary
if ($HighContrast) { $BrandMark.ForeColor = [System.Drawing.SystemColors]::HighlightText }
$GrpCreds.Controls.Add($BrandMark)
$GrpCreds.Controls.Add((New-MmsGuiLabel -Text 'Content Studio' -X 71 -Y 17 -Width 132 -Height 25 -Font $SectionFont))
$GrpCreds.Controls.Add((New-MmsGuiLabel -Text 'SCHED WORKSPACE' -X 72 -Y 44 -Width 132 -Height 17 -Font $CaptionFont -Muted))

foreach ($Y in @(80, 301)) {
    $Divider = New-Object -TypeName System.Windows.Forms.Panel
    $Divider.Location = [System.Drawing.Point]::new(18, $Y)
    $Divider.Size = [System.Drawing.Size]::new(184, 1)
    $Divider.BackColor = $Script:GuiTheme.Divider
    $GrpCreds.Controls.Add($Divider)
}

$GrpCreds.Controls.Add((New-MmsGuiLabel -Text 'Sched access' -X 18 -Y 94 -Width 184 -Height 25 -Font $SectionFont))
$GrpCreds.Controls.Add((New-MmsGuiLabel -Text 'Sign in to enable session downloads.' -X 18 -Y 124 -Width 184 -Height 36 -Muted))
$LblUser = New-MmsGuiLabel -Text 'Username' -X 18 -Y 165 -Width 184 -Height 20
$GrpCreds.Controls.Add($LblUser)

$Script:TxtUser = New-Object -TypeName System.Windows.Forms.TextBox
$Script:TxtUser.Location = [System.Drawing.Point]::new(18, 186)
$Script:TxtUser.Size = [System.Drawing.Size]::new(184, 24)
$Script:TxtUser.AccessibleName = $LblUser.Text
$GrpCreds.Controls.Add($Script:TxtUser)

$LblPass = New-MmsGuiLabel -Text 'Password' -X 18 -Y 217 -Width 184 -Height 20
$GrpCreds.Controls.Add($LblPass)

$Script:TxtPass = New-Object -TypeName System.Windows.Forms.TextBox
$Script:TxtPass.Location = [System.Drawing.Point]::new(18, 238)
$Script:TxtPass.Size = [System.Drawing.Size]::new(184, 24)
$Script:TxtPass.AccessibleName = $LblPass.Text
$Script:TxtPass.UseSystemPasswordChar = $true
$GrpCreds.Controls.Add($Script:TxtPass)

$Script:BtnSignIn = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnSignIn.Text = 'Sign In'
$Script:BtnSignIn.Location = [System.Drawing.Point]::new(18, 265)
$Script:BtnSignIn.Size = [System.Drawing.Size]::new(184, 29)
$GrpCreds.Controls.Add($Script:BtnSignIn)

$GrpCreds.Controls.Add((New-MmsGuiLabel -Text 'Conference discovery' -X 18 -Y 316 -Width 184 -Height 25 -Font $SectionFont))
$LblCustom = New-MmsGuiLabel -Text 'Add conference by ID' -X 18 -Y 351 -Width 184 -Height 20
$GrpCreds.Controls.Add($LblCustom)

$Script:TxtCustom = New-Object -TypeName System.Windows.Forms.TextBox
$Script:TxtCustom.Location = [System.Drawing.Point]::new(18, 372)
$Script:TxtCustom.Size = [System.Drawing.Size]::new(184, 24)
$Script:TxtCustom.AccessibleName = $LblCustom.Text
$GrpCreds.Controls.Add($Script:TxtCustom)
$GrpCreds.Controls.Add((New-MmsGuiLabel -Text 'e.g. 2027atmoa or midway' -X 18 -Y 396 -Width 184 -Height 20 -Muted))

$Script:BtnAddConf = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnAddConf.Text = 'Add and Query'
$Script:BtnAddConf.Location = [System.Drawing.Point]::new(18, 423)
$Script:BtnAddConf.Size = [System.Drawing.Size]::new(184, 30)
$GrpCreds.Controls.Add($Script:BtnAddConf)

$Script:BtnDiscover = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnDiscover.Text = 'Discover IDs'
$Script:BtnDiscover.Location = [System.Drawing.Point]::new(18, 461)
$Script:BtnDiscover.Size = [System.Drawing.Size]::new(184, 30)
$GrpCreds.Controls.Add($Script:BtnDiscover)

$Script:ChkPast = New-Object -TypeName System.Windows.Forms.CheckBox
$Script:ChkPast.Text = 'Show past years'
$Script:ChkPast.Location = [System.Drawing.Point]::new(18, 505)
$Script:ChkPast.AutoSize = $true
$Script:ChkPast.Checked = $true
$GrpCreds.Controls.Add($Script:ChkPast)

$RailFooter = New-MmsGuiLabel -Text 'Browse public schedules without signing in.' -X 18 -Y 656 -Width 184 -Height 38 -Muted
$RailFooter.Anchor = 'Bottom, Left'
$GrpCreds.Controls.Add($RailFooter)
# ========================================
# ^^^^^ Credentials and Conference Actions ^^^^^
# ========================================

# ========================================
# MARK: Conference Inventory
# ========================================
<#
### Conference Inventory
Display Conference, ID, Access, and Sessions columns with checkbox selection. Rows keep
catalog insertion order until the user sorts by a column. Select All/None
operate on visible rows; Show unavailable conferences includes Not queried and failed entries.
Query Selected loads checked conferences.
#>
$GrpConf = New-MmsGuiCard -Title 'Conferences' -Width 480 -Height 344 -HeaderFont $SectionFont
$GrpConf.Margin = [System.Windows.Forms.Padding]::new(0, 0, 6, 0)
$GrpConf.Controls.Add((New-MmsGuiLabel -Text 'Check conferences, then query their schedules.' -X 14 -Y 46 -Width 285 -Height 20 -Muted))

$Script:LvConf = [MmsWorkspaceV2.MmsWorkspaceList]::new()
$Script:LvConf.Location = [System.Drawing.Point]::new(14, 72)
$Script:LvConf.Size = [System.Drawing.Size]::new(452, 195)
$Script:LvConf.Anchor = 'Top, Bottom, Left, Right'
$Script:LvConf.AccessibleName = 'Conferences'
$Script:LvConf.View = 'Details'
$Script:LvConf.CheckBoxes = $true
$Script:LvConf.FullRowSelect = $true
$Script:LvConf.HideSelection = $false
$Script:LvConf.ShowItemToolTips = $true
$Script:LvConf.BalanceConferenceColumns = $true
[void]$Script:LvConf.Columns.Add('Conference', 168)
[void]$Script:LvConf.Columns.Add('ID', 76)
[void]$Script:LvConf.Columns.Add('Access', 113)
[void]$Script:LvConf.Columns.Add('Sessions', 60)
$GrpConf.Controls.Add($Script:LvConf)

$Script:ChkShowAll = New-Object -TypeName System.Windows.Forms.CheckBox
$Script:ChkShowAll.Text = 'Show unavailable conferences'
$Script:ChkShowAll.Location = [System.Drawing.Point]::new(14, 274)
$Script:ChkShowAll.Anchor = 'Bottom, Left'
$Script:ChkShowAll.AutoSize = $true
$Script:ChkShowAll.Checked = $true
$GrpConf.Controls.Add($Script:ChkShowAll)

$BtnConfAll = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$BtnConfAll.Text = 'Select All'
$BtnConfAll.Location = [System.Drawing.Point]::new(14, 303)
$BtnConfAll.Size = [System.Drawing.Size]::new(77, 29)
$BtnConfAll.Anchor = 'Bottom, Left'
$GrpConf.Controls.Add($BtnConfAll)

$BtnConfNone = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$BtnConfNone.Text = 'Select None'
$BtnConfNone.Location = [System.Drawing.Point]::new(98, 303)
$BtnConfNone.Size = [System.Drawing.Size]::new(85, 29)
$BtnConfNone.Anchor = 'Bottom, Left'
$GrpConf.Controls.Add($BtnConfNone)

$Script:BtnQuery = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnQuery.Text = 'Query Selected'
$Script:BtnQuery.Location = [System.Drawing.Point]::new(348, 303)
$Script:BtnQuery.Size = [System.Drawing.Size]::new(118, 29)
$Script:BtnQuery.Anchor = 'Bottom, Right'
$GrpConf.Controls.Add($Script:BtnQuery)
# ========================================
# ^^^^^ Conference Inventory ^^^^^
# ========================================

# ========================================
# MARK: Loaded Sessions
# ========================================
<#
### Loaded Sessions
Display conference IDs, titles, dates, and Sched times with download checkboxes. The filter narrows
displayed titles/IDs. Uncheck applies comma-separated title terms to all loaded sessions
without hiding matches. Select All Shown checks visible rows, while Clear Selection clears
all loaded selections. The count label reports displayed, loaded, and checked totals.
#>
$GrpSess = New-MmsGuiCard -Title 'Sessions' -Width 520 -Height 344 -HeaderFont $SectionFont
$GrpSess.Margin = [System.Windows.Forms.Padding]::new(6, 0, 0, 0)

$LblFilter = New-MmsGuiLabel -Text 'Filter' -X 14 -Y 46 -Width 42 -Height 20 -Muted
$GrpSess.Controls.Add($LblFilter)

$Script:TxtFilter = New-Object -TypeName System.Windows.Forms.TextBox
$Script:TxtFilter.Location = [System.Drawing.Point]::new(56, 43)
$Script:TxtFilter.Size = [System.Drawing.Size]::new(450, 24)
$Script:TxtFilter.Anchor = 'Top, Left, Right'
$Script:TxtFilter.AccessibleName = 'Filter sessions by title or conference ID'
$GrpSess.Controls.Add($Script:TxtFilter)

$LblUncheck = New-MmsGuiLabel -Text 'Uncheck' -X 14 -Y 76 -Width 55 -Height 20 -Muted
$GrpSess.Controls.Add($LblUncheck)

$TxtUncheck = New-Object -TypeName System.Windows.Forms.TextBox
$TxtUncheck.Location = [System.Drawing.Point]::new(72, 73)
$TxtUncheck.Size = [System.Drawing.Size]::new(365, 24)
$TxtUncheck.Anchor = 'Top, Left, Right'
$TxtUncheck.AccessibleName = 'Session title terms to uncheck, separated by commas'
$GrpSess.Controls.Add($TxtUncheck)

$BtnUncheck = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$BtnUncheck.Text = 'Apply'
$BtnUncheck.Location = [System.Drawing.Point]::new(445, 70)
$BtnUncheck.Size = [System.Drawing.Size]::new(61, 28)
$BtnUncheck.Anchor = 'Top, Right'
$BtnUncheck.AccessibleName = 'Apply uncheck terms to all loaded session titles'
$GrpSess.Controls.Add($BtnUncheck)

$Script:LvSess = [MmsWorkspaceV2.MmsWorkspaceList]::new()
$Script:LvSess.Location = [System.Drawing.Point]::new(14, 104)
$Script:LvSess.Size = [System.Drawing.Size]::new(492, 163)
$Script:LvSess.Anchor = 'Top, Bottom, Left, Right'
$Script:LvSess.AccessibleName = 'Sessions to download'
$Script:LvSess.View = 'Details'
$Script:LvSess.CheckBoxes = $true
$Script:LvSess.FullRowSelect = $true
$Script:LvSess.HideSelection = $false
$Script:LvSess.ShowItemToolTips = $true
[void]$Script:LvSess.Columns.Add('Conf', 76)
[void]$Script:LvSess.Columns.Add('Session Title', 176)
[void]$Script:LvSess.Columns.Add('Date', 88)
[void]$Script:LvSess.Columns.Add('Time', 137)
$GrpSess.Controls.Add($Script:LvSess)

$Script:LblSessCount = New-MmsGuiLabel -Text 'No sessions loaded yet' -X 14 -Y 276 -Width 492 -Height 20 -Muted
$Script:LblSessCount.Anchor = 'Bottom, Left, Right'
$Script:LblSessCount.AutoEllipsis = $true
$GrpSess.Controls.Add($Script:LblSessCount)

$BtnSessAll = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$BtnSessAll.Text = 'Select All Shown'
$BtnSessAll.Location = [System.Drawing.Point]::new(14, 303)
$BtnSessAll.Size = [System.Drawing.Size]::new(116, 29)
$BtnSessAll.Anchor = 'Bottom, Left'
$GrpSess.Controls.Add($BtnSessAll)

$BtnSessNone = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$BtnSessNone.Text = 'Clear Selection'
$BtnSessNone.Location = [System.Drawing.Point]::new(137, 303)
$BtnSessNone.Size = [System.Drawing.Size]::new(110, 29)
$BtnSessNone.Anchor = 'Bottom, Left'
$GrpSess.Controls.Add($BtnSessNone)

$Inventory.Panel1.Controls.Add($GrpConf)
$Inventory.Panel2.Controls.Add($GrpSess)
$MainSplit.Panel1.Controls.Add($Inventory)
# ========================================
# ^^^^^ Loaded Sessions ^^^^^
# ========================================

# ========================================
# MARK: Download Options and Actions
# ========================================
<#
### Download Options and Actions
Choose the content destination, browse/open it, omit Session Info.txt, or compare existing
file hashes. Separate actions download checked sessions or every loaded session from checked
accessible conferences. Cancel is enabled by busy-state handling, not by folder selection.
#>
$GrpDl = New-MmsGuiCard -Title 'Download' -Width 1000 -Height 140 -HeaderFont $SectionFont
$GrpDl.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 12)

$LblLocation = New-MmsGuiLabel -Text 'Download folder' -X 14 -Y 46 -Width 110 -Height 20
$GrpDl.Controls.Add($LblLocation)

$Script:TxtLocation = New-Object -TypeName System.Windows.Forms.TextBox
$Script:TxtLocation.Location = [System.Drawing.Point]::new(128, 43)
$Script:TxtLocation.Size = [System.Drawing.Size]::new(663, 24)
$Script:TxtLocation.Anchor = 'Top, Left, Right'
$Script:TxtLocation.AccessibleName = $LblLocation.Text
$Script:TxtLocation.Text = $Script:DefaultDownloadLocation
$GrpDl.Controls.Add($Script:TxtLocation)

$Script:BtnBrowse = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnBrowse.Text = 'Browse...'
$Script:BtnBrowse.Location = [System.Drawing.Point]::new(799, 40)
$Script:BtnBrowse.Size = [System.Drawing.Size]::new(84, 28)
$Script:BtnBrowse.Anchor = 'Top, Right'
$GrpDl.Controls.Add($Script:BtnBrowse)

$BtnOpenFolder = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$BtnOpenFolder.Text = 'Open Folder'
$BtnOpenFolder.Location = [System.Drawing.Point]::new(891, 40)
$BtnOpenFolder.Size = [System.Drawing.Size]::new(95, 28)
$BtnOpenFolder.Anchor = 'Top, Right'
$GrpDl.Controls.Add($BtnOpenFolder)

$Script:ChkExclude = New-Object -TypeName System.Windows.Forms.CheckBox
$Script:ChkExclude.Text = 'Exclude "Session Info.txt"'
$Script:ChkExclude.Location = [System.Drawing.Point]::new(14, 72)
$Script:ChkExclude.AutoSize = $true
$GrpDl.Controls.Add($Script:ChkExclude)

$Script:ChkRehash = New-Object -TypeName System.Windows.Forms.CheckBox
$Script:ChkRehash.Text = 'Re-download if file hash differs'
$Script:ChkRehash.Location = [System.Drawing.Point]::new(200, 72)
$Script:ChkRehash.AutoSize = $true
$GrpDl.Controls.Add($Script:ChkRehash)

$Script:BtnDlSelected = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnDlSelected.Text = 'Download SELECTED Sessions'
$Script:BtnDlSelected.Location = [System.Drawing.Point]::new(14, 96)
$Script:BtnDlSelected.Size = [System.Drawing.Size]::new(214, 32)
$Script:BtnDlSelected.Enabled = $false
$GrpDl.Controls.Add($Script:BtnDlSelected)

$Script:BtnDlAll = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnDlAll.Text = 'Download ALL Sessions of Checked Conferences'
$Script:BtnDlAll.Location = [System.Drawing.Point]::new(236, 96)
$Script:BtnDlAll.Size = [System.Drawing.Size]::new(324, 32)
$Script:BtnDlAll.Enabled = $false
$GrpDl.Controls.Add($Script:BtnDlAll)

$Script:BtnCancel = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnCancel.Text = 'Cancel'
$Script:BtnCancel.Location = [System.Drawing.Point]::new(568, 96)
$Script:BtnCancel.Size = [System.Drawing.Size]::new(86, 32)
$Script:BtnCancel.Enabled = $false
$GrpDl.Controls.Add($Script:BtnCancel)
$LowerSplit.Panel1.Controls.Add($GrpDl)
# ========================================
# ^^^^^ Download Options and Actions ^^^^^
# ========================================

# ========================================
# MARK: Progress, Current Status, and Activity Log
# ========================================
<#
### Progress, Current Status, and Activity Log
Provide session/conference work-item progress, a replaceable status label, and a read-only
scrolling log. The log mirrors disk messages and expands vertically with the window.
The header shows the active path and lets the user choose a different log file.
Progress counts completed work items rather than transferred bytes.
#>
$GrpLog = New-MmsGuiCard -Title 'Activity log' -Width 1000 -Height 125 -HeaderFont $SectionFont
$GrpLog.Margin = [System.Windows.Forms.Padding]::new(0)
$GrpLog.Controls[0].Width = 108

$Script:TxtLogPath = New-Object -TypeName System.Windows.Forms.TextBox
$Script:TxtLogPath.Location = [System.Drawing.Point]::new(128, 12)
$Script:TxtLogPath.Size = [System.Drawing.Size]::new(736, 24)
$Script:TxtLogPath.Anchor = 'Top, Left, Right'
$Script:TxtLogPath.ReadOnly = $true
$Script:TxtLogPath.AccessibleName = 'Current activity log file path'
$Script:TxtLogPath.Text = $Script:LogFile
$GrpLog.Controls.Add($Script:TxtLogPath)

$Script:BtnChangeLog = [MmsWorkspaceV2.MmsWorkspaceButton]::new()
$Script:BtnChangeLog.Text = 'Change Log...'
$Script:BtnChangeLog.Location = [System.Drawing.Point]::new(872, 7)
$Script:BtnChangeLog.Size = [System.Drawing.Size]::new(114, 28)
$Script:BtnChangeLog.Anchor = 'Top, Right'
$GrpLog.Controls.Add($Script:BtnChangeLog)

$Script:TxtLog = New-Object -TypeName System.Windows.Forms.RichTextBox
$Script:TxtLog.Location = [System.Drawing.Point]::new(14, 39)
$Script:TxtLog.Size = [System.Drawing.Size]::new(972, 74)
$Script:TxtLog.Anchor = 'Top, Bottom, Left, Right'
$Script:TxtLog.Multiline = $true
$Script:TxtLog.ReadOnly = $true
$Script:TxtLog.DetectUrls = $false
$Script:TxtLog.ScrollBars = 'Vertical'
$Script:TxtLog.Font = [System.Drawing.Font]::new('Consolas', 9)
$Script:TxtLog.AccessibleName = 'Activity log'
$GrpLog.Controls.Add($Script:TxtLog)
$LowerSplit.Panel2.Controls.Add($GrpLog)
$MainSplit.Panel2.Controls.Add($LowerSplit)
$Workspace.Controls.Add($MainSplit, 0, 1)

$StatusBar = New-Object -TypeName System.Windows.Forms.Panel
$StatusBar.Size = [System.Drawing.Size]::new(1000, 40)
$StatusBar.Dock = 'Fill'
$StatusBar.Margin = [System.Windows.Forms.Padding]::new(0)

$StatusMarker = New-Object -TypeName System.Windows.Forms.Panel
$StatusMarker.Location = [System.Drawing.Point]::new(2, 16)
$StatusMarker.Size = [System.Drawing.Size]::new(7, 7)
$StatusMarker.BackColor = $Script:GuiTheme.Accent
$StatusBar.Controls.Add($StatusMarker)

$Script:LblStatus = New-MmsGuiLabel -Text 'Starting ...' -X 17 -Y 10 -Width 675 -Height 21 -Muted
$Script:LblStatus.Anchor = 'Top, Left, Right'
$Script:LblStatus.AutoEllipsis = $true
$StatusBar.Controls.Add($Script:LblStatus)

$Script:PbMain = [MmsWorkspaceV2.MmsWorkspaceProgress]::new()
$Script:PbMain.Location = [System.Drawing.Point]::new(838, 15)
$Script:PbMain.Size = [System.Drawing.Size]::new(162, 9)
$Script:PbMain.Anchor = 'Top, Right'
$Script:PbMain.BackColor = $Script:GuiTheme.Button
$Script:PbMain.ForeColor = $Script:GuiTheme.Accent
$Script:PbMain.AccessibleName = 'Operation progress'
$StatusBar.Controls.Add($Script:PbMain)

$LnkActivity = New-Object -TypeName System.Windows.Forms.LinkLabel
$LnkActivity.Text = 'Show Activity log'
$LnkActivity.Location = [System.Drawing.Point]::new(704, 9)
$LnkActivity.Size = [System.Drawing.Size]::new(123, 22)
$LnkActivity.Anchor = 'Top, Right'
if (-not $HighContrast) {
    $LnkActivity.LinkColor = $Script:GuiTheme.Accent
    $LnkActivity.ActiveLinkColor = $Script:GuiTheme.Text
}
$StatusBar.Controls.Add($LnkActivity)
$Workspace.Controls.Add($StatusBar, 0, 2)
# ========================================
# ^^^^^ Progress, Current Status, and Activity Log ^^^^^
# ========================================

# ========================================
# MARK: Styling and Final Layout
# ========================================
# Single-line TextBox heights already follow the real DPI before the form auto-scales, so convert
# them back to 96-DPI design units; otherwise their frames are scaled twice and overlap labels.
$DesignDpiFactor = $Script:Form.CurrentAutoScaleDimensions.Height / $Script:Form.AutoScaleDimensions.Height
foreach ($InputControl in @($Script:TxtUser, $Script:TxtPass, $Script:TxtCustom, $Script:TxtFilter, $TxtUncheck, $Script:TxtLocation, $Script:TxtLogPath, $Script:TxtLog)) {
    $InputControl.BackColor = $Script:GuiTheme.Well
    $InputControl.ForeColor = $Script:GuiTheme.Text
    $InputControl.BorderStyle = 'FixedSingle'
    if (-not $HighContrast) {
        $InputBounds = $InputControl.Bounds
        if (-not $InputControl.Multiline -and $DesignDpiFactor -gt 1) {
            $InputBounds.Height = [int][Math]::Round($InputBounds.Height / $DesignDpiFactor)
        }
        $InputControl.BorderStyle = 'None'
        Add-MmsGuiFrame -Control $InputControl -Padding ([System.Windows.Forms.Padding]::new(6, 4, 6, 4)) -Bounds $InputBounds
    }
}
foreach ($List in @($Script:LvConf, $Script:LvSess)) {
    $List.BackColor = $Script:GuiTheme.Well
    $List.ForeColor = $Script:GuiTheme.Text
    $List.BorderStyle = 'FixedSingle'
    $List.HeaderBackColor = $Script:GuiTheme.Header
    $List.HeaderBorderColor = $Script:GuiTheme.Divider
    $List.OwnerDraw = -not $HighContrast
    if (-not $HighContrast) {
        $ListBounds = $List.Bounds
        $List.BorderStyle = 'None'
        Add-MmsGuiFrame -Control $List -Padding ([System.Windows.Forms.Padding]::new(4)) -Bounds $ListBounds
    }
}
if (-not $HighContrast) {
    foreach ($CheckBox in @($Script:ChkPast, $Script:ChkShowAll, $Script:ChkExclude, $Script:ChkRehash)) {
        $CheckBox.FlatStyle = 'Flat'
        $CheckBox.FlatAppearance.BorderColor = $Script:GuiTheme.Accent
        $CheckBox.FlatAppearance.CheckedBackColor = $Script:GuiTheme.Primary
    }
    $PrimaryButtons = @($Script:BtnSignIn, $Script:BtnQuery, $Script:BtnDlSelected)
    foreach ($Button in ($PrimaryButtons + @($Script:BtnDiscover, $Script:BtnAddConf, $BtnConfAll, $BtnConfNone, $BtnUncheck, $BtnSessAll, $BtnSessNone, $Script:BtnBrowse, $BtnOpenFolder, $Script:BtnDlAll, $Script:BtnCancel, $Script:BtnChangeLog))) {
        $IsPrimary = $Button -in $PrimaryButtons
        $Button.FlatStyle = 'Flat'
        $Button.UseVisualStyleBackColor = $false
        $Button.BackColor = if ($IsPrimary) { $Script:GuiTheme.Primary } else { $Script:GuiTheme.Button }
        $Button.FlatAppearance.BorderColor = if ($IsPrimary) { $Script:GuiTheme.Accent } else { $Script:GuiTheme.Border }
        $Button.FlatAppearance.MouseOverBackColor = if ($IsPrimary) { $Script:GuiTheme.PrimaryOver } else { $Script:GuiTheme.Hover }
        $Button.FlatAppearance.MouseDownBackColor = if ($IsPrimary) { $Script:GuiTheme.PrimaryDown } else { $Script:GuiTheme.Pressed }
        if ($Button -is [MmsWorkspaceV2.MmsWorkspaceButton]) {
            $Button.DisabledBackColor = $Script:GuiTheme.Well
            $Button.DisabledTextColor = $Script:GuiTheme.Muted
            $Button.DisabledBorderColor = $Script:GuiTheme.Border
        }
    }
}

$Layout.Controls.Add($GrpCreds, 0, 0)
$Layout.Controls.Add($Workspace, 1, 0)
$Script:Form.Controls.Add($Layout)
# Give each nested table its final bounds before it lays out anchored controls.
$Script:Form.ResumeLayout($true)
$Layout.ResumeLayout($true)
$Workspace.ResumeLayout($true)
# ========================================
# ^^^^^ Styling and Final Layout ^^^^^
# ========================================

# ==================================================
# ^^^^^ Build GUI ^^^^^
# ==================================================

# ==================================================
# MARK: Event Handlers
# ==================================================
<#
## Event Handlers
### Purpose
Connect controls to authentication, queries, visibility updates, downloads, and the window lifecycle.
### Authentication
Sign In verifies against the first checked conference or 2026atmoa. Only Authenticated
mode activates the credential; success clears HTTP/schedule caches but retains loaded
session objects. Editing username/password resets authentication and clears those caches.
Download buttons are disabled until verified Sign In, and disabled again on credential edits.
Every download job authenticates all distinct target conferences before writing session content.
### Query and Selection Workflows
Query Selected uses checked entries; Discover IDs performs discovery only. Manual queries
normalize/validate an ID, append only new entries, preserve other results, and check the entry.
Conference checks filter loaded sessions; session checks independently select download targets.
### Visibility and Lifecycle
Show past years changes visibility without network queries. Hiding non-manual past entries
clears their conference/session selections while retaining loaded objects. Form Shown displays
the catalog without starting the activity log. Cancel stops the active operation, including pending
HTTP work. Native window closing records shutdown and defers disposal until work unwinds;
there is no PowerShell FormClosing callback to invoke after its pipeline has stopped.
### Download Target Differences
Selected-session downloads use all checked session models, even outside the current filter.
Bulk conference downloads require checked accessible conferences, ignore the session text
filter, and display a confirmation before starting the shared download-job function.
#>

# ========================================
# MARK: In-Window Sign In
# ========================================
function Set-SignInButtonAppearance {
    param([bool]$SignedIn)

    $Button = $Script:BtnSignIn
    $Button.Text = if ($SignedIn) { 'Signed In' } else { 'Sign In' }
    if ($HighContrast) { return }

    $Button.BackColor = if ($SignedIn) { $Script:GuiTheme.SignedIn } else { $Script:GuiTheme.Primary }
    $Button.ForeColor = if ($SignedIn) { $Script:GuiTheme.SignedText } else { $Script:GuiTheme.Text }
    $Button.FlatAppearance.BorderColor = if ($SignedIn) { $Script:GuiTheme.SignedIn } else { $Script:GuiTheme.Accent }
    $Button.FlatAppearance.MouseOverBackColor = if ($SignedIn) { $Script:GuiTheme.SignedOver } else { $Script:GuiTheme.PrimaryOver }
    $Button.FlatAppearance.MouseDownBackColor = if ($SignedIn) { $Script:GuiTheme.SignedDown } else { $Script:GuiTheme.PrimaryDown }
}

# Verify credentials for one conference; public fallback is not considered successful sign-in.
$Script:BtnSignIn.Add_Click({
        if ($Script:IsBusy) { return }
        $NewCredential = Get-CurrentCredential
        if (-not $NewCredential) {
            Set-Status -Text 'Enter a username and password.'
            return
        }
        Sync-ConferenceChecks
        $SignInConf = @($Script:ConferenceCatalog | Where-Object { $_.Checked } | Select-Object -First 1)[0]
        if (-not $SignInConf) { $SignInConf = Get-ConferenceInfo -ConfId '2026atmoa' }
        $Script:CancelRequested = $false
        Set-UiBusy -Busy $true
        try {
            Set-Status -Text ('Signing in to ' + $SignInConf.Name + ' ...')
            $Connect = Connect-SchedConference -ConfId $SignInConf.Id -Type $SignInConf.Type -Credential $NewCredential
            if (Test-CancellationRequested) { Set-Status -Text 'Sign-in cancelled.'; return }
            if ($Connect.Success -and $Connect.Mode -eq 'Authenticated') {
                $Script:Credential = $NewCredential
                $Script:Sessions.Clear()
                $Script:EventCache.Clear()
                Set-SignInButtonAppearance -SignedIn $true
                Set-Status -Text ('Signed in to ' + $SignInConf.Name + ' as ' + $NewCredential.UserName)
                Write-Log -Message ('Sign-in verified for ' + $SignInConf.Id)
            }
            else {
                $Script:Sessions.Remove($SignInConf.Id)
                Set-Status -Text ('Sign-in not verified for ' + $SignInConf.Name + ': ' + $Connect.Message)
            }
        }
        catch {
            Set-Status -Text ('Sign-in error: ' + $_.Exception.Message)
        }
        finally {
            Set-UiBusy -Busy $false
        }
    })
# ========================================
# ^^^^^ In-Window Sign In ^^^^^
# ========================================

# ========================================
# MARK: Credential Edits
# ========================================
# Reset the credential/button and request caches without discarding the loaded session inventory.
$CredentialChanged = {
    $Script:Credential = $null
    $Script:Sessions.Clear()
    $Script:EventCache.Clear()
    Set-SignInButtonAppearance -SignedIn $false
    $Script:BtnDlSelected.Enabled = $false
    $Script:BtnDlAll.Enabled = $false
}
$Script:TxtUser.Add_TextChanged($CredentialChanged)
$Script:TxtPass.Add_TextChanged($CredentialChanged)
# ========================================
# ^^^^^ Credential Edits ^^^^^
# ========================================

# ========================================
# MARK: Query Selected Conferences and Discover IDs
# ========================================
# Keep explicit schedule queries separate from candidate discovery to avoid automatic bulk requests.
$Script:BtnQuery.Add_Click({ Invoke-ConferenceDiscovery -SelectedOnly })
$Script:BtnDiscover.Add_Click({ Invoke-ConferenceDiscovery -DiscoverOnly })
# ========================================
# ^^^^^ Query Selected Conferences and Discover IDs ^^^^^
# ========================================

# ========================================
# MARK: Query a Manual Conference
# ========================================
# Refresh only this ID; keep the existing catalog order and other conferences' loaded sessions.
$Script:BtnAddConf.Add_Click({
        if ($Script:IsBusy) { return }
        $NewId = $Script:TxtCustom.Text.Trim().ToLower()
        if ($NewId -notmatch '^[a-z0-9]+$') {
            [void][System.Windows.Forms.MessageBox]::Show('Conference IDs may only contain letters and numbers (for example 2027atmoa).', 'MMS Session Downloader', 'OK', 'Warning')
            return
        }
        $Conf = Get-ConferenceInfo -ConfId $NewId
        if (-not $Conf) {
            $Conf = New-ConferenceEntry -Id $NewId -Name ('MMS ' + $NewId + ' (manual)') -Type 'Discovered'
            # Assign the current year to new yearless IDs; the Manual flag separately overrides visibility.
            if ($Conf.Year -eq 0) { $Conf.Year = (Get-Date).Year }
            $Script:ConferenceCatalog.Add($Conf)
        }
        $Conf.Manual = $true
        Sync-ConferenceChecks
        $Conf.Checked = $true
        foreach ($Item in $Script:LvConf.Items) {
            if ($Item.Tag.Id -eq $NewId) { $Item.Checked = $true }
        }
        $Script:TxtCustom.Text = ''

        Set-UiBusy -Busy $true
        try {
            $Script:CancelRequested = $false
            for ($Index = $Script:SessionList.Count - 1; $Index -ge 0; $Index--) {
                if ($Script:SessionList[$Index].ConfId -eq $NewId) { $Script:SessionList.RemoveAt($Index) }
            }
            Test-ConferenceAccess -Conf $Conf -Credential $Script:Credential
            Update-ConferenceListView
            Update-SessionListView
            Set-Status -Text ($NewId + ': ' + $Conf.Access)
        }
        finally {
            Set-UiBusy -Busy $false
        }
    })
# ========================================
# ^^^^^ Query a Manual Conference ^^^^^
# ========================================

# ========================================
# MARK: Conference Selection and Availability
# ========================================
# Checkbox changes update the loaded-session display; they do not query Sched by themselves.
$Script:LvConf.Add_ItemChecked({
        if ($Script:SuppressEvents) { return }
        Sync-ConferenceChecks
        Update-SessionListView
    })

$BtnConfAll.Add_Click({
        $Script:SuppressEvents = $true
        foreach ($Item in $Script:LvConf.Items) { $Item.Checked = $true }
        $Script:SuppressEvents = $false
        Sync-ConferenceChecks
        Update-SessionListView
    })

$BtnConfNone.Add_Click({
        $Script:SuppressEvents = $true
        foreach ($Item in $Script:LvConf.Items) { $Item.Checked = $false }
        $Script:SuppressEvents = $false
        Sync-ConferenceChecks
        Update-SessionListView
    })

$Script:ChkShowAll.Add_CheckedChanged({ Update-ConferenceListView })
# ========================================
# ^^^^^ Conference Selection and Availability ^^^^^
# ========================================

# ========================================
# MARK: Past Conference Visibility
# ========================================
# Toggle display only; retain past results and preserve manually queried entries and their selections.
$Script:ChkPast.Add_CheckedChanged({
        if ($Script:ChkPast.Checked) {
            # Redisplay older catalog/session objects without querying or refreshing their schedules.
            Update-ConferenceListView
            Update-SessionListView
        }
        else {
            # Clear selections for year-hidden non-manual conferences/sessions, keeping loaded results.
            $Script:SuppressEvents = $true
            foreach ($Item in $Script:LvConf.Items) {
                if (Test-IsHiddenConference -Conf $Item.Tag) { $Item.Checked = $false }
            }
            foreach ($Item in $Script:LvSess.Items) {
                $ItemConf = Get-ConferenceInfo -ConfId $Item.Tag.ConfId
                if ($ItemConf -and (Test-IsHiddenConference -Conf $ItemConf)) { $Item.Checked = $false }
            }
            $Script:SuppressEvents = $false
            Sync-ConferenceChecks
            Sync-SessionChecks
            foreach ($Sess in $Script:SessionList) {
                $SessConf = Get-ConferenceInfo -ConfId $Sess.ConfId
                if ($SessConf -and (Test-IsHiddenConference -Conf $SessConf)) { $Sess.Checked = $false }
            }
            Update-ConferenceListView
            Update-SessionListView
            Set-Status -Text 'Past years hidden. Their results are kept.'
        }
    })
# ========================================
# ^^^^^ Past Conference Visibility ^^^^^
# ========================================

# ========================================
# MARK: Session Filtering and Selection
# ========================================
# Text changes only filter display; Select All Shown checks visible rows and Clear Selection clears all.
$Script:TxtFilter.Add_TextChanged({ Update-SessionListView })

$BtnUncheck.Add_Click({
        $Terms = @($TxtUncheck.Text.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($Terms.Count -eq 0) {
            Set-Status -Text 'Enter one or more session title terms, separated by commas.'
            return
        }

        Sync-SessionChecks
        $UncheckedCount = 0
        foreach ($Sess in $Script:SessionList) {
            if (-not $Sess.Checked) { continue }
            foreach ($Term in $Terms) {
                if ($Sess.Title.IndexOf($Term, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                    $Sess.Checked = $false
                    $UncheckedCount++
                    break
                }
            }
        }

        # Keep visible rows in sync so the list refresh cannot restore their old checks.
        $Script:SuppressEvents = $true
        try {
            foreach ($Item in $Script:LvSess.Items) {
                if ($Item.Checked -and -not $Item.Tag.Checked) { $Item.Checked = $false }
            }
        }
        finally { $Script:SuppressEvents = $false }

        Update-SessionListView
        if ($UncheckedCount -eq 0) {
            Set-Status -Text 'No checked session titles matched.'
        }
        else {
            Set-Status -Text ('Unchecked {0} matching session(s).' -f $UncheckedCount)
        }
    })

$Script:LvSess.Add_ItemChecked({
        if ($Script:SuppressEvents) { return }
        $_.Item.Tag.Checked = [bool]$_.Item.Checked
        $SelectedCount = @($Script:SessionList | Where-Object { $_.Checked }).Count
        $Script:LblSessCount.Text = 'Showing {0} of {1} session(s) | {2} selected' -f $Script:LvSess.Items.Count, $Script:SessionList.Count, $SelectedCount
    })

$BtnSessAll.Add_Click({
        $Script:SuppressEvents = $true
        foreach ($Item in $Script:LvSess.Items) { $Item.Checked = $true }
        $Script:SuppressEvents = $false
        Update-SessionListView
    })

$BtnSessNone.Add_Click({
        foreach ($Sess in $Script:SessionList) { $Sess.Checked = $false }
        $Script:SuppressEvents = $true
        foreach ($Item in $Script:LvSess.Items) { $Item.Checked = $false }
        $Script:SuppressEvents = $false
        Update-SessionListView
    })
# ========================================
# ^^^^^ Session Filtering and Selection ^^^^^
# ========================================

# ========================================
# MARK: Activity Log Visibility
# ========================================
$LnkActivity.Add_LinkClicked({
        if (-not $LowerSplit.Panel2Collapsed) {
            $Script:ActivityHeight = $LowerSplit.Panel2.Height
            $MainSplit.Panel2MinSize = $LowerSplit.Panel1MinSize
            $LowerSplit.Panel2Collapsed = $true
            $MainSplit.SplitterDistance += $Script:ActivityHeight + $LowerSplit.SplitterWidth
            $LnkActivity.Text = 'Show Activity log'
            return
        }

        if (-not $Script:LogFile) {
            if (-not $Script:DownloadFolderChosen) {
                Set-Status -Text 'Use Browse to choose a download folder before starting the activity log.'
                return
            }
            try {
                $Folder = $Script:TxtLocation.Text.Trim()
                $Path = Join-Path -Path $Folder -ChildPath ($Script:RunStamp + '-MMS-Download-Log.txt')
                $Suffix = 2
                while ($true) {
                    try {
                        $Stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write)
                        $Stream.Dispose()
                        break
                    }
                    catch [System.IO.IOException] {
                        if (-not [System.IO.File]::Exists($Path)) { throw }
                        $Path = Join-Path -Path $Folder -ChildPath ('{0}-MMS-Download-Log-{1}.txt' -f $Script:RunStamp, $Suffix++)
                    }
                }
            }
            catch {
                [void][System.Windows.Forms.MessageBox]::Show($Script:Form, ('Unable to start the activity log: ' + $_.Exception.Message), 'Activity Log', 'OK', 'Error')
                return
            }
            $Script:LogFile = $Path
            $Script:TxtLogPath.Text = $Path
        }

        $DownloadHeight = $LowerSplit.Height
        $RequestedDistance = $MainSplit.SplitterDistance - $Script:ActivityHeight - $LowerSplit.SplitterWidth
        $MainSplit.SplitterDistance = [Math]::Max($MainSplit.Panel1MinSize, $RequestedDistance)
        $MainSplit.Panel2MinSize = $LowerSplit.Panel1MinSize + $LowerSplit.SplitterWidth + $LowerSplit.Panel2MinSize
        $LowerSplit.Panel2Collapsed = $false
        $LowerSplit.SplitterDistance = [Math]::Min($DownloadHeight, $LowerSplit.Height - $LowerSplit.Panel2MinSize - $LowerSplit.SplitterWidth)
        $LnkActivity.Text = 'Hide Activity log'
        if ($Script:TxtLog.TextLength -eq 0) { Write-Log -Message ('Activity logging started. Log file: ' + $Script:LogFile) }
    })
# ========================================
# ^^^^^ Activity Log Visibility ^^^^^
# ========================================

# ========================================
# MARK: Change Activity Log
# ========================================
$Script:BtnChangeLog.Add_Click({
        if ($Script:IsBusy) { return }
        $Dialog = New-Object -TypeName System.Windows.Forms.SaveFileDialog
        try {
            $Dialog.Title = 'Choose a new activity log (the timestamp prefix is kept)'
            $Dialog.InitialDirectory = [System.IO.Path]::GetDirectoryName($Script:LogFile)
            $Dialog.FileName = [System.IO.Path]::GetFileName($Script:LogFile)
            $Dialog.Filter = 'Text logs (*.txt)|*.txt|All files (*.*)|*.*'
            $Dialog.DefaultExt = 'txt'
            $Dialog.CheckPathExists = $true
            $Dialog.OverwritePrompt = $false
            $Dialog.RestoreDirectory = $true
            if ($Dialog.ShowDialog($Script:Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                Set-ActivityLogPath -Path $Dialog.FileName
            }
        }
        catch {
            [void][System.Windows.Forms.MessageBox]::Show($Script:Form, ('Unable to change the activity log: ' + $_.Exception.Message), 'Activity Log', 'OK', 'Error')
        }
        finally { $Dialog.Dispose() }
    })
# ========================================
# ^^^^^ Change Activity Log ^^^^^
# ========================================

# ========================================
# MARK: Browse and Open Download Folder
# ========================================
# Browse selects a base content destination; Open Folder requires an already existing directory.
$Script:TxtLocation.Add_TextChanged({ $Script:DownloadFolderChosen = $false })
$Script:BtnBrowse.Add_Click({
        $Dialog = New-Object -TypeName System.Windows.Forms.FolderBrowserDialog
        try {
            $Dialog.Description = 'Select the base download folder'
            if (Test-Path -LiteralPath $Script:TxtLocation.Text -PathType Container) { $Dialog.SelectedPath = $Script:TxtLocation.Text }
            if ($Dialog.ShowDialog($Script:Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $Script:TxtLocation.Text = $Dialog.SelectedPath
                $Script:DownloadFolderChosen = $true
            }
        }
        finally { $Dialog.Dispose() }
    })

$BtnOpenFolder.Add_Click({
        $FolderPath = $Script:TxtLocation.Text.Trim()
        if (Test-Path -Path $FolderPath) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $FolderPath + '"') }
        else { [void][System.Windows.Forms.MessageBox]::Show('The download folder does not exist yet.', 'MMS Session Downloader', 'OK', 'Information') }
    })
# ========================================
# ^^^^^ Browse and Open Download Folder ^^^^^
# ========================================

# ========================================
# MARK: Download Selected Sessions
# ========================================
# Collect all checked session models, including selections outside the current display filter.
$Script:BtnDlSelected.Add_Click({
        if ($Script:IsBusy) { return }

        Sync-SessionChecks
        $Targets = @($Script:SessionList | Where-Object { $_.Checked })
        if ($Targets.Count -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show('No sessions are checked. Check the sessions you want in the Sessions list.', 'MMS Session Downloader', 'OK', 'Information')
            return
        }
        Start-SessionDownload -Targets $Targets
    })
# ========================================
# ^^^^^ Download Selected Sessions ^^^^^
# ========================================

# ========================================
# MARK: Download All Sessions of Checked Conferences
# ========================================
# Collect loaded sessions from eligible checked conferences and require bulk-download confirmation.
$Script:BtnDlAll.Add_Click({
        if ($Script:IsBusy) { return }

        $Confs = @(Get-CheckedConferences)
        if ($Confs.Count -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show('Check at least one accessible conference first.', 'MMS Session Downloader', 'OK', 'Information')
            return
        }

        $ConfIds = @{}
        foreach ($Conf in $Confs) { $ConfIds[$Conf.Id] = $true }
        $Targets = @($Script:SessionList | Where-Object { $ConfIds.ContainsKey($_.ConfId) })

        if ($Targets.Count -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show('No sessions were found for the checked conferences.', 'MMS Session Downloader', 'OK', 'Information')
            return
        }

        $Answer = [System.Windows.Forms.MessageBox]::Show(('Download ALL files for {0} session(s) across {1} conference(s)?' -f $Targets.Count, $Confs.Count), 'MMS Session Downloader', 'YesNo', 'Question')
        if ($Answer -eq 'Yes') { Start-SessionDownload -Targets $Targets }
    })
# ========================================
# ^^^^^ Download All Sessions of Checked Conferences ^^^^^
# ========================================

# ========================================
# MARK: Cancel Active Operation
# ========================================
# Stop active work, including the cancellable request worker, while keeping the main window open.
$Script:BtnCancel.Add_Click({
        $Script:CancelRequested = $true
        Write-Log -Message 'Cancel requested. Stopping after the current operation ...' -Level 'WARN'
    })
# ========================================
# ^^^^^ Cancel Active Operation ^^^^^
# ========================================

# ========================================
# MARK: Initial Form Display
# ========================================
# Native form closing tracks shutdown without invoking a stopped PowerShell pipeline.

# On initial display, show the preloaded catalog without logging, authentication, or network queries.
$Script:Form.Add_Shown({
        Set-MmsTitleBarTheme -Form $Script:Form
        Update-ConferenceListView
        $Script:Form.Activate()
        Set-Status -Text 'Public content'
    })
# ========================================
# ^^^^^ Initial Form Display ^^^^^
# ========================================

# ==================================================
# ^^^^^ Event Handlers ^^^^^
# ==================================================

# ==================================================
# MARK: Launch GUI
# ==================================================
<#
## Launch GUI
### Purpose
Start the main form's modal message loop after all controls and event handlers are ready.
### Startup Behavior
`ShowDialog()` raises the Shown handler, which displays the catalog and Public content
status. No legacy credential prompt, conference discovery, or schedule query is called here.
Authentication and requests occur only when their corresponding main-window actions run.
### Cleanup
The modal loop is protected by try/finally and treats PipelineStoppedException as shutdown.
Dispose the form even if execution is interrupted. Native closing defers disposal while an
operation is active, allowing request/partial-file cleanup to unwind before the dialog exits.
This section does not start exports; cancelled download jobs skip their result export.
#>
try {
    [void]$Script:Form.ShowDialog()
}
catch [System.Management.Automation.PipelineStoppedException] {
}
finally {
    $Script:CancelRequested = $true
    if ($Script:Form -and -not $Script:Form.IsDisposed) { $Script:Form.Dispose() }
}
# ==================================================
# ^^^^^ Launch GUI ^^^^^
# ==================================================

