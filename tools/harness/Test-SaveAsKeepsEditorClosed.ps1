# Does saving the workbook under a new name leave a CLOSED editor closed? (#190)
#
# The report: the editor's window was closed, F12 saved the file under another name in Excel,
# and the editor came back a second after the save. The mechanism needs the Immediate panel
# showing, because that keeps the host's poll alive behind a closed editor: the poll publishes
# the tab list, the save has renamed every tab in it, the page asks for one to be activated,
# and showing a native pane shows the editor's whole window.
#
# So this brings the Immediate panel forward, closes the editor the way the X does
# (WM_SYSCOMMAND SC_CLOSE - the message IS the gesture, so it cannot go through the api), saves
# the workbook as a new file through Excel's own object model, which is where F12 ends, and
# reads whether the editor's frame is visible afterwards. Then it reopens the editor, so the
# session is left as usable as it was found.
#
# IT RENAMES THE SESSION'S WORKBOOK: the file is saved to the temp folder under a new name and
# Excel holds that one from then on. Run it on a session nothing else needs afterwards. The
# gate runs it last, behind Test-CloseVbe.ps1, for that reason.
#
# Seen to fail before trusting it: against the build without the fix it prints
# "frame became visible 1 s after the save" and RESULT: FAIL (2026-12-03).
param(
    # The Excel to drive. Defaults to XLIDE_PID, then to the one live session.
    [int] $ProcessId = 0,

    # How long to watch the closed editor after the save. The reopen took one second.
    [int] $WatchSeconds = 8
)
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'XlideApi.psm1') -Force

Add-Type -Namespace Xlide -Name SaveAsClosed -MemberDefinition @'
[DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
[DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr h, EnumProc cb, IntPtr l);
[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, System.Text.StringBuilder s, int m);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
[DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
[DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] out object window);
public delegate bool EnumProc(IntPtr h, IntPtr l);

// OBJID_NATIVEOM: a worksheet window hands back the workbook window, and its Application is the
// one belonging to THIS process - which the running object table cannot promise.
const uint NativeObjectModel = 0xFFFFFFF0u;

public static object WorkbookWindowOf(int processId)
{
    IntPtr sheet = IntPtr.Zero;

    EnumWindows((h, l) =>
    {
        int owner;
        GetWindowThreadProcessId(h, out owner);
        if (owner != processId) { return true; }

        EnumChildWindows(h, (child, l2) =>
        {
            var name = new System.Text.StringBuilder(128);
            GetClassNameW(child, name, 128);
            if (name.ToString() == "EXCEL7") { sheet = child; return false; }
            return true;
        }, IntPtr.Zero);

        return sheet == IntPtr.Zero;
    }, IntPtr.Zero);

    if (sheet == IntPtr.Zero) { return null; }

    var dispatch = new Guid("00020400-0000-0000-C000-000000000046");
    object window;
    return AccessibleObjectFromWindow(sheet, NativeObjectModel, ref dispatch, out window) == 0 ? window : null;
}

public static IntPtr FrameOf(int processId)
{
    IntPtr found = IntPtr.Zero;
    EnumWindows((h, l) =>
    {
        int owner;
        GetWindowThreadProcessId(h, out owner);
        if (owner != processId) { return true; }
        var name = new System.Text.StringBuilder(128);
        GetClassNameW(h, name, 128);
        if (name.ToString() == "wndclass_desked_gsk") { found = h; return false; }
        return true;
    }, IntPtr.Zero);
    return found;
}
'@

if ($ProcessId -eq 0 -and $env:XLIDE_PID) { $ProcessId = [int]$env:XLIDE_PID }
$door = if ($ProcessId -ne 0) { Get-XlideApi -ProcessId $ProcessId } else { Get-XlideApi }
$ProcessId = [int]$door.Pid
"excel $ProcessId"

$frame = [Xlide.SaveAsClosed]::FrameOf($ProcessId)
if ($frame -eq [IntPtr]::Zero) { throw "No editor frame in Excel $ProcessId." }
if (-not [Xlide.SaveAsClosed]::IsWindowVisible($frame)) { throw 'The editor must be open to start with; this closes it itself.' }

# The Immediate panel forward: its mirror is what keeps the poll running behind a closed editor.
$shown = Invoke-RestMethod "$($door.Base)/eval" -Method Post -Body 'xlideBridge.shell.showImmediate(); "shown"' -TimeoutSec 15
"immediate panel: $(($shown | ConvertTo-Json -Compress -Depth 4))"
Start-Sleep -Seconds 1

$window = [Xlide.SaveAsClosed]::WorkbookWindowOf($ProcessId)
if ($null -eq $window) { throw "Could not reach Excel $ProcessId through its window." }
$excel = $window.Application
$book = $excel.ActiveWorkbook
$target = Join-Path ([IO.Path]::GetTempPath()) ("xlide-saveas-{0}.xlsm" -f [Guid]::NewGuid().ToString('N').Substring(0, 8))
$reopened = $false
$cameBack = $false

try {
    # WM_SYSCOMMAND, SC_CLOSE: the developer's click on the X.
    [void][Xlide.SaveAsClosed]::SendMessage($frame, 0x0112, [IntPtr]0xF060, [IntPtr]::Zero)
    Start-Sleep -Seconds 3
    if ([Xlide.SaveAsClosed]::IsWindowVisible($frame)) { throw 'The editor did not close.' }
    'editor closed'

    $was = $book.Name
    $excel.DisplayAlerts = $false
    try {
        # 52: xlOpenXMLWorkbookMacroEnabled.
        $book.SaveAs($target, 52)
    }
    finally {
        $excel.DisplayAlerts = $true
    }
    "saved '$was' as '$($book.Name)'"

    for ($second = 1; $second -le $WatchSeconds; $second++) {
        Start-Sleep -Seconds 1
        if ([Xlide.SaveAsClosed]::IsWindowVisible($frame)) {
            "frame became visible $second s after the save"
            $reopened = $true
            break
        }
    }

    if (-not $reopened) { "frame still closed $WatchSeconds s after the save" }

    # Left as found: the editor open again, through Excel's own button.
    if (-not [Xlide.SaveAsClosed]::IsWindowVisible($frame)) {
        & (Join-Path $PSScriptRoot 'Open-VbeEditor.ps1') -Excel $excel
        Start-Sleep -Seconds 4
    }
    $cameBack = [Xlide.SaveAsClosed]::IsWindowVisible($frame)
    "editor open again when asked for: $cameBack"
}
finally {
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($window)
}

$alive = [bool](Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)
"excel alive=$alive"

if (-not $reopened -and $cameBack -and $alive) {
    'RESULT: PASS - a Save As left the closed editor closed, and it opened again when asked'
}
else {
    'RESULT: FAIL - ' + $(if ($reopened) { 'the Save As reopened the editor' }
        elseif (-not $alive) { 'Excel did not survive' }
        else { 'the editor would not open again afterwards' })
    exit 1
}
