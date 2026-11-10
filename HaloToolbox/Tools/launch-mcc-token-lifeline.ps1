param(
    [string]$MccRoot = "",
    [int]$TimeoutMinutes = 45,
    [string]$ToolboxRoot = ""
)

$ErrorActionPreference = 'Stop'
$appData = [Environment]::GetFolderPath('LocalApplicationData')
$toolboxRoot = if ([string]::IsNullOrWhiteSpace($ToolboxRoot)) { Join-Path $appData 'HaloMCCToolbox' } else { $ToolboxRoot }
$logPath = Join-Path $toolboxRoot 'RejoinFix\rejoin-fix.log'
$scriptLog = Join-Path $toolboxRoot 'mcc-token-lifeline.log'
$settingsKey = 'HKCU:\Software\HaloMCCToolbox'
New-Item -ItemType Directory -Path $toolboxRoot -Force | Out-Null

function Write-RunLog([string]$Message) {
    $line = "[{0:yyyy-MM-dd HH:mm:ss}] {1}" -f (Get-Date), $Message
    Add-Content -LiteralPath $scriptLog -Value $line
    Write-Host $line
}

function Test-NewXstsRefreshSuccess([DateTime]$After) {
    $xstsTime = $null
    $authorizationTime = $null
    foreach ($line in (Get-Content -LiteralPath $logPath -ErrorAction SilentlyContinue)) {
        if ($line -notmatch '^\[(?<when>\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})\]') { continue }
        $eventTime = [DateTime]::ParseExact($Matches.when, 'yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
        if ($eventTime -lt $After) { continue }
        if ($line -match '\[xsts-probe\].*HTTP 200; XSTS issuance response observed; token_present=True; NotAfter=[^;]+; authorization_match=(yes|pending)') {
            $xstsTime = $eventTime
        }
        if ($line -match '\[smartmatch\] Saved encrypted population authorization from ') {
            $authorizationTime = $eventTime
        }
    }
    return ($null -ne $xstsTime -and $null -ne $authorizationTime)
}

function Restore-AppIdMarkers {
    foreach ($backup in $script:appIdMarkerBackups) {
        try {
            if ($backup.Existed) {
                [IO.File]::WriteAllText($backup.Path, $backup.Content)
            } elseif (Test-Path -LiteralPath $backup.Path) {
                Remove-Item -LiteralPath $backup.Path -Force
            }
        } catch { Write-RunLog "Could not restore app-id marker '$($backup.Path)': $($_.Exception.Message)" }
    }
}

function Get-LaunchedMccProcesses([DateTime]$After) {
    @(Get-Process -Name 'MCC-Win64-Shipping' -ErrorAction SilentlyContinue | Where-Object {
        try { $_.StartTime -ge $After } catch { $false }
    })
}

function Invoke-MccTreeKill([int]$ProcessId) {
    $taskkill = Join-Path $env:WINDIR 'System32\taskkill.exe'
    $previousErrorActionPreference = $ErrorActionPreference
    try {
        # taskkill writes a normal diagnostic to stderr when a process exits
        # between enumeration and the kill request. Do not let that race turn
        # an otherwise successful refresh into a PowerShell terminating error.
        $ErrorActionPreference = 'Continue'
        $output = & $taskkill /PID $ProcessId /T /F 2>&1
        $exitCode = $LASTEXITCODE
        return [pscustomobject]@{ ExitCode = $exitCode; Output = (($output | ForEach-Object { [string]$_ }) -join ' ') }
    } finally {
        $ErrorActionPreference = $previousErrorActionPreference
    }
}

function Stop-LaunchedMccProcesses([DateTime]$After, [int]$RootProcessId) {
    # Kill the root with its descendants first. MCC can hand off work to a
    # child process, so closing the main window or stopping just this PID can
    # leave the game running.
    $root = Get-Process -Id $RootProcessId -ErrorAction SilentlyContinue
    if ($root) {
        $result = Invoke-MccTreeKill -ProcessId $RootProcessId
        Start-Sleep -Milliseconds 300
        if (Get-Process -Id $RootProcessId -ErrorAction SilentlyContinue) {
            Write-RunLog "MCC root PID $RootProcessId remains after the first tree-kill attempt (exit $($result.ExitCode)): $($result.Output)"
        } else {
            Write-RunLog "MCC process tree terminated at root PID $RootProcessId (taskkill exit $($result.ExitCode))."
        }
    }

    # Sweep every MCC executable started by this run, including replacement
    # instances that are not descendants of the first process.
    for ($attempt = 0; $attempt -lt 10; $attempt++) {
        $remaining = @(Get-LaunchedMccProcesses -After $After)
        if ($remaining.Count -eq 0) { break }
        foreach ($item in $remaining) {
            if (-not (Get-Process -Id $item.Id -ErrorAction SilentlyContinue)) { continue }
            $result = Invoke-MccTreeKill -ProcessId $item.Id
            Start-Sleep -Milliseconds 200
            if (Get-Process -Id $item.Id -ErrorAction SilentlyContinue) {
                Write-RunLog "MCC PID $($item.Id) remains after tree-kill attempt (exit $($result.ExitCode)): $($result.Output)"
            } else {
                Write-RunLog "Verified MCC PID $($item.Id) terminated (taskkill exit $($result.ExitCode))."
            }
        }
        Start-Sleep -Milliseconds 500
    }

    $remaining = @(Get-LaunchedMccProcesses -After $After)
    if ($remaining.Count -gt 0) {
        $ids = ($remaining | ForEach-Object { $_.Id }) -join ', '
        throw "MCC process cleanup failed; still running PID(s): $ids."
    }
    Write-RunLog 'Verified that all MCC processes launched by this run have exited.'
}

if ([string]::IsNullOrWhiteSpace($MccRoot)) {
    try { $MccRoot = [string](Get-ItemProperty -Path $settingsKey -Name MccInstallationPath -ErrorAction Stop).MccInstallationPath } catch { }
}
if ([string]::IsNullOrWhiteSpace($MccRoot)) {
    $MccRoot = 'C:\Program Files (x86)\Steam\steamapps\common\Halo The Master Chief Collection'
}
$MccRoot = [IO.Path]::GetFullPath($MccRoot)
$mccExe = Join-Path $MccRoot 'MCC\Binaries\Win64\MCC-Win64-Shipping.exe'
$win64Root = Split-Path -Parent $mccExe

if (-not (Test-Path -LiteralPath $mccExe -PathType Leaf)) {
    throw "Steam MCC executable not found at '$mccExe'. Pass -MccRoot with the Steam MCC install folder."
}
if (-not (Test-Path -LiteralPath $logPath -PathType Leaf)) {
    throw "Toolbox capture log not found at '$logPath'. Start the Toolbox proxy before launching MCC."
}
$runningMcc = Get-Process -Name 'MCC-Win64-Shipping' -ErrorAction SilentlyContinue
if ($runningMcc) {
    $message = "MCC is already running (PID $($runningMcc[0].Id)). Close it first so the lifeline can track and close the instance it launches."
    Write-RunLog "ERROR: $message"
    throw $message
}

# Match the Toolbox no-EAC launch path. Restore the original markers after MCC exits.
$script:appIdMarkerBackups = @()
try {
    foreach ($markerPath in @((Join-Path $MccRoot 'steam_appid.txt'), (Join-Path $win64Root 'steam_appid.txt'))) {
        $existed = Test-Path -LiteralPath $markerPath -PathType Leaf
        $content = if ($existed) { [IO.File]::ReadAllText($markerPath) } else { '' }
        $script:appIdMarkerBackups += [pscustomobject]@{ Path = $markerPath; Existed = $existed; Content = $content }
        [IO.File]::WriteAllText($markerPath, '976730')
    }
} catch {
    Restore-AppIdMarkers
    throw
}

if (-not ('MccTokenLifeline.Native' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Threading;

namespace MccTokenLifeline {
    public static class Native {
        [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr insertAfter, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int command);
        [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern void keybd_event(byte virtualKey, byte scanCode, uint flags, UIntPtr extraInfo);

        public static bool FocusAndPressEnter(IntPtr hWnd) {
            if (hWnd == IntPtr.Zero) return false;
            ShowWindow(hWnd, 1);
            BringWindowToTop(hWnd);
            bool focused = SetForegroundWindow(hWnd);
            System.Threading.Thread.Sleep(500);
            keybd_event(0x0D, 0, 0, UIntPtr.Zero); // Enter down
            keybd_event(0x0D, 0, 2, UIntPtr.Zero); // Enter up
            return focused;
        }
    }

    [ComImport, Guid("BCDE0395-E52F-467C-8E3D-C4579291692E")]
    public class DeviceEnumeratorComObject { }

    [ComImport, Guid("A95664D2-9614-4F35-A746-DE8DB63617E6"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IDeviceEnumerator {
        int EnumAudioEndpoints(int flow, int mask, out object devices);
        int GetDefaultAudioEndpoint(int flow, int role, out IDevice device);
        int GetDevice([MarshalAs(UnmanagedType.LPWStr)] string id, out IDevice device);
        int RegisterEndpointNotificationCallback(IntPtr callback);
        int UnregisterEndpointNotificationCallback(IntPtr callback);
    }

    [ComImport, Guid("D666063F-1587-4E43-81F1-B948E807363F"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IDevice {
        int Activate(ref Guid iid, int context, IntPtr parameters, [MarshalAs(UnmanagedType.IUnknown)] out object instance);
        int OpenPropertyStore(int access, out object properties);
        int GetId([MarshalAs(UnmanagedType.LPWStr)] out string id);
        int GetState(out int state);
    }

    [ComImport, Guid("77AA99A0-1BD6-484F-8BC7-2C654C9A9B6F"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface ISessionManager2 {
        int GetAudioSessionControl(ref Guid sessionId, uint flags, out object control);
        int GetSimpleAudioVolume(ref Guid sessionId, uint flags, out object volume);
        int GetSessionEnumerator(out ISessionEnumerator sessions);
        int RegisterSessionNotification(IntPtr notification);
        int UnregisterSessionNotification(IntPtr notification);
        int RegisterDuckNotification([MarshalAs(UnmanagedType.LPWStr)] string sessionId, IntPtr notification);
        int UnregisterDuckNotification(IntPtr notification);
    }

    [ComImport, Guid("E2F5BB11-0570-40CA-ACDD-3AA01277DEE8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface ISessionEnumerator {
        int GetCount(out int count);
        int GetSession(int index, out ISessionControl control);
    }

    [ComImport, Guid("BFB7FF88-7239-4FC9-8FA2-07C950BE9C6D"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface ISessionControl {
        int GetState(out int state);
        int GetDisplayName([MarshalAs(UnmanagedType.LPWStr)] out string name);
        int SetDisplayName([MarshalAs(UnmanagedType.LPWStr)] string name, ref Guid context);
        int GetIconPath([MarshalAs(UnmanagedType.LPWStr)] out string path);
        int SetIconPath([MarshalAs(UnmanagedType.LPWStr)] string path, ref Guid context);
        int GetGroupingParam(out Guid grouping);
        int SetGroupingParam(ref Guid grouping, ref Guid context);
        int RegisterAudioSessionNotification(IntPtr notification);
        int UnregisterAudioSessionNotification(IntPtr notification);
    }

    [ComImport, Guid("BFB7FF88-7239-4FC9-8FA2-07C950BE9C6D"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface ISessionControl2 {
        int GetState(out int state);
        int GetDisplayName([MarshalAs(UnmanagedType.LPWStr)] out string name);
        int SetDisplayName([MarshalAs(UnmanagedType.LPWStr)] string name, ref Guid context);
        int GetIconPath([MarshalAs(UnmanagedType.LPWStr)] out string path);
        int SetIconPath([MarshalAs(UnmanagedType.LPWStr)] string path, ref Guid context);
        int GetGroupingParam(out Guid grouping);
        int SetGroupingParam(ref Guid grouping, ref Guid context);
        int RegisterAudioSessionNotification(IntPtr notification);
        int UnregisterAudioSessionNotification(IntPtr notification);
        int GetSessionIdentifier([MarshalAs(UnmanagedType.LPWStr)] out string id);
        int GetSessionInstanceIdentifier([MarshalAs(UnmanagedType.LPWStr)] out string id);
        int GetProcessId(out uint processId);
        int IsSystemSoundsSession();
    }

    [ComImport, Guid("87CE5498-68D6-44E5-9215-6DA47EF883D8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface ISimpleAudioVolume {
        int SetMasterVolume(float level, ref Guid context);
        int GetMasterVolume(out float level);
        int SetMute([MarshalAs(UnmanagedType.Bool)] bool mute, ref Guid context);
        int GetMute([MarshalAs(UnmanagedType.Bool)] out bool mute);
    }

    public static class Audio {
        public static bool MuteProcess(uint processId) {
            object managerObject = null;
            IDevice device = null; ISessionEnumerator sessions = null;
            try {
                var enumerator = (IDeviceEnumerator)new DeviceEnumeratorComObject();
                Guid iid = typeof(ISessionManager2).GUID;
                if (enumerator.GetDefaultAudioEndpoint(0, 0, out device) < 0) return false;
                if (device.Activate(ref iid, 23, IntPtr.Zero, out managerObject) < 0) return false;
                var manager = (ISessionManager2)managerObject;
                if (manager.GetSessionEnumerator(out sessions) < 0) return false;
                int count;
                if (sessions.GetCount(out count) < 0) return false;
                for (int i = 0; i < count; i++) {
                    ISessionControl control;
                    if (sessions.GetSession(i, out control) < 0) continue;
                    try {
                        var control2 = (ISessionControl2)control;
                        uint owner;
                        if (control2.GetProcessId(out owner) < 0 || owner != processId) continue;
                        var volume = (ISimpleAudioVolume)control;
                        Guid context = Guid.Empty;
                        if (volume.SetMute(true, ref context) >= 0) return true;
                    } catch { }
                    finally { if (control != null && Marshal.IsComObject(control)) Marshal.ReleaseComObject(control); }
                }
            } catch { }
            finally {
                if (sessions != null && Marshal.IsComObject(sessions)) Marshal.ReleaseComObject(sessions);
                if (device != null && Marshal.IsComObject(device)) Marshal.ReleaseComObject(device);
                if (managerObject != null && Marshal.IsComObject(managerObject)) Marshal.ReleaseComObject(managerObject);
            }
            return false;
        }
    }
}
'@
}

# Keep the input helper in its own type so rerunning this script in an existing
# PowerShell session can load it even if an older Native type is already cached.
if (-not ('MccTokenLifeline.InputNativeV7' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Threading;

namespace MccTokenLifeline {
    public static class InputNativeV7 {
        private const uint INPUT_MOUSE = 0;
        private const uint INPUT_KEYBOARD = 1;
        private const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
        private const uint MOUSEEVENTF_LEFTUP = 0x0004;
        private const uint KEYEVENTF_KEYUP = 0x0002;

        [StructLayout(LayoutKind.Sequential)] private struct INPUT { public uint type; public InputUnion U; }
        [StructLayout(LayoutKind.Explicit)] private struct InputUnion {
            [FieldOffset(0)] public MOUSEINPUT mi;
            [FieldOffset(0)] public KEYBDINPUT ki;
        }
        [StructLayout(LayoutKind.Sequential)] private struct MOUSEINPUT {
            public int dx; public int dy; public uint mouseData; public uint dwFlags; public uint time; public UIntPtr dwExtraInfo;
        }
        [StructLayout(LayoutKind.Sequential)] private struct KEYBDINPUT {
            public ushort wVk; public ushort wScan; public uint dwFlags; public uint time; public UIntPtr dwExtraInfo;
        }
        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left; public int Top; public int Right; public int Bottom; }

        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);
        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hWnd, int command);
        [DllImport("user32.dll")] private static extern bool BringWindowToTop(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool AllowSetForegroundWindow(uint processId);
        [DllImport("user32.dll")] private static extern IntPtr SetActiveWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern IntPtr SetFocus(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", SetLastError=true)] private static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool attach);
        [DllImport("user32.dll")] private static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll", SetLastError=true)] private static extern uint SendInput(uint count, INPUT[] inputs, int size);

        public static int SpamClickPromptAndPressEnter(IntPtr hWnd) {
            if (hWnd == IntPtr.Zero) return -1;
            ShowWindow(hWnd, 9); // SW_RESTORE, including when MCC was minimized by Windows.
            uint targetPid;
            uint targetThread = GetWindowThreadProcessId(hWnd, out targetPid);
            uint callerThread = GetCurrentThreadId();
            AllowSetForegroundWindow(targetPid);

            for (int attempt = 0; attempt < 12 && GetForegroundWindow() != hWnd; attempt++) {
                IntPtr foreground = GetForegroundWindow();
                uint foregroundPid;
                uint foregroundThread = foreground == IntPtr.Zero ? 0 : GetWindowThreadProcessId(foreground, out foregroundPid);
                bool attachedForeground = foregroundThread != 0 && foregroundThread != callerThread
                    && AttachThreadInput(callerThread, foregroundThread, true);
                bool attachedTarget = targetThread != 0 && targetThread != callerThread && targetThread != foregroundThread
                    && AttachThreadInput(callerThread, targetThread, true);

                ShowWindow(hWnd, 9);
                SetForegroundWindow(hWnd);
                BringWindowToTop(hWnd);
                SetActiveWindow(hWnd);
                SetFocus(hWnd);

                if (attachedTarget) AttachThreadInput(callerThread, targetThread, false);
                if (attachedForeground) AttachThreadInput(callerThread, foregroundThread, false);
                Thread.Sleep(250);
            }
            if (GetForegroundWindow() != hWnd) return -1;

            RECT rect;
            if (!GetWindowRect(hWnd, out rect)) return -2;
            int x = rect.Left + ((rect.Right - rect.Left) / 2);
            int y = rect.Top + ((rect.Bottom - rect.Top) * 60 / 100);
            if (!SetCursorPos(x, y)) return -2;

            int successfulCycles = 0;
            for (int attempt = 0; attempt < 10; attempt++) {
                INPUT[] click = new INPUT[2];
                click[0].type = INPUT_MOUSE;
                click[0].U.mi.dwFlags = MOUSEEVENTF_LEFTDOWN;
                click[1].type = INPUT_MOUSE;
                click[1].U.mi.dwFlags = MOUSEEVENTF_LEFTUP;
                bool clicked = SendInput((uint)click.Length, click, Marshal.SizeOf(typeof(INPUT))) == click.Length;
                System.Threading.Thread.Sleep(120);

                INPUT[] enter = new INPUT[2];
                enter[0].type = INPUT_KEYBOARD;
                enter[0].U.ki.wVk = 0x0D;
                enter[1].type = INPUT_KEYBOARD;
                enter[1].U.ki.wVk = 0x0D;
                enter[1].U.ki.dwFlags = KEYEVENTF_KEYUP;
                bool entered = SendInput((uint)enter.Length, enter, Marshal.SizeOf(typeof(INPUT))) == enter.Length;
                if (clicked && entered) successfulCycles++;
                System.Threading.Thread.Sleep(380);
            }
            return successfulCycles;
        }
    }
}
'@
}

try {
    $launchTime = Get-Date
    # Keep the player's existing display settings during the token refresh.
    $process = Start-Process -FilePath $mccExe -ArgumentList '-eac-nop-loaded' -WorkingDirectory $MccRoot -PassThru
    Write-RunLog "Started no-EAC MCC (PID $($process.Id)) with its existing video settings from '$mccExe'."
    Write-RunLog 'Waiting for a fresh XSTS issuance and population authorization capture; MCC will remain open for sign-in.'
    $deadline = (Get-Date).AddMinutes([Math]::Max(1, $TimeoutMinutes))
    $windowShown = $false
    $audioMuted = $false
    $titlePromptDismissed = $false
    $windowReadyAt = $null

    while ((Get-Date) -lt $deadline) {
        $process.Refresh()
        if ($process.HasExited) {
            if (Test-NewXstsRefreshSuccess -After $launchTime) {
                Restore-AppIdMarkers
                Write-RunLog 'MCC exited after the new XSTS token and population authorization were captured.'
                exit 0
            }
            $replacement = Get-LaunchedMccProcesses -After $launchTime | Where-Object { $_.Id -ne $process.Id } | Select-Object -First 1
            if ($replacement) {
                Write-RunLog "Tracked MCC process $($process.Id) exited with code $($process.ExitCode); continuing to monitor replacement MCC process $($replacement.Id)."
                $process = $replacement
                $windowShown = $false
                $audioMuted = $false
                $titlePromptDismissed = $false
                $windowReadyAt = $null
                continue
            }
            throw "MCC exited before the required captures completed (exit code $($process.ExitCode)); no replacement MCC process remains."
        }

        if (-not $audioMuted) {
            $audioMuted = [MccTokenLifeline.Audio]::MuteProcess([uint32]$process.Id)
            if ($audioMuted) { Write-RunLog 'Muted MCC in the Windows per-app audio session.' }
        }

        if (-not $windowShown -and $process.MainWindowHandle -ne [IntPtr]::Zero) {
            # Keep the dimensions and placement MCC selected at launch. Calling
            # SetWindowPos here made the game window vanish on some runs.
            [void][MccTokenLifeline.Native]::ShowWindow($process.MainWindowHandle, 9)
            $windowShown = $true
            $windowReadyAt = Get-Date
            Write-RunLog 'Restored MCC without changing its window size or position; waiting for the title screen to render.'
        }

        # MCC stops at its "PRESS Enter TO START" title prompt before it can
        # make the sign-in request that the proxy needs to observe. Give the
        # game a few seconds to finish rendering, then dismiss that prompt once.
        if (-not $titlePromptDismissed -and $windowReadyAt -and ((Get-Date) - $windowReadyAt).TotalSeconds -ge 8) {
            try {
                $inputCycles = [MccTokenLifeline.InputNativeV7]::SpamClickPromptAndPressEnter($process.MainWindowHandle)
                $titlePromptDismissed = ($inputCycles -gt 0)
                if ($inputCycles -eq -1) {
                    Write-RunLog '[InputNativeV7] Could not activate MCC as the foreground window; will retry.'
                } elseif ($inputCycles -eq -2) {
                    Write-RunLog '[InputNativeV7] Could not locate MCC window or position the cursor; will retry.'
                } else {
                    Write-RunLog "[InputNativeV7] Repeated click-plus-Enter burst finished; accepted click/Enter cycles: $inputCycles of 10."
                }
            } catch {
                Write-RunLog "Could not send Enter to MCC automatically: $($_.Exception.Message)"
            }
        }

        if (Test-NewXstsRefreshSuccess -After $launchTime) {
            Write-RunLog 'Toolbox captured a fresh XSTS token and population authorization. Closing MCC.'
            Stop-LaunchedMccProcesses -After $launchTime -RootProcessId $process.Id
            Restore-AppIdMarkers
            Write-RunLog 'MCC process tree closed after the required captures were verified.'
            exit 0
        }

        Start-Sleep -Seconds 3
    }

    Write-RunLog "Timed out after $TimeoutMinutes minutes without the required captures; MCC remains open for inspection."
    while (-not $process.HasExited) {
        Start-Sleep -Seconds 3
        $process.Refresh()
    }
    Restore-AppIdMarkers
    Write-RunLog 'MCC exited after the timeout; restored the original app-id markers.'
    exit 2
}
catch {
    if ($process -and $process.HasExited) { Restore-AppIdMarkers }
    Write-RunLog "ERROR: $($_.Exception.Message)"
    throw
}
