using System.Diagnostics;
using System.Runtime.InteropServices;

namespace HaloToolbox;

/// <summary>
/// Remembers MCC's window for an overlay that follows it, so a position timer does not
/// enumerate every top-level window on each tick. The handle is re-checked cheaply on
/// each use (still a window, still visible, same owning process) and searched for again
/// at most every <c>refindAfter</c>. After a failed search, no new search runs for
/// <c>missBackoff</c>, and Zero is returned in the meantime.
/// </summary>
internal sealed class MccWindowCache(TimeSpan refindAfter, TimeSpan missBackoff)
{
    private IntPtr _hwnd;
    private int _ownerId;
    private DateTime _searchedAtUtc = DateTime.MinValue;

    public IntPtr Get(Func<IntPtr> find)
    {
        var now = DateTime.UtcNow;
        if (_hwnd != IntPtr.Zero)
        {
            if (now - _searchedAtUtc < refindAfter && IsWindow(_hwnd) && IsWindowVisible(_hwnd) &&
                GetWindowThreadProcessId(_hwnd, out var owner) != 0 && owner == _ownerId)
            {
                return _hwnd;
            }
        }
        else if (now - _searchedAtUtc < missBackoff)
        {
            return IntPtr.Zero;
        }

        _hwnd = find();
        _ownerId = 0;
        if (_hwnd != IntPtr.Zero)
            GetWindowThreadProcessId(_hwnd, out _ownerId);
        _searchedAtUtc = now;
        return _hwnd;
    }

    public void Reset()
    {
        _hwnd = IntPtr.Zero;
        _searchedAtUtc = DateTime.MinValue;
    }

    [DllImport("user32.dll")]
    private static extern bool IsWindow(IntPtr hwnd);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr hwnd);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int processId);
}

/// <summary>One running MCC process, as last seen by <see cref="MccProcessTracker"/>.</summary>
internal sealed record MccRuntimeProcessInfo(int Id, string Name, DateTime StartTime);

/// <summary>
/// Shared, cached view of MCC's running processes. Overlays, monitors and tabs that
/// poll several times a second read this instead of each listing every process on the
/// PC (three full snapshots per lookup). A fresh scan by <see cref="MccProcessLocator"/>
/// (the rejoin crash watcher does one every second) also refreshes this cache.
/// </summary>
internal static class MccProcessTracker
{
    public static readonly TimeSpan DefaultMaxAge = TimeSpan.FromSeconds(2);
    private static readonly TimeSpan SettingsMaxAge = TimeSpan.FromSeconds(30);

    private static readonly object Sync = new();
    private static MccRuntimeProcessInfo[] _processes = [];
    private static DateTime _scannedAtUtc = DateTime.MinValue;

    private static readonly object SettingsSync = new();
    private static string? _installationPath;
    private static DateTime _installationPathReadAtUtc = DateTime.MinValue;
    private static readonly Dictionary<string, (MccInstallationKind Kind, DateTime ReadAtUtc)> KindByRoot =
        new(StringComparer.OrdinalIgnoreCase);

    /// <summary>MCC's processes, preferred install first, then newest. At most <paramref name="maxAge"/> old (default 2 s).</summary>
    public static IReadOnlyList<MccRuntimeProcessInfo> GetProcesses(TimeSpan? maxAge = null)
    {
        MccRuntimeProcessInfo[] processes;
        lock (Sync)
        {
            if (DateTime.UtcNow - _scannedAtUtc > (maxAge ?? DefaultMaxAge))
            {
                // Scanning publishes the result back into this cache.
                foreach (var process in MccProcessLocator.GetRuntimeProcesses(InstallationPath()))
                    process.Dispose();
            }
            processes = _processes;
        }
        return Sort(processes, KindOf(InstallationPath()));
    }

    public static int? GetLatestProcessId(TimeSpan? maxAge = null) =>
        GetProcesses(maxAge) is [var latest, ..] ? latest.Id : null;

    public static bool IsRunning(TimeSpan? maxAge = null) => GetProcesses(maxAge).Count > 0;

    public static bool IsMccProcessId(int processId, TimeSpan? maxAge = null) =>
        GetProcesses(maxAge).Any(process => process.Id == processId);

    /// <summary>
    /// Opens the latest MCC process. The caller owns (and disposes) the result. Checks the
    /// name and start time so a stale cache can never hand back an unrelated process that
    /// reused the ID.
    /// </summary>
    public static Process? OpenLatestProcess(TimeSpan? maxAge = null)
    {
        foreach (var info in GetProcesses(maxAge))
        {
            Process? process = null;
            try
            {
                process = Process.GetProcessById(info.Id);
                if (!process.HasExited &&
                    string.Equals(process.ProcessName, info.Name, StringComparison.OrdinalIgnoreCase) &&
                    SafeStartTime(process) == info.StartTime)
                {
                    return process;
                }
            }
            catch { }
            process?.Dispose();
        }
        return null;
    }

    /// <summary>Called by <see cref="MccProcessLocator"/> after every real scan.</summary>
    internal static void Publish(IEnumerable<Process> processes)
    {
        var infos = new List<MccRuntimeProcessInfo>();
        foreach (var process in processes)
        {
            try { infos.Add(new MccRuntimeProcessInfo(process.Id, process.ProcessName, SafeStartTime(process))); }
            catch { /* exited while scanning */ }
        }

        lock (Sync)
        {
            _processes = infos.ToArray();
            _scannedAtUtc = DateTime.UtcNow;
        }
    }

    /// <summary>The saved MCC install path, read from the registry at most every 30 s.</summary>
    public static string InstallationPath()
    {
        lock (SettingsSync)
        {
            if (_installationPath is null || DateTime.UtcNow - _installationPathReadAtUtc > SettingsMaxAge)
            {
                _installationPath = App.LoadMccInstallationPath();
                _installationPathReadAtUtc = DateTime.UtcNow;
            }
            return _installationPath;
        }
    }

    /// <summary>Steam or Store for an install path, checked on disk at most every 30 s per path.</summary>
    public static MccInstallationKind KindOf(string? root)
    {
        var key = root?.Trim() ?? "";
        lock (SettingsSync)
        {
            if (KindByRoot.TryGetValue(key, out var cached) && DateTime.UtcNow - cached.ReadAtUtc <= SettingsMaxAge)
                return cached.Kind;
        }

        var kind = MccInstallationResolver.DetectKind(key);
        lock (SettingsSync)
        {
            if (KindByRoot.Count > 16)
                KindByRoot.Clear();
            KindByRoot[key] = (kind, DateTime.UtcNow);
        }
        return kind;
    }

    /// <summary>Forget the cached install path and kinds, after the user changes the path.</summary>
    public static void InvalidateInstallation()
    {
        lock (SettingsSync)
        {
            _installationPath = null;
            KindByRoot.Clear();
        }
    }

    internal static int Preference(string processName, MccInstallationKind preferredKind)
    {
        var isSteamRuntime = processName.Equals("MCC-Win64-Shipping", StringComparison.OrdinalIgnoreCase);
        var isStoreRuntime = processName.Equals("MCCWinStore-Win64-Shipping", StringComparison.OrdinalIgnoreCase);
        var isLegacyRuntime = processName.Equals("MCC", StringComparison.OrdinalIgnoreCase);

        return preferredKind switch
        {
            MccInstallationKind.Steam when isSteamRuntime => 2,
            MccInstallationKind.MicrosoftStore when isStoreRuntime => 2,
            MccInstallationKind.Steam or MccInstallationKind.MicrosoftStore when isLegacyRuntime => 1,
            MccInstallationKind.Unknown when isSteamRuntime || isStoreRuntime || isLegacyRuntime => 1,
            _ => 0
        };
    }

    private static MccRuntimeProcessInfo[] Sort(MccRuntimeProcessInfo[] processes, MccInstallationKind preferredKind) =>
        processes.Length < 2
            ? processes
            : processes
                .OrderByDescending(process => Preference(process.Name, preferredKind))
                .ThenByDescending(process => process.StartTime)
                .ToArray();

    private static DateTime SafeStartTime(Process process)
    {
        try { return process.StartTime; }
        catch { return DateTime.MinValue; }
    }
}
