using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.NetworkInformation;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Threading;
using Microsoft.Win32;

namespace HaloToolbox;

internal enum StaleProxyRecoveryResult
{
    None,
    RestoredSavedSettings,
    DisabledLegacyProxy,
    ActiveListener
}

internal static class ToolboxWinInetProxy
{
    private const string InternetSettingsKey = @"Software\Microsoft\Windows\CurrentVersion\Internet Settings";
    private const string LeaseMutexName = @"Local\HaloMCCToolbox.WinInetProxyLease";
    private const int InternetOptionRefresh = 37;
    private const int InternetOptionSettingsChanged = 39;

    private static readonly string[] KnownToolboxProxyAddresses =
    [
        ProxyService.DefaultProxyAddress,
        "127.0.0.1:19999"
    ];

    private static string LeasePath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "HaloMCCToolbox",
        "RejoinFix",
        "wininet-proxy-lease.json");

    public static void Enable(string proxyAddress, string proxyOverride, Action startWatchdog)
    {
        ExecuteWithLeaseLock(() =>
        {
            using var key = Registry.CurrentUser.OpenSubKey(InternetSettingsKey, writable: true)
                ?? throw new InvalidOperationException("Windows Internet Settings could not be opened.");

            var lease = CaptureLease(key, proxyAddress, proxyOverride);
            WriteLease(lease);

            try
            {
                // Start the independent owner watcher before changing Windows.
                // If the Toolbox dies on the next instruction, the watcher still restores the lease.
                startWatchdog();

                key.SetValue("ProxyEnable", 1, RegistryValueKind.DWord);
                key.SetValue("ProxyServer", proxyAddress, RegistryValueKind.String);
                key.SetValue("ProxyOverride", proxyOverride, RegistryValueKind.String);
                NotifyWindows();

                // The registry values above are the legacy mirror. Clients that open WinHTTP
                // in automatic-proxy mode (MCC's Xbox Live calls) follow the connection
                // settings instead, so the proxy must be set there as well.
                if (!WinInetConnectionProxy.TryApply(
                        (lease.ConnectionFlags ?? WinInetConnectionProxy.ProxyTypeDirect) | WinInetConnectionProxy.ProxyTypeProxy,
                        proxyAddress,
                        proxyOverride))
                {
                    RejoinFixDiagnostics.Warn(
                        "proxy",
                        "Windows rejected the connection-level proxy update; MCC Xbox Live traffic may bypass the Toolbox.");
                }
            }
            catch
            {
                try
                {
                    RestoreOriginalValues(key, lease);
                    NotifyWindows();
                    RestoreConnectionProxy(lease);
                }
                catch { }
                DeleteLease();
                throw;
            }
        });
    }

    public static bool RestoreForCurrentProcess() => RestoreForOwner(Environment.ProcessId);

    public static bool RestoreForOwner(int ownerProcessId)
    {
        return ExecuteWithLeaseLock(() =>
        {
            var lease = ReadLease();
            if (lease is null || lease.OwnerProcessId != ownerProcessId)
                return false;

            return RestoreLease(lease);
        });
    }

    public static StaleProxyRecoveryResult RecoverStaleProxy()
    {
        return ExecuteWithLeaseLock(() =>
        {
            var lease = ReadLease();
            if (lease is not null)
            {
                if (IsLeaseOwnerActive(lease) && IsLoopbackListenerActive(lease.ProxyAddress))
                    return StaleProxyRecoveryResult.ActiveListener;

                return RestoreLease(lease)
                    ? StaleProxyRecoveryResult.RestoredSavedSettings
                    : StaleProxyRecoveryResult.None;
            }

            // No lease, but the connection settings may still point at a dead Toolbox endpoint.
            bool clearedConnectionProxy = false;
            foreach (var knownAddress in KnownToolboxProxyAddresses)
            {
                if (!IsLoopbackListenerActive(knownAddress))
                    clearedConnectionProxy |= ClearConnectionProxyIfOurs(knownAddress);
            }

            using var key = Registry.CurrentUser.OpenSubKey(InternetSettingsKey, writable: true);
            if (key is null || ReadProxyEnable(key) != 1)
            {
                return clearedConnectionProxy
                    ? StaleProxyRecoveryResult.DisabledLegacyProxy
                    : StaleProxyRecoveryResult.None;
            }

            var proxyServer = key.GetValue("ProxyServer") as string;
            if (!KnownToolboxProxyAddresses.Contains(proxyServer, StringComparer.OrdinalIgnoreCase) ||
                IsLoopbackListenerActive(proxyServer!))
            {
                return StaleProxyRecoveryResult.None;
            }

            // Older builds did not persist the user's original values. Disabling only the
            // exact, inactive Toolbox endpoint restores connectivity without guessing at
            // or deleting the rest of the user's proxy configuration.
            key.SetValue("ProxyEnable", 0, RegistryValueKind.DWord);
            NotifyWindows();
            return StaleProxyRecoveryResult.DisabledLegacyProxy;
        });
    }

    public static bool LeaseBelongsTo(int ownerProcessId)
    {
        return ExecuteWithLeaseLock(() => ReadLease()?.OwnerProcessId == ownerProcessId);
    }

    private static WinInetProxyLease CaptureLease(RegistryKey key, string proxyAddress, string proxyOverride)
    {
        // If the connection already points at our own endpoint (a previous run died
        // mid-restore), record "direct" as the original so we never restore to ourselves.
        int? connectionFlags = null;
        string? connectionServer = null;
        string? connectionBypass = null;
        if (WinInetConnectionProxy.TryQuery(out var current))
        {
            bool alreadyOurs = string.Equals(current.Server, proxyAddress, StringComparison.OrdinalIgnoreCase);
            connectionFlags = alreadyOurs
                ? (current.Flags & ~WinInetConnectionProxy.ProxyTypeProxy) | WinInetConnectionProxy.ProxyTypeDirect
                : current.Flags;
            connectionServer = alreadyOurs ? "" : current.Server;
            connectionBypass = alreadyOurs ? "" : current.Bypass;
        }

        return new WinInetProxyLease(
            Environment.ProcessId,
            proxyAddress,
            proxyOverride,
            DateTimeOffset.UtcNow,
            HasValue(key, "ProxyEnable"),
            ReadProxyEnable(key),
            HasValue(key, "ProxyServer"),
            key.GetValue("ProxyServer") as string,
            HasValue(key, "ProxyOverride"),
            key.GetValue("ProxyOverride") as string,
            connectionFlags,
            connectionServer,
            connectionBypass);
    }

    /// <summary>Puts the connection-level proxy back to what the lease recorded, but only
    /// while the connection still points at our endpoint.</summary>
    private static bool RestoreConnectionProxy(WinInetProxyLease lease)
    {
        if (!WinInetConnectionProxy.TryQuery(out var current) ||
            !string.Equals(current.Server, lease.ProxyAddress, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (lease.ConnectionFlags is null)
            return ClearConnectionProxyIfOurs(lease.ProxyAddress);

        return WinInetConnectionProxy.TryApply(
            lease.ConnectionFlags.Value,
            lease.ConnectionProxyServer ?? "",
            lease.ConnectionProxyBypass ?? "");
    }

    private static bool ClearConnectionProxyIfOurs(string proxyAddress)
    {
        if (!WinInetConnectionProxy.TryQuery(out var current) ||
            !string.Equals(current.Server, proxyAddress, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        int flags = (current.Flags & ~WinInetConnectionProxy.ProxyTypeProxy) | WinInetConnectionProxy.ProxyTypeDirect;
        return WinInetConnectionProxy.TryApply(flags, "", "");
    }

    private static bool RestoreLease(WinInetProxyLease lease)
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(InternetSettingsKey, writable: true);
            if (key is null)
            {
                DeleteLease();
                return false;
            }

            bool enableIsOriginal = ValueMatches(key, "ProxyEnable", lease.ProxyEnableExisted, lease.ProxyEnable);
            bool serverIsOriginal = ValueMatches(key, "ProxyServer", lease.ProxyServerExisted, lease.ProxyServer);
            bool overrideIsOriginal = ValueMatches(key, "ProxyOverride", lease.ProxyOverrideExisted, lease.ProxyOverride);
            bool enableIsApplied = ReadProxyEnable(key) == 1;
            bool serverIsApplied = string.Equals(
                key.GetValue("ProxyServer") as string,
                lease.ProxyAddress,
                StringComparison.OrdinalIgnoreCase);
            bool overrideIsApplied = string.Equals(
                key.GetValue("ProxyOverride") as string,
                lease.AppliedProxyOverride,
                StringComparison.Ordinal);

            bool restoredAnyValue = false;

            if (serverIsApplied)
            {
                // The dead loopback endpoint is the setting that can take the machine
                // offline. Always remove our endpoint, even if another program changed
                // only the bypass list or disabled the proxy while Toolbox was active.
                RestoreValue(key, "ProxyServer", lease.ProxyServerExisted, lease.ProxyServer, RegistryValueKind.String);
                restoredAnyValue = true;

                if (enableIsApplied)
                {
                    RestoreValue(key, "ProxyEnable", lease.ProxyEnableExisted, lease.ProxyEnable, RegistryValueKind.DWord);
                    restoredAnyValue = true;
                }

                if (overrideIsOriginal || overrideIsApplied)
                {
                    RestoreValue(key, "ProxyOverride", lease.ProxyOverrideExisted, lease.ProxyOverride, RegistryValueKind.String);
                    restoredAnyValue = true;
                }
            }
            else if (serverIsOriginal)
            {
                // Startup can be interrupted between individual registry writes. Roll
                // back only the components that reached our applied values.
                if (enableIsApplied && !enableIsOriginal)
                {
                    RestoreValue(key, "ProxyEnable", lease.ProxyEnableExisted, lease.ProxyEnable, RegistryValueKind.DWord);
                    restoredAnyValue = true;
                }

                if (overrideIsApplied && !overrideIsOriginal)
                {
                    RestoreValue(key, "ProxyOverride", lease.ProxyOverrideExisted, lease.ProxyOverride, RegistryValueKind.String);
                    restoredAnyValue = true;
                }
            }
            // A different ProxyServer means the user or another application replaced
            // our endpoint. Preserve that newer configuration and retire our lease.

            if (restoredAnyValue)
                NotifyWindows();

            // Legacy values first (the logic above compares them against the lease), then
            // the connection settings that automatic-proxy clients actually follow.
            bool restoredConnection = RestoreConnectionProxy(lease);
            if (WinInetConnectionProxy.TryQuery(out var remaining) &&
                string.Equals(remaining.Server, lease.ProxyAddress, StringComparison.OrdinalIgnoreCase) &&
                (remaining.Flags & WinInetConnectionProxy.ProxyTypeProxy) != 0)
            {
                // Still pointing at us: keep the lease so the watchdog or startup recovery retries.
                return false;
            }

            DeleteLease();
            return restoredAnyValue || restoredConnection;
        }
        catch
        {
            // Keep the lease so startup recovery or the watchdog can retry.
            return false;
        }
    }

    private static void RestoreValue(
        RegistryKey key,
        string name,
        bool existed,
        object? value,
        RegistryValueKind kind)
    {
        if (existed)
            key.SetValue(name, value ?? (kind == RegistryValueKind.DWord ? 0 : ""), kind);
        else
            key.DeleteValue(name, throwOnMissingValue: false);
    }

    private static void RestoreOriginalValues(RegistryKey key, WinInetProxyLease lease)
    {
        RestoreValue(key, "ProxyEnable", lease.ProxyEnableExisted, lease.ProxyEnable, RegistryValueKind.DWord);
        RestoreValue(key, "ProxyServer", lease.ProxyServerExisted, lease.ProxyServer, RegistryValueKind.String);
        RestoreValue(key, "ProxyOverride", lease.ProxyOverrideExisted, lease.ProxyOverride, RegistryValueKind.String);
    }

    private static bool ValueMatches(RegistryKey key, string name, bool expectedToExist, object? expectedValue)
    {
        bool exists = HasValue(key, name);
        if (exists != expectedToExist)
            return false;
        if (!exists)
            return true;

        object? currentValue = key.GetValue(name);
        if (currentValue is string currentString && expectedValue is string expectedString)
            return string.Equals(currentString, expectedString, StringComparison.Ordinal);

        try { return Convert.ToInt64(currentValue) == Convert.ToInt64(expectedValue); }
        catch { return Equals(currentValue, expectedValue); }
    }

    private static bool IsLoopbackListenerActive(string proxyAddress)
    {
        int separator = proxyAddress.LastIndexOf(':');
        if (separator < 0 || !int.TryParse(proxyAddress[(separator + 1)..], out int port))
            return false;

        try
        {
            return IPGlobalProperties.GetIPGlobalProperties()
                .GetActiveTcpListeners()
                .Any(endpoint =>
                    endpoint.Port == port &&
                    (IPAddress.IsLoopback(endpoint.Address) ||
                     endpoint.Address.Equals(IPAddress.Any) ||
                     endpoint.Address.Equals(IPAddress.IPv6Any)));
        }
        catch
        {
            // If listener discovery is unavailable, avoid deleting a possibly live proxy.
            return true;
        }
    }

    private static bool IsLeaseOwnerActive(WinInetProxyLease lease)
    {
        try
        {
            using var owner = Process.GetProcessById(lease.OwnerProcessId);
            if (owner.HasExited)
                return false;

            // Guard against the OS reusing a dead Toolbox process ID.
            return owner.StartTime.ToUniversalTime() <= lease.CreatedAtUtc.UtcDateTime;
        }
        catch
        {
            return false;
        }
    }

    private static int ReadProxyEnable(RegistryKey key)
    {
        try { return Convert.ToInt32(key.GetValue("ProxyEnable") ?? 0); }
        catch { return 0; }
    }

    private static bool HasValue(RegistryKey key, string name) =>
        key.GetValueNames().Contains(name, StringComparer.OrdinalIgnoreCase);

    private static WinInetProxyLease? ReadLease()
    {
        try
        {
            return File.Exists(LeasePath)
                ? JsonSerializer.Deserialize<WinInetProxyLease>(File.ReadAllText(LeasePath))
                : null;
        }
        catch
        {
            DeleteLease();
            return null;
        }
    }

    private static void WriteLease(WinInetProxyLease lease)
    {
        string directory = Path.GetDirectoryName(LeasePath)!;
        Directory.CreateDirectory(directory);
        string temporaryPath = LeasePath + $".{Environment.ProcessId}.tmp";
        File.WriteAllText(temporaryPath, JsonSerializer.Serialize(lease));
        File.Move(temporaryPath, LeasePath, overwrite: true);
    }

    private static void DeleteLease()
    {
        try
        {
            if (File.Exists(LeasePath))
                File.Delete(LeasePath);
        }
        catch { }
    }

    private static T ExecuteWithLeaseLock<T>(Func<T> action)
    {
        using var mutex = new Mutex(false, LeaseMutexName);
        bool lockTaken = false;
        try
        {
            try { lockTaken = mutex.WaitOne(TimeSpan.FromSeconds(5)); }
            catch (AbandonedMutexException) { lockTaken = true; }

            if (!lockTaken)
                throw new TimeoutException("Timed out waiting for the Toolbox proxy settings lock.");

            return action();
        }
        finally
        {
            if (lockTaken)
                mutex.ReleaseMutex();
        }
    }

    private static void ExecuteWithLeaseLock(Action action) =>
        ExecuteWithLeaseLock(() =>
        {
            action();
            return true;
        });

    private static void NotifyWindows()
    {
        InternetSetOption(IntPtr.Zero, InternetOptionSettingsChanged, IntPtr.Zero, 0);
        InternetSetOption(IntPtr.Zero, InternetOptionRefresh, IntPtr.Zero, 0);
    }

    [DllImport("wininet.dll", SetLastError = true)]
    private static extern bool InternetSetOption(
        IntPtr internetHandle,
        int option,
        IntPtr buffer,
        int bufferLength);

    private sealed record WinInetProxyLease(
        int OwnerProcessId,
        string ProxyAddress,
        string AppliedProxyOverride,
        DateTimeOffset CreatedAtUtc,
        bool ProxyEnableExisted,
        int ProxyEnable,
        bool ProxyServerExisted,
        string? ProxyServer,
        bool ProxyOverrideExisted,
        string? ProxyOverride,
        int? ConnectionFlags = null,
        string? ConnectionProxyServer = null,
        string? ConnectionProxyBypass = null);
}

/// <summary>
/// Reads and writes the default connection's proxy through WinINet's documented
/// per-connection option. Writing only the ProxyEnable/ProxyServer registry values
/// leaves the connection settings at "direct", and WinHTTP automatic-proxy clients
/// (MCC's Xbox Live calls) then bypass the Toolbox.
/// </summary>
internal static class WinInetConnectionProxy
{
    public const int ProxyTypeDirect = 0x1;
    public const int ProxyTypeProxy = 0x2;

    private const int InternetOptionRefresh = 37;
    private const int InternetOptionSettingsChanged = 39;
    private const int InternetOptionPerConnectionOption = 75;
    private const int PerConnFlags = 1;
    private const int PerConnProxyServer = 2;
    private const int PerConnProxyBypass = 3;

    internal readonly record struct Settings(int Flags, string Server, string Bypass);

    public static bool TryQuery(out Settings settings)
    {
        settings = default;
        int optionSize = Marshal.SizeOf<PerConnOption>();
        IntPtr options = Marshal.AllocHGlobal(optionSize * 3);
        IntPtr list = Marshal.AllocHGlobal(Marshal.SizeOf<PerConnOptionList>());
        try
        {
            int[] ids = [PerConnFlags, PerConnProxyServer, PerConnProxyBypass];
            for (int i = 0; i < ids.Length; i++)
                Marshal.StructureToPtr(new PerConnOption { Option = ids[i] }, options + i * optionSize, false);

            var header = new PerConnOptionList
            {
                Size = Marshal.SizeOf<PerConnOptionList>(),
                OptionCount = ids.Length,
                Options = options
            };
            Marshal.StructureToPtr(header, list, false);

            int length = header.Size;
            if (!InternetQueryOption(IntPtr.Zero, InternetOptionPerConnectionOption, list, ref length))
                return false;

            int flags = unchecked((int)(Marshal.PtrToStructure<PerConnOption>(options).Value.ToInt64() & 0xFFFFFFFF));
            string server = TakeString(Marshal.PtrToStructure<PerConnOption>(options + optionSize).Value);
            string bypass = TakeString(Marshal.PtrToStructure<PerConnOption>(options + 2 * optionSize).Value);
            settings = new Settings(flags, server, bypass);
            return true;
        }
        catch
        {
            return false;
        }
        finally
        {
            Marshal.FreeHGlobal(options);
            Marshal.FreeHGlobal(list);
        }
    }

    public static bool TryApply(int flags, string server, string bypass)
    {
        int optionSize = Marshal.SizeOf<PerConnOption>();
        IntPtr options = Marshal.AllocHGlobal(optionSize * 3);
        IntPtr list = Marshal.AllocHGlobal(Marshal.SizeOf<PerConnOptionList>());
        IntPtr serverText = Marshal.StringToHGlobalUni(server ?? "");
        IntPtr bypassText = Marshal.StringToHGlobalUni(bypass ?? "");
        try
        {
            Marshal.StructureToPtr(new PerConnOption { Option = PerConnFlags, Value = new IntPtr(flags) }, options, false);
            Marshal.StructureToPtr(new PerConnOption { Option = PerConnProxyServer, Value = serverText }, options + optionSize, false);
            Marshal.StructureToPtr(new PerConnOption { Option = PerConnProxyBypass, Value = bypassText }, options + 2 * optionSize, false);

            var header = new PerConnOptionList
            {
                Size = Marshal.SizeOf<PerConnOptionList>(),
                OptionCount = 3,
                Options = options
            };
            Marshal.StructureToPtr(header, list, false);

            bool applied = InternetSetOption(IntPtr.Zero, InternetOptionPerConnectionOption, list, header.Size);
            InternetSetOption(IntPtr.Zero, InternetOptionSettingsChanged, IntPtr.Zero, 0);
            InternetSetOption(IntPtr.Zero, InternetOptionRefresh, IntPtr.Zero, 0);
            return applied;
        }
        catch
        {
            return false;
        }
        finally
        {
            Marshal.FreeHGlobal(options);
            Marshal.FreeHGlobal(list);
            Marshal.FreeHGlobal(serverText);
            Marshal.FreeHGlobal(bypassText);
        }
    }

    private static string TakeString(IntPtr value)
    {
        if (value == IntPtr.Zero)
            return "";

        string text = Marshal.PtrToStringUni(value) ?? "";
        GlobalFree(value);
        return text;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct PerConnOption
    {
        public int Option;
        public IntPtr Value;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct PerConnOptionList
    {
        public int Size;
        public IntPtr Connection;
        public int OptionCount;
        public int OptionError;
        public IntPtr Options;
    }

    [DllImport("wininet.dll", EntryPoint = "InternetSetOptionW", SetLastError = true)]
    private static extern bool InternetSetOption(IntPtr internetHandle, int option, IntPtr buffer, int bufferLength);

    [DllImport("wininet.dll", EntryPoint = "InternetQueryOptionW", SetLastError = true)]
    private static extern bool InternetQueryOption(IntPtr internetHandle, int option, IntPtr buffer, ref int bufferLength);

    [DllImport("kernel32.dll")]
    private static extern IntPtr GlobalFree(IntPtr handle);
}
