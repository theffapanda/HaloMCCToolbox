using System.IO;
using System.Net;
using System.Net.Security;
using System.Net.Sockets;

namespace HaloToolbox;

/// <summary>
/// December 2026: some players' internet providers lost their route to the Xbox
/// real-time service (rta.xboxlive.com). MCC cannot create any session without it,
/// so it sits on "checking for rejoins" and never searches. Everything else Xbox
/// runs was reachable, and the same service worked through any other network.
///
/// This tests that one service directly. When it cannot be reached, and a relay we
/// host can reach it, the Toolbox points that one name at this PC and has Windows'
/// own port forwarder pass the connection to the relay. MCC's encryption still runs
/// end to end to Xbox: the relay passes bytes and can read none of them. Game
/// traffic and every other Xbox service stay on the player's normal connection.
///
/// The detour is two system settings (one hosts-file line and one Windows port
/// forward), so it keeps working while the Toolbox is closed. The Toolbox removes
/// it once the direct route works again.
/// </summary>
internal static class XboxRouteRescue
{
    public const string ServiceHost = "rta.xboxlive.com";
    public const string RelayAddress = "129.121.143.142";
    public const int RelayPort = 8443;

    /// <summary>
    /// The name rta.xboxlive.com is an alias for. The hosts file only overrides the
    /// first name, so this one still gives the real addresses while the detour is on.
    /// </summary>
    private const string ServiceDnsAlias = "rta.xboxlive.com.akadns.net";

    /// <summary>A second Xbox service, to tell "this one route is broken" from "the internet is down".</summary>
    private const string ControlHost = "sessiondirectory.xboxlive.com";

    private const string LocalAddress = "127.0.0.1";
    private const int ServicePort = 443;
    private const string Marker = "# Halo MCC Toolbox relay";

    private static readonly TimeSpan ConnectLimit = TimeSpan.FromSeconds(8);
    private static readonly TimeSpan HandshakeLimit = TimeSpan.FromSeconds(10);

    private static string HostsPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.System), "drivers", "etc", "hosts");

    internal readonly record struct Result(bool Ok, string Detail);

    /// <summary>True when the Toolbox's line is in the hosts file. Reading it needs no permission.</summary>
    public static bool IsInstalled()
    {
        try
        {
            return File.ReadLines(HostsPath).Any(line =>
                !line.TrimStart().StartsWith('#') &&
                line.Contains(Marker, StringComparison.OrdinalIgnoreCase));
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Can this PC reach the real-time service on its own connection? Null when the
    /// real addresses could not be found, which says nothing either way.
    /// </summary>
    public static async Task<Result?> TestDirectAsync()
    {
        // For trying the whole detour on a connection that works: start the Toolbox
        // with this variable set to 1 and it behaves as if the direct route had failed.
        if (Environment.GetEnvironmentVariable("HALOTOOLBOX_TEST_XBOX_DETOUR") == "1")
            return new Result(false, "test mode: direct route treated as failed");

        IPAddress[] addresses = await ResolveRealAddressesAsync();
        if (addresses.Length == 0)
            return null;

        string lastFailure = "";
        // Two rounds, so one dropped packet never turns the detour on.
        for (int round = 0; round < 2; round++)
        {
            foreach (IPAddress address in addresses.Take(3))
            {
                Result attempt = await HandshakeAsync(address, ServicePort);
                if (attempt.Ok)
                    return attempt;
                lastFailure = attempt.Detail;
            }

            if (round == 0)
                await Task.Delay(TimeSpan.FromSeconds(3));
        }

        return new Result(false, lastFailure);
    }

    /// <summary>Does Xbox answer through the relay, with its own certificate?</summary>
    public static Task<Result> TestRelayAsync() =>
        HandshakeAsync(IPAddress.Parse(RelayAddress), RelayPort);

    /// <summary>Is another Xbox service reachable? If not, the problem is wider than one route.</summary>
    public static async Task<bool> TestControlAsync()
    {
        try
        {
            using var client = new TcpClient();
            using var limit = new CancellationTokenSource(ConnectLimit);
            await client.ConnectAsync(ControlHost, ServicePort, limit.Token);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static async Task<IPAddress[]> ResolveRealAddressesAsync()
    {
        foreach (string name in new[] { ServiceDnsAlias, ServiceHost })
        {
            try
            {
                using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(5));
                IPAddress[] found = (await Dns.GetHostAddressesAsync(name, limit.Token))
                    .Where(address => address.AddressFamily == AddressFamily.InterNetwork && !IPAddress.IsLoopback(address))
                    .ToArray();
                if (found.Length > 0)
                    return found;
            }
            catch
            {
            }
        }

        return [];
    }

    /// <summary>
    /// A connection and a full secure handshake as rta.xboxlive.com. The certificate
    /// is checked the normal way, so a pass means the real Xbox service answered.
    /// </summary>
    private static async Task<Result> HandshakeAsync(IPAddress address, int port)
    {
        using var client = new TcpClient(address.AddressFamily);
        try
        {
            using var limit = new CancellationTokenSource(ConnectLimit);
            await client.ConnectAsync(address, port, limit.Token);
        }
        catch (OperationCanceledException)
        {
            return new Result(false, $"no answer from {address}:{port} in {ConnectLimit.TotalSeconds:0} s");
        }
        catch (Exception ex)
        {
            return new Result(false, $"connection to {address}:{port} failed ({ex.GetBaseException().Message})");
        }

        try
        {
            using var limit = new CancellationTokenSource(HandshakeLimit);
            using var tls = new SslStream(client.GetStream(), false);
            await tls.AuthenticateAsClientAsync(new SslClientAuthenticationOptions { TargetHost = ServiceHost }, limit.Token);
            return new Result(true, $"answered at {address}:{port}");
        }
        catch (OperationCanceledException)
        {
            return new Result(false, $"connected to {address}:{port} but the secure handshake got no answer");
        }
        catch (Exception ex)
        {
            return new Result(false, $"connected to {address}:{port} but the secure handshake failed ({ex.GetBaseException().Message})");
        }
    }

    // ── The two system settings ───────────────────────────────────────────────
    //
    // Both scripts need administrator permission. The install script checks its own
    // work and undoes it if Xbox does not answer through the detour, so a failed
    // install never leaves MCC pointed at something that does not work.

    /// <summary>
    /// Takes away only what the Toolbox added: hosts-file lines carrying its marker,
    /// and the port forward only when it points at the relay. Each thing removed is
    /// added to $removed when the calling script has such a list.
    /// </summary>
    private static readonly string RemoveSteps = $@"
$hostsPath = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
$hostsLines = @(Get-Content -LiteralPath $hostsPath -ErrorAction SilentlyContinue)
if (@($hostsLines | Where-Object {{ $_ -match 'Halo MCC Toolbox relay' }}).Count -gt 0) {{
    $kept = @($hostsLines | Where-Object {{ $_ -notmatch 'Halo MCC Toolbox relay' }})
    [System.IO.File]::WriteAllLines($hostsPath, [string[]]$kept, (New-Object System.Text.UTF8Encoding($false)))
    if ($null -ne $removed) {{ $removed.Add('Removed Xbox connection fix line from the hosts file') }}
}}
$forwards = (& netsh interface portproxy show v4tov4) -join ""`n""
if ($forwards -match '{LocalAddress.Replace(".", "\\.")}\s+{ServicePort}\s+{RelayAddress.Replace(".", "\\.")}\s+{RelayPort}') {{
    & netsh interface portproxy delete v4tov4 listenaddress={LocalAddress} listenport={ServicePort} | Out-Null
    if ($null -ne $removed) {{ $removed.Add('Removed Xbox connection fix port forward ({LocalAddress}:{ServicePort} to {RelayAddress}:{RelayPort})') }}
}}
& ipconfig /flushdns | Out-Null
";

    /// <summary>The same removal, for REMOVE TOOLBOX TRACES, which runs it inside its own elevated script.</summary>
    public static string TraceCleanupSteps => RemoveSteps;

    public static string BuildRemoveScript() => RemoveSteps;

    public static string BuildInstallScript() => RemoveSteps + $@"
$inUse = Get-NetTCPConnection -State Listen -LocalPort {ServicePort} -ErrorAction SilentlyContinue |
    Where-Object {{ $_.LocalAddress -in '0.0.0.0', '{LocalAddress}', '::' }}
if ($inUse) {{ throw 'Another program on this PC is already using port {ServicePort}, so the detour cannot be set up.' }}

Set-Service -Name iphlpsvc -StartupType Automatic -ErrorAction SilentlyContinue
Start-Service -Name iphlpsvc -ErrorAction SilentlyContinue
& netsh interface portproxy add v4tov4 listenaddress={LocalAddress} listenport={ServicePort} connectaddress={RelayAddress} connectport={RelayPort} | Out-Null
Add-Content -LiteralPath $hostsPath -Value '{LocalAddress} {ServiceHost} {Marker}' -Encoding ASCII
& ipconfig /flushdns | Out-Null

$works = $false
for ($try = 0; $try -lt 3 -and -not $works; $try++) {{
    Start-Sleep -Seconds 1
    try {{
        $client = New-Object System.Net.Sockets.TcpClient
        if ($client.ConnectAsync('{ServiceHost}', {ServicePort}).Wait(8000)) {{
            $tls = New-Object System.Net.Security.SslStream($client.GetStream())
            if ($tls.AuthenticateAsClientAsync('{ServiceHost}').Wait(10000)) {{ $works = $true }}
        }}
        $client.Close()
    }} catch {{ }}
}}

if (-not $works) {{
{RemoveSteps}
    throw 'Xbox did not answer through the detour, so it was removed again.'
}}
";
}
