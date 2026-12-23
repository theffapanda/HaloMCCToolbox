// Checks finding, downloading, installing and undoing an update, in a temporary folder with a pretend GitHub.
// The test program plays the Toolbox too: copies of its own exe are "installed", so file locks are real.
using System.Diagnostics;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using HaloToolbox;

if (args is ["hold", var seconds])
{
    Thread.Sleep(int.Parse(seconds) * 1000);
    return 0;
}

int failed = 0;
void Check(string name, bool ok, string detail = "")
{
    Console.WriteLine($"{(ok ? "ok  " : "FAIL")} {name}{(ok ? "" : $" ({detail})")}");
    if (!ok) failed++;
}

string root = Directory.CreateTempSubdirectory("toolbox-updater-checks").FullName;
using var key = ECDsa.Create(ECCurve.NamedCurves.nistP256);
string publicKey = Convert.ToBase64String(key.ExportSubjectPublicKeyInfo());
byte[] release = RandomNumberGenerator.GetBytes(3_000_000);
int folders = 0;

string Manifest(string version, byte[]? exe = null, ECDsa? with = null, string? claim = null)
{
    exe ??= release;
    string sha256 = Convert.ToHexString(SHA256.HashData(exe));
    return JsonSerializer.Serialize(new { version = claim ?? version, sha256, size = exe.Length,
        signature = Convert.ToBase64String((with ?? key).SignData(AvailableUpdate.SignedPart(version, sha256, exe.Length), HashAlgorithmName.SHA256)) });
}

(Updater Updater, UpdateStore Store, PretendGitHub GitHub) New(string? manifest, Func<bool>? mcc = null, byte[]? served = null)
{
    var store = new UpdateStore(Path.Combine(root, $"u{++folders}"));
    var github = new PretendGitHub { Manifest = manifest, Exe = served ?? release };
    return (new Updater(new HttpClient(github), store, new Version(1, 1, 0), publicKey, mcc ?? (() => false), _ => { }), store, github);
}

// ---- finding and downloading ----
{
    var (updater, store, github) = New(Manifest("1.2.0"));
    await updater.CheckAsync();
    Check("a newer release is downloaded", updater.Step == UpdateStep.Ready && File.ReadAllBytes(store.StagedPath(new(1, 2, 0))).SequenceEqual(release), updater.Step.ToString());
    var again = new Updater(new HttpClient(github), store, new Version(1, 1, 0), publicKey, () => true, _ => { });
    int downloads = github.Downloads;
    await again.CheckAsync();
    Check("a finished download is used again after a restart", again.Step == UpdateStep.Ready && github.Downloads == downloads);
    store.RemoveOld(new Version(1, 2, 0));
    Check("the download is removed once it is installed", !File.Exists(store.StagedPath(new(1, 2, 0))));
}
foreach (var (name, manifest) in new (string, string?)[]
{
    ("the same version is not an update", Manifest("1.1.0")),
    ("an older version is not an update", Manifest("1.0.9")),
    ("1.10 is newer than 1.9, but signed by someone else it is ignored", Manifest("1.10.0", with: ECDsa.Create(ECCurve.NamedCurves.nistP256))),
    ("an old release renamed to a new version is ignored", Manifest("1.0.0", claim: "9.0.0")),
    ("a broken description is ignored", "{\"version\":1}"),
    ("a release without a description is ignored", null)
})
{
    var (updater, _, github) = New(manifest);
    await updater.CheckAsync();
    Check(name, updater.Step == UpdateStep.UpToDate && github.Downloads == 0, updater.Step.ToString());
}
{
    byte[] swapped = [.. release];
    swapped[100] ^= 1;
    var (updater, store, _) = New(Manifest("1.2.0"), served: swapped);
    await updater.CheckAsync();
    Check("a swapped file is refused and removed", updater.Step == UpdateStep.Failed && Directory.GetFiles(store.Folder).Length == 0, updater.Step.ToString());

    (updater, store, _) = New(Manifest("1.2.0"), served: [.. release, 0]);
    await updater.CheckAsync();
    Check("a file that is too large is refused", updater.Step == UpdateStep.Failed && Directory.GetFiles(store.Folder).Length == 0);

    PretendGitHub github;
    (updater, _, github) = New(Manifest("1.2.0"));
    github.Down = true;
    await updater.CheckAsync();
    Check("no internet is only a failed check", updater.Step == UpdateStep.Failed);
    github.Down = false;
    await updater.CheckAsync();
    Check("the next check works again", updater.Step == UpdateStep.Ready);

    (updater, store, _) = New(Manifest("1.2.0"));
    store.Write(new UpdateState(null, ["1.2.0"]));
    await updater.CheckAsync();
    Check("a version that did not start before is skipped", updater.Step == UpdateStep.UpToDate);
}
{
    bool mcc = true;
    var (updater, store, github) = New(Manifest("1.2.0"), () => mcc);
    await updater.CheckAsync();
    await updater.ContinueAsync();
    Check("nothing is downloaded while MCC runs", updater.Step == UpdateStep.WaitingForMcc && github.Downloads == 0);
    mcc = false;
    github.SlowMilliseconds = 150;
    var download = updater.ContinueAsync();
    await Task.Delay(400);
    mcc = true;
    await download;
    Check("a download stops when MCC opens", updater.Step == UpdateStep.WaitingForMcc && Directory.GetFiles(store.Folder).Length == 0, updater.Step.ToString());
    mcc = false;
    github.SlowMilliseconds = 0;
    await updater.ContinueAsync();
    Check("and starts again when MCC closes", updater.Step == UpdateStep.Ready);

    File.WriteAllBytes(store.StagedPath(new(1, 2, 0)), new byte[release.Length]);
    bool refused = false;
    try { updater.StartInstaller(Path.Combine(root, "x.exe"), false, false); }
    catch (IOException) { refused = true; }
    Check("a download changed on disk is not run", refused);
}

// ---- installing, with real exes and real locks ----
{
    string self = Environment.ProcessPath!;
    (string Target, string Staged, UpdateStore Store) App(byte[]? oldContent = null)
    {
        string folder = Path.Combine(root, $"app {++folders}");
        Directory.CreateDirectory(folder);
        string target = Path.Combine(folder, "HaloMCCToolbox.exe"), staged = Path.Combine(folder, "staged.exe");
        if (oldContent is null) File.Copy(self, target); else File.WriteAllBytes(target, oldContent);
        File.WriteAllBytes(staged, release);
        return (target, staged, new UpdateStore(Path.Combine(folder, "state")));
    }
    Process Hold(int seconds) => Process.Start(new ProcessStartInfo(self, ["hold", seconds.ToString()]) { UseShellExecute = false, CreateNoWindow = true })!;
    byte[] old = Encoding.UTF8.GetBytes("old version");
    var second = TimeSpan.FromSeconds(1);
    bool Is(string path, byte[] content) => File.Exists(path) && File.ReadAllBytes(path).SequenceEqual(content);

    var (target, staged, store) = App(old);
    string result = store.Install(staged, target, "1.2.0", false, _ => throw new InvalidOperationException("must stay closed"), second, second);
    Check("installing without a restart replaces the exe and keeps the old one", Is(target, release) && Is(UpdateStore.BackupPath(target), old) && store.Read().Pending is { Version: "1.2.0" }, result);
    Check("the first start goes on", !store.StartedBadly(target, _ => null));
    store.StartedWell(target);
    Check("a window on screen finishes the update", store.Read().Pending is null && !File.Exists(UpdateStore.BackupPath(target)));

    (target, staged, store) = App(old);
    store.Install(staged, target, "1.2.0", false, _ => null, second, second);
    string? started = null;
    bool first = store.StartedBadly(target, _ => null), next = store.StartedBadly(target, _ => null), third = store.StartedBadly(target, path => { started = path; return null; });
    Check("after two failed starts the old version comes back", !first && !next && third && started == target && Is(target, old) && store.HasFailed(new(1, 2, 0)));
    Check("another copy of the Toolbox is not touched by that", !store.StartedBadly(Path.Combine(root, "elsewhere.exe"), _ => null));

    (target, staged, store) = App(old);
    result = store.Install(staged, target, "1.2.0", true, path => { new UpdateStore(store.Folder).StartedWell(path); return Hold(1); }, second, TimeSpan.FromSeconds(5));
    Check("installing with a restart waits for the window", Is(target, release) && result.StartsWith("Installed and started"), result);

    (target, staged, store) = App(old);
    var starts = new List<byte[]>();
    result = store.Install(staged, target, "1.2.0", true, path => { starts.Add(File.ReadAllBytes(path)); return Hold(0); }, second, TimeSpan.FromSeconds(10));
    Check("a new version that closes at once is undone and the old one started", Is(target, old) && starts.Count == 2 && starts[1].SequenceEqual(old) && store.HasFailed(new(1, 2, 0)) && store.Read().Pending is null, result);

    (target, staged, store) = App(old);
    int tries = 0;
    result = store.Install(staged, target, "1.2.0", true, _ => ++tries == 1 ? throw new System.ComponentModel.Win32Exception("blocked by Windows") : null, second, second);
    Check("a new version Windows will not run is undone", Is(target, old) && tries == 2, result);

    // The apphost needs its dll beside it, so run the test's own folder copy as the "Toolbox".
    string real = Path.Combine(root, "real app");
    Directory.CreateDirectory(real);
    foreach (string file in Directory.GetFiles(AppContext.BaseDirectory)) File.Copy(file, Path.Combine(real, Path.GetFileName(file)));
    target = Path.Combine(real, Path.GetFileName(self));
    byte[] running = File.ReadAllBytes(target);
    staged = Path.Combine(root, "staged.exe");
    File.WriteAllBytes(staged, release);
    store = new UpdateStore(Path.Combine(root, "real state"));
    using (var app = Process.Start(new ProcessStartInfo(target, ["hold", "3"]) { UseShellExecute = false, CreateNoWindow = true })!)
    {
        await Task.Delay(500);
        result = store.Install(staged, target, "1.2.0", false, _ => null, second, second);
        Check("a running Toolbox is never replaced", !app.HasExited && Is(target, running), result);
        result = store.Install(staged, target, "1.2.0", false, _ => null, TimeSpan.FromSeconds(10), second);
        Check("the installer waits until it has closed", app.HasExited && Is(target, release), result);
    }
}

try { Directory.Delete(root, true); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
Console.WriteLine(failed == 0 ? "All checks passed." : $"{failed} failed.");
return failed == 0 ? 0 : 1;

internal sealed class PretendGitHub : HttpMessageHandler
{
    public string? Manifest;
    public byte[] Exe = [];
    public bool Down;
    public int Downloads, SlowMilliseconds;

    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken stop)
    {
        if (Down) throw new HttpRequestException("no internet");
        string url = request.RequestUri!.ToString();
        HttpContent content;
        if (url.EndsWith("/releases/latest"))
        {
            var assets = new List<object> { new { name = "HaloMCCToolbox_beta.exe", browser_download_url = "https://x/beta" }, new { name = "HaloMCCToolbox.exe", browser_download_url = "https://x/exe" } };
            if (Manifest is not null) assets.Add(new { name = "update.json", browser_download_url = "https://x/manifest" });
            content = new StringContent(JsonSerializer.Serialize(new { tag_name = "v", assets }));
        }
        else if (url == "https://x/manifest") content = new StringContent(Manifest!);
        else if (url == "https://x/exe")
        {
            Downloads++;
            content = new StreamContent(new SlowStream(Exe, SlowMilliseconds));
        }
        else return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = content });
    }
}

internal sealed class SlowStream(byte[] data, int milliseconds) : MemoryStream(data)
{
    public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken stop = default)
    {
        if (milliseconds > 0) await Task.Delay(milliseconds, stop);
        return Read(buffer.Span);
    }
}
