using System.ComponentModel;
using System.IO;
using System.Net.Http;
using System.Windows;
using System.Windows.Threading;

namespace HaloToolbox;

// The "update ready" row in the sidebar and the Updates card on the About page.
public partial class MainWindow
{
    private const string AutomaticUpdates = "AutomaticUpdates";
    private readonly DispatcherTimer _updateTimer = new() { Interval = TimeSpan.FromSeconds(10) };
    private readonly UpdateStore _updateStore = new(Updater.DefaultFolder);
    private Updater? _updater;
    private DateTime _nextUpdateCheck = DateTime.UtcNow.AddSeconds(10);
    private bool _updateInstallerStarted;

    private void InitializeUpdates()
    {
        ContentRendered += (_, _) =>
        {
            try
            {
                _updateStore.StartedWell(Environment.ProcessPath!);
                _updateStore.RemoveOld(Updater.OwnVersion);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { AppendLog("[UPDATE]", $"Could not finish the last update: {ex.Message}", "#FF6A00"); }
        };
        AutomaticUpdatesBox.IsChecked = App.LoadSetupPreference(AutomaticUpdates, true);
        if (!Updater.IsRelease)
        {
            RenderUpdates();
            return;
        }

        // Not through Windows' proxy, which can be this program itself.
        var http = new HttpClient(new HttpClientHandler { UseProxy = false }) { Timeout = Timeout.InfiniteTimeSpan };
        http.DefaultRequestHeaders.UserAgent.ParseAdd("HaloMCCToolbox");
        _updater = new Updater(http, _updateStore, Updater.OwnVersion, Updater.PublicKey, Updater.IsMccRunning,
            message => Dispatcher.BeginInvoke(() => AppendLog("[UPDATE]", message, "#00C8FF")));
        _updater.Changed += () => Dispatcher.BeginInvoke(RenderUpdates);
        _updateTimer.Tick += async (_, _) =>
        {
            if (AutomaticUpdatesBox.IsChecked == true && DateTime.UtcNow >= _nextUpdateCheck)
            {
                _nextUpdateCheck = DateTime.UtcNow.AddHours(6);
                await _updater.CheckAsync();
            }
            else await _updater.ContinueAsync();
            RenderUpdates(); // MCC may have opened or closed
        };
        _updateTimer.Start();
        Closed += (_, _) => _updateTimer.Stop();
        RenderUpdates();
    }

    private void RenderUpdates()
    {
        string version = _updater?.Update?.Version.ToString() ?? "";
        bool ready = _updater?.Step == UpdateStep.Ready, mcc = ready && Updater.IsMccRunning();
        UpdateRow.Visibility = ready ? Visibility.Visible : Visibility.Collapsed;
        UpdateRowVersion.Text = version;
        UpdateRestartButton.IsEnabled = AboutRestartButton.IsEnabled = !mcc && !_updateInstallerStarted;
        UpdateRestartButton.ToolTip = AboutRestartButton.ToolTip = mcc ? "Close MCC first" : $"Close the Toolbox, install version {version} and open it again";
        AboutRestartButton.Visibility = UpdateRow.Visibility;
        CheckForUpdatesButton.Visibility = _updater is null || ready ? Visibility.Collapsed : Visibility.Visible;
        CheckForUpdatesButton.IsEnabled = _updater?.Step is not (UpdateStep.Checking or UpdateStep.Downloading);
        AutomaticUpdatesBox.Visibility = _updater is null ? Visibility.Collapsed : Visibility.Visible;
        UpdateVersionText.Text = $"Version {Updater.OwnVersion}";
        UpdateStatusText.Text = _updater?.Step switch
        {
            null => "This copy was not made by the release script, so it does not update itself.",
            UpdateStep.Checking => "Checking GitHub…",
            UpdateStep.UpToDate => "Up to date.",
            UpdateStep.WaitingForMcc => $"Version {version} is available. It downloads when MCC is closed.",
            UpdateStep.Downloading => $"Downloading version {version}…",
            UpdateStep.Ready when mcc => $"Version {version} is ready. Close MCC to install it now.",
            UpdateStep.Ready when AutomaticUpdatesBox.IsChecked == true => $"Version {version} is ready. It installs when you close the Toolbox, or restart now.",
            UpdateStep.Ready => $"Version {version} is ready.",
            UpdateStep.Failed => "Could not get the update. See the Log page.",
            _ => "Not checked yet."
        };
    }

    private async void CheckForUpdates_Click(object sender, RoutedEventArgs e)
    {
        if (_updater is not null) await _updater.CheckAsync();
    }

    private void AutomaticUpdates_Click(object sender, RoutedEventArgs e)
    {
        App.SaveSetupPreference(AutomaticUpdates, AutomaticUpdatesBox.IsChecked == true);
        RenderUpdates();
    }

    private void RestartForUpdate_Click(object sender, RoutedEventArgs e)
    {
        if (Updater.IsMccRunning()) RenderUpdates();
        else if (StartUpdateInstaller(restart: true)) Close();
    }

    /// <summary>Called when the app has closed, so an update that is ready is there next time.</summary>
    internal void InstallUpdateAfterClosing()
    {
        if (AutomaticUpdatesBox.IsChecked == true) StartUpdateInstaller(restart: false);
    }

    private bool StartUpdateInstaller(bool restart)
    {
        if (_updater is null || _updateInstallerStarted) return false;
        try { _updateInstallerStarted = _updater.StartInstaller(Environment.ProcessPath!, restart, mayAsk: restart); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or Win32Exception)
        {
            AppendLog("[UPDATE]", $"The update was not installed: {ex.Message}", "#FF6A00");
            if (restart) SetStatus("The update was not installed. See the Log page.", "#FF6A00");
        }
        return _updateInstallerStarted;
    }
}
