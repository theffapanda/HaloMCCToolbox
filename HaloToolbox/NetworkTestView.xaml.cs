using System.IO;
using System.Windows;
using System.Windows.Controls;

namespace HaloToolbox;

public partial class NetworkTestView : UserControl
{
    private readonly Func<IEnumerable<string>> _toolboxState;
    private readonly Action<bool> _advancedLoggingChanged;
    private readonly Func<bool, Task> _setXboxFix;
    private readonly Func<string> _xboxFixSummary;
    private bool _running;

    public NetworkTestView(
        Func<IEnumerable<string>> toolboxState,
        Action<bool> advancedLoggingChanged,
        Func<bool, Task> setXboxFix,
        Func<string> xboxFixSummary)
    {
        InitializeComponent();
        _toolboxState = toolboxState;
        _advancedLoggingChanged = advancedLoggingChanged;
        _setXboxFix = setXboxFix;
        _xboxFixSummary = xboxFixSummary;
        AdvancedLoggingBox.IsChecked = MatchmakingTrace.Enabled;
        RefreshXboxFix();
    }

    /// <summary>Shows whether the detour is really in place on this PC, and the Toolbox's latest word on it.</summary>
    public void RefreshXboxFix()
    {
        XboxFixBox.IsChecked = XboxRouteRescue.IsInstalled();
        XboxFixStatus.Text = _xboxFixSummary();
    }

    private async void XboxFix_Click(object sender, RoutedEventArgs e)
    {
        bool on = XboxFixBox.IsChecked == true;
        XboxFixBox.IsEnabled = false;
        XboxFixStatus.Text = on ? "Turning the fix on..." : "Turning the fix off...";
        try
        {
            await _setXboxFix(on);
        }
        finally
        {
            XboxFixBox.IsEnabled = true;
            RefreshXboxFix();
        }
    }

    private void AdvancedLogging_Click(object sender, RoutedEventArgs e) =>
        _advancedLoggingChanged(AdvancedLoggingBox.IsChecked == true);

    private async void Run_Click(object sender, RoutedEventArgs e)
    {
        if (_running || sender is not Button { Tag: string test })
            return;

        _running = true;
        TestButtons.IsEnabled = false;
        CopyButton.IsEnabled = false;
        ResultsBox.Clear();
        SetStatus(test is "All" or "Route" ? "Testing... the route trace takes about 15 seconds." : "Testing...", "MutedBrush");

        var run = new NetworkTestRun(line => Dispatcher.BeginInvoke(() =>
        {
            ResultsBox.AppendText(line + Environment.NewLine);
            ResultsBox.ScrollToEnd();
        }));
        try
        {
            // Off the UI thread: the adapter and proxy readouts block for a moment.
            var toolboxState = _toolboxState().ToArray();
            await Task.Run(async () =>
            {
                run.Preamble();
                switch (test)
                {
                    case "Services": await run.ServicesAsync(); break;
                    case "Path": await run.ConnectionPathAsync(); break;
                    case "Route": await run.RouteTraceAsync(); break;
                    case "Environment": run.ProxyAndAdapters(toolboxState); break;
                    default: await run.RunAllAsync(toolboxState); break;
                }
            });

            if (run.Failed > 0)
                SetStatus($"{run.Failed} check{(run.Failed == 1 ? "" : "s")} failed, {run.Passed} passed. See the [FAIL] lines below.", "OrangeBrush");
            else if (run.Passed > 0)
                SetStatus($"All {run.Passed} checks passed.", "GreenBrush");
            else
                SetStatus("Done. This test only reports; it has no pass or fail.", "MutedBrush");
        }
        catch (Exception ex)
        {
            run.Line($"[FAIL] The test stopped early: {ex.GetBaseException().Message}");
            SetStatus("The test stopped early. See the last line below.", "OrangeBrush");
        }
        finally
        {
            SaveResults(run.Text);
            _running = false;
            TestButtons.IsEnabled = true;
            CopyButton.IsEnabled = true;
        }
    }

    /// <summary>The latest results go into the diagnostics export whether or not advanced logging is on.</summary>
    private static void SaveResults(string text)
    {
        try
        {
            RejoinFixPaths.EnsureRootDirectory();
            File.WriteAllText(RejoinFixPaths.NetworkTestFile, text);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
        }
    }

    private void Copy_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            Clipboard.SetText(ResultsBox.Text);
            SetStatus("Results copied.", "GreenBrush");
        }
        catch (Exception ex)
        {
            SetStatus($"Could not copy: {ex.Message}", "OrangeBrush");
        }
    }

    private void SetStatus(string text, string brushKey)
    {
        StatusText.Text = text;
        StatusText.SetResourceReference(TextBlock.ForegroundProperty, brushKey);
    }
}
