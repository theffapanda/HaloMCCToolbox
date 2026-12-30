using System.ComponentModel;
using System.Windows;
using System.Windows.Threading;

namespace HaloToolbox
{
    /// <summary>
    /// Runs the Xbox real-time service check and turns the relay detour on or off.
    /// See <see cref="XboxRouteRescue"/> for what the detour is and why it exists.
    ///
    /// The player can also set it by hand on the Network Test tab. A choice made by
    /// hand wins over the check: a detour they turned on is never removed
    /// automatically, and one they turned off is never offered again until they
    /// turn it back on.
    /// </summary>
    public partial class MainWindow
    {
        private const string XboxRouteManualOnPreference = "XboxRelayManualOn";
        private const string XboxRouteManualOffPreference = "XboxRelayManualOff";

        private readonly SemaphoreSlim _xboxRouteLock = new(1, 1);
        private DispatcherTimer? _xboxRouteTimer;
        private bool _xboxRoutePromptDeclined;
        private string _xboxRouteState = "not checked yet";
        private string _xboxRouteSummary = "Checking this connection...";

        private string XboxRouteStateLine => $"Xbox real-time service detour: {_xboxRouteState}";

        /// <summary>The latest plain-words status, for the switch on the Network Test tab.</summary>
        internal string XboxRouteSummary => _xboxRouteSummary;

        private void StartXboxRouteRescue()
        {
            _xboxRouteTimer = new DispatcherTimer { Interval = TimeSpan.FromMinutes(5) };
            _xboxRouteTimer.Tick += async (_, _) => await CheckXboxRouteAsync(atStartup: false);
            _xboxRouteTimer.Start();
            Closed += (_, _) => _xboxRouteTimer.Stop();
            _ = CheckXboxRouteAsync(atStartup: true);
        }

        private void SetXboxRouteState(string state, string logLine, string colorHex)
        {
            if (_xboxRouteState == state)
                return;

            _xboxRouteState = state;
            _xboxRouteSummary = logLine;
            AppendLog("[XBOX]", logLine, colorHex);
            MatchmakingTrace.Write("relay", logLine);
            _networkTestTab?.RefreshXboxFix();
        }

        private async Task CheckXboxRouteAsync(bool atStartup)
        {
            if (!await _xboxRouteLock.WaitAsync(0))
                return;

            try
            {
                bool installed = XboxRouteRescue.IsInstalled();
                bool manualOn = App.LoadSetupPreference(XboxRouteManualOnPreference);
                bool manualOff = App.LoadSetupPreference(XboxRouteManualOffPreference);

                XboxRouteRescue.Result? direct = await Task.Run(XboxRouteRescue.TestDirectAsync);
                if (direct is null)
                    return;

                if (direct.Value.Ok)
                {
                    if (!installed)
                        SetXboxRouteState("off, not needed",
                            "Xbox's real-time service is reachable on this connection. No detour needed.", "#39FF14");
                    else if (manualOn)
                        SetXboxRouteState("ON, turned on by you",
                            "Xbox connection fix is ON because you turned it on. This connection can also reach Xbox directly.", "#00C8FF");
                    else
                        await RemoveXboxRouteDetourAsync(atStartup);
                    return;
                }

                // The direct route failed. Make sure it is this one route and not the whole connection.
                if (!await Task.Run(XboxRouteRescue.TestControlAsync))
                {
                    if (!installed)
                        SetXboxRouteState("off, internet connection not answering",
                            "Xbox's services are not answering at all right now. No detour set up.", "#FF6A00");
                    return;
                }

                XboxRouteRescue.Result relay = await Task.Run(XboxRouteRescue.TestRelayAsync);
                if (installed)
                {
                    if (relay.Ok)
                        SetXboxRouteState("ON",
                            "Your internet provider cannot reach Xbox's real-time service, so that one connection is going through the Toolbox relay.", "#00C8FF");
                    else
                        SetXboxRouteState("ON, but the relay is not answering",
                            $"The detour is on but the Toolbox relay is not answering ({relay.Detail}). MCC may get stuck on \"checking for rejoins\".", "#FF2D55");
                    return;
                }

                if (!relay.Ok)
                {
                    SetXboxRouteState("off, relay not reachable",
                        $"Your internet provider cannot reach Xbox's real-time service ({direct.Value.Detail}), and the Toolbox relay is not reachable either ({relay.Detail}).", "#FF2D55");
                    return;
                }

                if (manualOff)
                {
                    SetXboxRouteState("off, turned off by you",
                        "Your internet provider cannot reach Xbox's real-time service. The Xbox connection fix is off because you turned it off; turn it on from the Network Test tab.", "#FF6A00");
                    return;
                }

                if (_xboxRoutePromptDeclined)
                    return;

                await OfferXboxRouteDetourAsync(direct.Value.Detail);
            }
            catch (Exception ex)
            {
                AppendLog("[XBOX]", $"Xbox connection check failed: {ex.Message}", "#FF6A00");
            }
            finally
            {
                _xboxRouteLock.Release();
            }
        }

        private async Task OfferXboxRouteDetourAsync(string directFailure)
        {
            AppendLog("[XBOX]", $"Your internet provider cannot reach Xbox's real-time service ({directFailure}).", "#FF6A00");
            MatchmakingTrace.Write("relay", $"Direct route to {XboxRouteRescue.ServiceHost} failed ({directFailure}); the relay answers. Offering the detour.");

            MessageBoxResult answer = ToolboxDialog.Show(
                this,
                "Your internet provider can't reach one of Xbox's services right now. " +
                "That is what leaves MCC stuck on \"checking for rejoins\".\n\n" +
                "The Toolbox can send that one connection through its own relay server. " +
                "Your game connection is not affected, and the relay cannot read anything.\n\n" +
                "Windows will ask for permission once. Turn the fix on?",
                "Xbox connection fix",
                MessageBoxButton.YesNo,
                MessageBoxImage.Information);

            if (answer != MessageBoxResult.Yes)
            {
                _xboxRoutePromptDeclined = true;
                SetXboxRouteState("off, declined",
                    "Xbox connection fix was not turned on. You can turn it on from the Network Test tab.", "#FF6A00");
                return;
            }

            if (await InstallXboxRouteDetourAsync())
                SetXboxRouteState("ON",
                    "Xbox connection fix is ON: the real-time service now goes through the Toolbox relay. It stays on while the Toolbox is closed.", "#39FF14");
            else
                _xboxRoutePromptDeclined = true;
        }

        /// <summary>Runs the setup. False, with the reason logged, when it did not end up installed.</summary>
        private async Task<bool> InstallXboxRouteDetourAsync()
        {
            try
            {
                await RunPowerShellAsync(XboxRouteRescue.BuildInstallScript(), elevated: !IsRunningAsAdministrator(), timeoutMs: 90000);
            }
            catch (Win32Exception)
            {
                SetXboxRouteState("off, permission not given",
                    "Xbox connection fix was not turned on: Windows permission was not given.", "#FF6A00");
                return false;
            }
            catch (Exception ex)
            {
                SetXboxRouteState("off, could not be set up",
                    $"Xbox connection fix could not be set up: {ex.Message}", "#FF2D55");
                return false;
            }

            if (TryGetMccProcessId() is not null)
                ToolboxDialog.Show(this,
                    "The fix is on. Close MCC and start it again so it picks up the new connection.",
                    "Xbox connection fix", MessageBoxButton.OK, MessageBoxImage.Information);
            return true;
        }

        private async Task RemoveXboxRouteDetourAsync(bool atStartup)
        {
            // Taking the detour away could drop MCC's live connection, so only do it
            // when the Toolbox starts and MCC is closed.
            if (!atStartup || TryGetMccProcessId() is not null)
            {
                SetXboxRouteState("ON, no longer needed",
                    "Xbox's real-time service is reachable directly again. The detour will be removed the next time the Toolbox starts with MCC closed, or turn it off from the Network Test tab.", "#00C8FF");
                return;
            }

            try
            {
                if (!IsRunningAsAdministrator())
                    ToolboxDialog.Show(this,
                        "Your internet provider can reach Xbox directly again, so the Toolbox relay is no longer needed.\n\n" +
                        "Windows will ask for permission once to remove it.",
                        "Xbox connection fix", MessageBoxButton.OK, MessageBoxImage.Information);

                await RunPowerShellAsync(XboxRouteRescue.BuildRemoveScript(), elevated: !IsRunningAsAdministrator(), timeoutMs: 60000);
                SetXboxRouteState("off, not needed",
                    "Xbox's real-time service is reachable directly again. The detour was removed.", "#39FF14");
            }
            catch (Exception ex)
            {
                SetXboxRouteState("ON, no longer needed",
                    $"The detour is no longer needed but could not be removed ({ex.Message}). It still works, and the Toolbox will try again next start.", "#FF6A00");
            }
        }

        /// <summary>
        /// REMOVE TOOLBOX TRACES takes the detour away itself. Stop checking, so the
        /// Toolbox does not offer it again in the same session.
        /// </summary>
        private void StopXboxRouteRescueForCleanup()
        {
            _xboxRouteTimer?.Stop();
            _xboxRoutePromptDeclined = true;
            _xboxRouteState = "removed with Toolbox traces";
            _xboxRouteSummary = "Removed with the rest of the Toolbox traces. Restart the Toolbox to check this connection again.";
            _networkTestTab?.RefreshXboxFix();
        }

        // ── The switch on the Network Test tab ────────────────────────────────────

        /// <summary>
        /// Turns the detour on or off because the player asked, whatever the check found.
        /// The choice is remembered so the check does not undo it.
        /// </summary>
        internal async Task SetXboxRouteDetourByHandAsync(bool on)
        {
            await _xboxRouteLock.WaitAsync();
            try
            {
                if (on)
                {
                    XboxRouteRescue.Result relay = await Task.Run(XboxRouteRescue.TestRelayAsync);
                    if (!relay.Ok)
                    {
                        SetXboxRouteState("off, relay not reachable",
                            $"Xbox connection fix was not turned on: the Toolbox relay is not reachable from this connection ({relay.Detail}).", "#FF2D55");
                        return;
                    }

                    if (!XboxRouteRescue.IsInstalled() && !await InstallXboxRouteDetourAsync())
                        return;

                    App.SaveSetupPreference(XboxRouteManualOnPreference, true);
                    App.SaveSetupPreference(XboxRouteManualOffPreference, false);
                    SetXboxRouteState("ON, turned on by you",
                        "Xbox connection fix is ON because you turned it on: the real-time service goes through the Toolbox relay. It stays on while the Toolbox is closed.", "#39FF14");
                    return;
                }

                if (XboxRouteRescue.IsInstalled())
                {
                    try
                    {
                        await RunPowerShellAsync(XboxRouteRescue.BuildRemoveScript(), elevated: !IsRunningAsAdministrator(), timeoutMs: 60000);
                    }
                    catch (Win32Exception)
                    {
                        SetXboxRouteState("ON, removal not permitted",
                            "Xbox connection fix is still ON: Windows permission to remove it was not given.", "#FF6A00");
                        return;
                    }
                    catch (Exception ex)
                    {
                        SetXboxRouteState("ON, could not be removed",
                            $"Xbox connection fix is still ON: it could not be removed ({ex.Message}).", "#FF2D55");
                        return;
                    }
                }

                App.SaveSetupPreference(XboxRouteManualOnPreference, false);
                App.SaveSetupPreference(XboxRouteManualOffPreference, true);
                SetXboxRouteState("off, turned off by you",
                    "Xbox connection fix is OFF because you turned it off. The Toolbox will not turn it on by itself." +
                    (TryGetMccProcessId() is not null ? " Restart MCC so it reconnects directly." : ""), "#00C8FF");
            }
            catch (Exception ex)
            {
                AppendLog("[XBOX]", $"Xbox connection fix change failed: {ex.Message}", "#FF6A00");
            }
            finally
            {
                _xboxRouteLock.Release();
            }
        }
    }
}
