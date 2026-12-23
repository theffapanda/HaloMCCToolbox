using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace HaloToolbox;

public partial class PlayerProfileView : UserControl
{
    private readonly Func<string, Task<PlayerProfile>> _fetchAsync;
    private PlayerProfile? _profile;
    private bool _loading;

    public PlayerProfileView(Func<string, Task<PlayerProfile>> fetchAsync)
    {
        InitializeComponent();
        _fetchAsync = fetchAsync;
        Loaded += (_, _) => TargetBox.Focus();
    }

    private void TargetBox_TextChanged(object sender, TextChangedEventArgs e) => UpdatePullButton();

    private void UpdatePullButton() =>
        PullButton.IsEnabled = !_loading && !string.IsNullOrWhiteSpace(TargetBox.Text);

    private async void TargetBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter)
            return;
        e.Handled = true;
        await PullAsync();
    }

    private async void Pull_Click(object sender, RoutedEventArgs e) => await PullAsync();

    private async Task PullAsync()
    {
        string target = TargetBox.Text.Trim();
        if (_loading || target.Length == 0)
            return;

        _loading = true;
        TargetBox.IsEnabled = false;
        UpdatePullButton();
        _profile = null;
        ProfilePanel.Visibility = Visibility.Collapsed;
        SetStatus($"Pulling {target} from Halo Waypoint...", "MutedBrush");
        try
        {
            Show(await _fetchAsync(target));
        }
        catch (Exception ex)
        {
            SetStatus(ex is OperationCanceledException
                ? "Halo Waypoint took too long to answer. Try again."
                : ex.Message, "OrangeBrush");
        }
        finally
        {
            _loading = false;
            TargetBox.IsEnabled = true;
            UpdatePullButton();
        }
    }

    internal void Show(PlayerProfile profile)
    {
        _profile = profile;
        NameText.Text = profile.ClanTag.Length > 0 ? $"{profile.Target}  [{profile.ClanTag}]" : profile.Target;
        XuidText.Text = $"XUID {profile.Xuid}";
        SkillText.Text = profile.OverallSkillRank?.ToString() ?? "—";
        KdText.Text = profile.KillDeathRatio.ToString("F2");
        KdDetailText.Text = $"{profile.Kills:N0}K / {profile.Deaths:N0}D / {profile.Assists:N0}A";
        WinText.Text = $"{profile.WinRate:F1}%";
        WinDetailText.Text = $"{profile.Wins:N0}W / {profile.Losses:N0}L";
        TimeText.Text = $"{profile.TimePlayedSeconds / 3600:N0} h";
        TimeDetailText.Text = $"{profile.Games:N0} games · {profile.Xp:N0} XP";
        RanksGrid.ItemsSource = profile.Ranks;
        RanksGrid.SelectedItem = profile.Ranks.FirstOrDefault(x => x.HasCopies);
        ProfilePanel.Visibility = Visibility.Visible;

        int mismatches = profile.Ranks.Count(x => x.IsMismatch);
        if (!profile.RanksLoaded)
            SetStatus("Profile loaded, but playlist ranks could not be read. Try again.", "OrangeBrush");
        else if (mismatches > 0)
            SetStatus($"{mismatches} playlist(s) have a different rank under an altered stat name. Every copy is listed under the selected playlist.", "OrangeBrush");
        else
            SetStatus("No differing rank was found in the spellings checked. This does not rule out a level lock.", "MutedBrush");
    }

    private void SetStatus(string text, string brush)
    {
        StatusText.Text = text;
        StatusText.Foreground = (Brush)FindResource(brush);
    }

    private void Copy_Click(object sender, RoutedEventArgs e)
    {
        if (_profile is null)
            return;
        try
        {
            Clipboard.SetText(_profile.ToReport());
            SetStatus("Profile report copied.", "GreenBrush");
        }
        catch (System.Runtime.InteropServices.ExternalException)
        {
            SetStatus("The clipboard is in use by another program. Try again.", "OrangeBrush");
        }
    }
}
