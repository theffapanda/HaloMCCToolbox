using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace HaloToolbox;

/// <summary>
/// Undo for the Theater library: delete, rename and restore.
/// Deleted films are moved to a holding folder instead of being erased, so they
/// can be put back. The holding folder is emptied the next time the Toolbox starts.
/// </summary>
public partial class Theater
{
    private static readonly string UndoRoot = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "HaloMCCToolbox", "TheaterUndo");

    private const int UndoLimit = 20;

    private abstract record UndoStep(string Label);

    private sealed record RenameUndo(string Label, string Key, string? PreviousName) : UndoStep(Label);

    private sealed record HeldFile(string HeldPath, string OriginalPath);

    private sealed record DeleteUndo(
        string Label, string Folder, List<HeldFile> Files, Dictionary<string, string> Names) : UndoStep(Label);

    private sealed record RestoreUndo(string Label, RestoreLog Log) : UndoStep(Label);

    /// <summary>What a restore changed in the MCC theater folders.</summary>
    private sealed class RestoreLog
    {
        /// <summary>Films copied into MCC that were not there before.</summary>
        public List<(string Backup, string Source)> Created { get; } = new();

        /// <summary>Oldest active films removed from MCC to stay under the limit.</summary>
        public List<(string Backup, string Source)> RotatedOut { get; } = new();

        public bool IsEmpty => Created.Count == 0 && RotatedOut.Count == 0;
    }

    private readonly List<UndoStep> _undo = new();
    private bool _undoFolderPurged;

    private void InitUndo()
    {
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Z || Keyboard.Modifiers != ModifierKeys.Control) return;
            if (e.OriginalSource is TextBox || _undo.Count == 0) return;
            UndoLast();
            e.Handled = true;
        };
        UpdateUndoButton();
    }

    /// <summary>Removes films left in the holding folder by an earlier run.</summary>
    private void PurgeOldUndoFiles()
    {
        if (_undoFolderPurged) return;
        _undoFolderPurged = true;
        try
        {
            if (!Directory.Exists(UndoRoot)) return;
            foreach (var folder in Directory.GetDirectories(UndoRoot))
                TryDeleteFolder(folder);
        }
        catch { /* non-critical */ }
    }

    private void PushUndo(UndoStep step)
    {
        _undo.Add(step);
        while (_undo.Count > UndoLimit)
        {
            if (_undo[0] is DeleteUndo old) TryDeleteFolder(old.Folder);
            _undo.RemoveAt(0);
        }
        UpdateUndoButton();
    }

    private void UpdateUndoButton()
    {
        if (BtnUndo is null) return;
        BtnUndo.IsEnabled = _undo.Count > 0;
        BtnUndo.ToolTip = _undo.Count > 0
            ? $"Undo {_undo[^1].Label} (Ctrl+Z)"
            : "Nothing to undo";
    }

    private void BtnUndo_Click(object sender, RoutedEventArgs e) => UndoLast();

    private void UndoLast()
    {
        if (_undo.Count == 0)
        {
            UpdateStatus("Nothing to undo.");
            return;
        }

        var step = _undo[^1];
        _undo.RemoveAt(_undo.Count - 1);

        int failed = step switch
        {
            RenameUndo rename => UndoRename(rename),
            DeleteUndo delete => UndoDelete(delete),
            RestoreUndo restore => UndoRestore(restore),
            _ => 0
        };

        InitialScan();
        UpdateStatus(failed == 0
            ? $"Undid {step.Label}."
            : $"Undid {step.Label}; {failed} file(s) could not be put back.");
        UpdateUndoButton();
    }

    // ── Rename ─────────────────────────────────────────────────────────────────

    private void RecordRename(TheaterClip clip, string? previousName)
    {
        if (string.Equals(previousName, clip.CustomName, StringComparison.Ordinal)) return;
        PushUndo(new RenameUndo($"rename of \"{clip.DisplayName}\"", CustomNamesKey(clip), previousName));
    }

    private int UndoRename(RenameUndo step)
    {
        if (step.PreviousName is null)
            _customNames.Remove(step.Key);
        else
            _customNames[step.Key] = step.PreviousName;

        var clip = _clips.FirstOrDefault(c =>
            string.Equals(CustomNamesKey(c), step.Key, StringComparison.OrdinalIgnoreCase));
        if (clip is not null)
            clip.CustomName = step.PreviousName;

        SaveCustomNames();
        return 0;
    }

    // ── Delete ─────────────────────────────────────────────────────────────────

    private static string NewUndoFolder() =>
        Path.Combine(UndoRoot, DateTime.Now.ToString("yyyyMMdd-HHmmss-fff"));

    /// <summary>Moves a file into the holding folder and notes where it came from.</summary>
    private static void HoldFile(string path, string folder, string kind, string gameKey, List<HeldFile> held)
    {
        var target = Path.Combine(folder, kind, gameKey, Path.GetFileName(path));
        Directory.CreateDirectory(Path.GetDirectoryName(target)!);
        File.Move(path, target, overwrite: true);
        held.Add(new HeldFile(target, path));
    }

    /// <summary>Puts back files held for a clip whose delete did not finish.</summary>
    private static void ReleaseHeldFiles(List<HeldFile> held, int fromIndex)
    {
        for (int i = held.Count - 1; i >= fromIndex; i--)
        {
            try
            {
                File.Move(held[i].HeldPath, held[i].OriginalPath, overwrite: false);
                held.RemoveAt(i);
            }
            catch { /* stays held, so undo can still return it */ }
        }
    }

    private int UndoDelete(DeleteUndo step)
    {
        int failed = 0;
        foreach (var file in step.Files)
        {
            try
            {
                if (!File.Exists(file.HeldPath)) { failed++; continue; }
                Directory.CreateDirectory(Path.GetDirectoryName(file.OriginalPath)!);
                if (File.Exists(file.OriginalPath))
                    File.Delete(file.HeldPath); // MCC or the backup monitor already put one back
                else
                    File.Move(file.HeldPath, file.OriginalPath);
            }
            catch { failed++; }
        }

        foreach (var (key, name) in step.Names)
            _customNames[key] = name;
        if (step.Names.Count > 0)
            SaveCustomNames();

        if (failed == 0)
            TryDeleteFolder(step.Folder);
        return failed;
    }

    // ── Restore ────────────────────────────────────────────────────────────────

    private int UndoRestore(RestoreUndo step)
    {
        int failed = 0;

        // Take the restored films back out of MCC. Each one still has its backup.
        foreach (var (backup, source) in step.Log.Created)
        {
            try
            {
                if (File.Exists(backup) && File.Exists(source))
                    File.Delete(source);
            }
            catch { failed++; }
        }

        // Return the films that were rotated out to make room.
        foreach (var (backup, source) in step.Log.RotatedOut)
        {
            try
            {
                if (File.Exists(source)) continue;
                if (!File.Exists(backup)) { failed++; continue; }
                Directory.CreateDirectory(Path.GetDirectoryName(source)!);
                File.Copy(backup, source, overwrite: false);
            }
            catch { failed++; }
        }

        return failed;
    }

    private static void TryDeleteFolder(string folder)
    {
        try
        {
            if (Directory.Exists(folder))
                Directory.Delete(folder, recursive: true);
        }
        catch { /* non-critical; retried at next start */ }
    }
}
