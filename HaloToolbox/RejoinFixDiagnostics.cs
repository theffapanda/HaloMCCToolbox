using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace HaloToolbox;

internal static class RejoinFixPaths
{
    public static string RootDirectory => Path.Combine(App.ToolboxDataRoot, "RejoinFix");

    public static string LastHandleFile => Path.Combine(RootDirectory, "last-handle.json");
    public static string LastMatchSessionFile => Path.Combine(RootDirectory, "last-match-session.json");
    public static string LastSquadStateFile => Path.Combine(RootDirectory, "last-squad-state.json");
    public static string LastGameServerFile => Path.Combine(RootDirectory, "last-game-server.json");
    public static string LastMatchmakingPingsFile => Path.Combine(RootDirectory, "last-matchmaking-pings.json");
    public static string LastSmartMatchTicketFile => Path.Combine(RootDirectory, "last-smartmatch-ticket.json");
    public static string DualQueueLogFile => Path.Combine(RootDirectory, "dual-queue.log");
    public static string DualQueueLearnedFile(string queue) => Path.Combine(RootDirectory, $"dual-queue-{queue}.json");
    public static string PlaylistScheduleFile => Path.Combine(RootDirectory, "playlist-schedule.json");
    public static string PlaylistDatabaseFile => Path.Combine(RootDirectory, "playlist-database.xml");
    public static string MenuSwitchPicturesDirectory => Path.Combine(RootDirectory, "menu-switch");
    public static string MultiQueueOptionsFile => Path.Combine(RootDirectory, "multi-queue-options.json");
    public static string DualQueueSelectionFile => Path.Combine(RootDirectory, "dual-queue-selection.txt");
    public static string SmartMatchAuthFile => Path.Combine(RootDirectory, "smartmatch-auth.dat");
    public static string LastMatchTicketSessionDocumentFile => Path.Combine(RootDirectory, "last-match-ticket-session-document.json");
    public static string LastMatchmakingSessionDocumentFile => Path.Combine(RootDirectory, "last-matchmaking-session-document.json");
    public static string BanSpartanTokenFile => Path.Combine(RootDirectory, "ban-spartan-token.dat");
    public static string ProxyRootCertificateFile => Path.Combine(RootDirectory, "proxy-root.pfx");
    public static string RecentLogFile => Path.Combine(RootDirectory, "rejoin-fix.log");
    public static string MatchmakingTraceFile => Path.Combine(RootDirectory, "matchmaking-trace.log");
    public static string MatchmakingTracePreviousFile => Path.Combine(RootDirectory, "matchmaking-trace.previous.log");
    public static string NetworkTestFile => Path.Combine(RootDirectory, "network-test.txt");

    public static void EnsureRootDirectory() => Directory.CreateDirectory(RootDirectory);

    public static IReadOnlyList<string> GetExportFiles()
    {
        EnsureRootDirectory();

        string[] preferred =
        {
            RecentLogFile,
            MatchmakingTraceFile,
            MatchmakingTracePreviousFile,
            NetworkTestFile,
            LastHandleFile,
            LastMatchSessionFile,
            LastSquadStateFile,
            LastGameServerFile,
            LastMatchmakingPingsFile,
            LastSmartMatchTicketFile,
            LastMatchTicketSessionDocumentFile,
            LastMatchmakingSessionDocumentFile,
        };

        return preferred.Where(File.Exists).ToArray();
    }
}

internal static class RejoinFixDiagnostics
{
    private static readonly object Sync = new();
    private const int MaxEntries = 100;

    public static void Info(string category, string message) => Write("INFO", category, message);
    public static void Warn(string category, string message) => Write("WARN", category, message);
    public static void Error(string category, string message) => Write("ERROR", category, message);

    public static void Write(string level, string category, string message)
    {
        lock (Sync)
        {
            RejoinFixPaths.EnsureRootDirectory();

            var line = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [{level}] [{category}] {message}";
            // The recent log keeps too few lines to cover a whole double-queue attempt.
            if (category is "dual-queue" or "lobby-scout" or "restore")
            {
                try
                {
                    var history = new FileInfo(RejoinFixPaths.DualQueueLogFile);
                    if (history.Exists && history.Length > 1_000_000) history.Delete();
                    File.AppendAllText(history.FullName, line + Environment.NewLine);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            }
            List<string> lines;
            try
            {
                lines = File.Exists(RejoinFixPaths.RecentLogFile)
                    ? File.ReadAllLines(RejoinFixPaths.RecentLogFile).Where(l => !string.IsNullOrWhiteSpace(l)).ToList()
                    : new List<string>();
            }
            catch
            {
                lines = new List<string>();
            }

            lines.Add(line);
            if (lines.Count > MaxEntries)
                lines = lines.Skip(lines.Count - MaxEntries).ToList();

            File.WriteAllLines(RejoinFixPaths.RecentLogFile, lines);
        }
    }
}
