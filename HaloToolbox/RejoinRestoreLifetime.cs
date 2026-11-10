namespace HaloToolbox;

internal sealed record MccExitObservation(
    long WatchId, int ProcessId, DateTime? ProcessStartedAtUtc,
    DateTime? ExitedAtUtc, DateTime ObservedAtUtc, int? ExitCode, long WatcherEpoch = 0);

internal enum RejoinExitArmResult
{
    Armed,
    AlreadyCovered,
    OlderThanSavedMatch,
    UncertainExitTime,
}

internal static class RejoinRestoreLifetime
{
    // Observation time is an upper bound on the exit, not its physical time.
    // Never discard an already captured replacement identity based on that
    // upper bound alone. A later process start is independent lifetime proof.
    internal static RejoinExitArmResult DecideExit(
        MccExitObservation exit, DateTime savedMatchAtUtc,
        bool pending, DateTime restoreBoundaryAtUtc)
    {
        if ((exit.ExitedAtUtc ?? exit.ObservedAtUtc) < savedMatchAtUtc)
            return RejoinExitArmResult.OlderThanSavedMatch;
        if (!pending)
            return RejoinExitArmResult.Armed;
        if (exit.ExitedAtUtc is { } exitedAt)
            return exitedAt <= restoreBoundaryAtUtc
                ? RejoinExitArmResult.AlreadyCovered : RejoinExitArmResult.Armed;
        if (exit.ObservedAtUtc <= restoreBoundaryAtUtc)
            return RejoinExitArmResult.AlreadyCovered;
        return exit.ProcessStartedAtUtc is { } startedAt && startedAt >= restoreBoundaryAtUtc
            ? RejoinExitArmResult.Armed : RejoinExitArmResult.UncertainExitTime;
    }
}

internal sealed record RejoinProcessWatch<T>(long Id, int ProcessId, DateTime? StartedAtUtc, T Process, long Epoch)
    where T : class;

// Own the exact watched object, not just its recyclable PID. Both polling and
// Exited must claim the same ticket before dispatching or disposing anything.
internal sealed class RejoinProcessWatchRegistry<T> where T : class
{
    private readonly object _lock = new();
    private readonly Dictionary<int, RejoinProcessWatch<T>> _watches = new();
    private long _nextId;
    private long _epoch;

    internal bool IsCurrentEpoch(long epoch)
    {
        lock (_lock) return epoch == _epoch;
    }

    internal static bool HasKnownReplacement(RejoinProcessWatch<T> watch, DateTime? liveStartedAtUtc) =>
        watch.StartedAtUtc is { } oldStart && liveStartedAtUtc is { } newStart && oldStart != newStart;

    internal RejoinProcessWatch<T>? Register(int processId, DateTime? startedAtUtc, T process)
    {
        lock (_lock)
        {
            if (_watches.ContainsKey(processId)) return null;
            var watch = new RejoinProcessWatch<T>(++_nextId, processId, startedAtUtc, process, _epoch);
            _watches.Add(processId, watch);
            return watch;
        }
    }

    internal bool TryClaim(int processId, T process, out RejoinProcessWatch<T>? watch)
    {
        lock (_lock)
        {
            if (_watches.TryGetValue(processId, out var current) && ReferenceEquals(current.Process, process))
            {
                _watches.Remove(processId);
                watch = current;
                return true;
            }
            watch = null;
            return false;
        }
    }

    internal RejoinProcessWatch<T>[] Snapshot()
    {
        lock (_lock) return _watches.Values.ToArray();
    }

    internal RejoinProcessWatch<T>[] Clear()
    {
        lock (_lock)
        {
            var watches = _watches.Values.ToArray();
            _watches.Clear();
            _epoch++;
            return watches;
        }
    }
}
