using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace AudioRoute;

internal sealed record PendingSessionVolumeCommit(MixerVolumeChangedEventArgs Change, SessionCardControl? SourceCard);
internal sealed record SessionVolumeCommitFailure(PendingSessionVolumeCommit Commit, Exception Exception);
internal sealed record SessionVolumeCommitBatchResult(
    IReadOnlyList<PendingSessionVolumeCommit> Succeeded,
    IReadOnlyList<PendingSessionVolumeCommit> Deferred,
    IReadOnlyList<SessionVolumeCommitFailure> Failures);

internal sealed class SessionVolumeCommitQueue
{
    private readonly AudioChangeMonitor audioChangeMonitor;
    private readonly StaThreadDispatcher commitDispatcher;
    private readonly Func<bool> isExitRequested;
    private readonly Action<IReadOnlyList<PendingSessionVolumeCommit>, IReadOnlyList<PendingSessionVolumeCommit>> onSessionCommitsCompleted;
    private readonly Action<IReadOnlyList<SessionVolumeCommitFailure>> onSessionCommitsFailed;

    private readonly object sessionSync = new();
    private readonly Dictionary<string, PendingSessionVolumeCommit> pendingSessionCommits = new(StringComparer.OrdinalIgnoreCase);
    private bool isSessionFlushRunning;

    private readonly object masterSync = new();
    private float? pendingMasterVolume;
    private bool? pendingMasterMute;
    private bool isMasterFlushRunning;

    public SessionVolumeCommitQueue(
        AudioChangeMonitor audioChangeMonitor,
        StaThreadDispatcher commitDispatcher,
        Func<bool> isExitRequested,
        Action<IReadOnlyList<PendingSessionVolumeCommit>, IReadOnlyList<PendingSessionVolumeCommit>> onSessionCommitsCompleted,
        Action<IReadOnlyList<SessionVolumeCommitFailure>> onSessionCommitsFailed)
    {
        this.audioChangeMonitor = audioChangeMonitor;
        this.commitDispatcher = commitDispatcher;
        this.isExitRequested = isExitRequested;
        this.onSessionCommitsCompleted = onSessionCommitsCompleted;
        this.onSessionCommitsFailed = onSessionCommitsFailed;
    }

    public void EnqueueSessionChange(MixerVolumeChangedEventArgs change, SessionCardControl? sourceCard)
    {
        var shouldStartFlush = false;
        var key = CreateSessionFlowDeviceKey(change.Session.SessionKey, change.Session.Flow, change.Session.VolumeDeviceId);

        lock (sessionSync)
        {
            if (pendingSessionCommits.TryGetValue(key, out var existing))
            {
                var merged = new MixerVolumeChangedEventArgs(
                    change.Session,
                    change.Volume ?? existing.Change.Volume,
                    change.IsMuted ?? existing.Change.IsMuted);
                pendingSessionCommits[key] = new PendingSessionVolumeCommit(merged, sourceCard ?? existing.SourceCard);
            }
            else
            {
                pendingSessionCommits[key] = new PendingSessionVolumeCommit(change, sourceCard);
            }

            if (!isSessionFlushRunning)
            {
                isSessionFlushRunning = true;
                shouldStartFlush = true;
            }
        }

        if (shouldStartFlush)
            _ = FlushSessionCommitsAsync();
    }

    public void EnqueueMasterChange(float? volume, bool? isMuted)
    {
        var shouldStartFlush = false;

        lock (masterSync)
        {
            if (volume.HasValue)
                pendingMasterVolume = volume;
            if (isMuted.HasValue)
                pendingMasterMute = isMuted;

            if (!isMasterFlushRunning)
            {
                isMasterFlushRunning = true;
                shouldStartFlush = true;
            }
        }

        if (shouldStartFlush)
            _ = FlushMasterCommitsAsync();
    }

    private async Task FlushSessionCommitsAsync()
    {
        while (!isExitRequested())
        {
            List<PendingSessionVolumeCommit> batch;
            lock (sessionSync)
            {
                if (pendingSessionCommits.Count == 0)
                {
                    isSessionFlushRunning = false;
                    return;
                }

                batch = pendingSessionCommits.Values.ToList();
                pendingSessionCommits.Clear();
            }

            SessionVolumeCommitBatchResult result;
            try
            {
                result = await commitDispatcher.InvokeAsync(() => ExecuteSessionBatch(batch));
            }
            catch (Exception ex)
            {
                result = new SessionVolumeCommitBatchResult(
                    Array.Empty<PendingSessionVolumeCommit>(),
                    Array.Empty<PendingSessionVolumeCommit>(),
                    batch.Select(commit => new SessionVolumeCommitFailure(commit, ex)).ToArray());
            }

            if (result.Succeeded.Count > 0 || result.Deferred.Count > 0)
                onSessionCommitsCompleted(result.Succeeded, result.Deferred);

            if (result.Failures.Count > 0)
                onSessionCommitsFailed(result.Failures);
        }

        lock (sessionSync)
            isSessionFlushRunning = false;
    }

    private SessionVolumeCommitBatchResult ExecuteSessionBatch(List<PendingSessionVolumeCommit> pendingCommits)
    {
        var succeeded = new List<PendingSessionVolumeCommit>(pendingCommits.Count);
        var deferred = new List<PendingSessionVolumeCommit>();
        var failures = new List<SessionVolumeCommitFailure>();

        foreach (var pendingCommit in pendingCommits)
        {
            try
            {
                var change = pendingCommit.Change;
                var updated = false;
                try
                {
                    updated = audioChangeMonitor.TrySetSessionAudioState(
                        change.Session.SessionKey,
                        change.Session.Flow,
                        change.Session.VolumeDeviceId,
                        change.Volume,
                        change.IsMuted);
                }
                catch (Exception ex)
                {
                    RuntimeLog.WriteException("快速调节音量/静音路径失败，回退到枚举路径", ex);
                }

                if (!updated)
                {
                    updated = AudioSessionService.SetSessionAudioState(
                        change.Session.SessionKey,
                        change.Session.Flow,
                        change.Session.VolumeDeviceId,
                        change.Volume,
                        change.IsMuted);
                }

                if (updated || string.IsNullOrWhiteSpace(change.Session.VolumeDeviceId))
                    succeeded.Add(pendingCommit);
                else
                    deferred.Add(pendingCommit);
            }
            catch (Exception ex)
            {
                failures.Add(new SessionVolumeCommitFailure(pendingCommit, ex));
            }
        }

        return new SessionVolumeCommitBatchResult(succeeded, deferred, failures);
    }

    private async Task FlushMasterCommitsAsync()
    {
        while (!isExitRequested())
        {
            float? volume;
            bool? mute;
            lock (masterSync)
            {
                volume = pendingMasterVolume;
                mute = pendingMasterMute;
                pendingMasterVolume = null;
                pendingMasterMute = null;

                if (volume is null && mute is null)
                {
                    isMasterFlushRunning = false;
                    return;
                }
            }

            try
            {
                if (volume.HasValue)
                    _ = await audioChangeMonitor.SetMasterVolumeAsync(volume.Value);

                if (mute.HasValue)
                    _ = await audioChangeMonitor.SetMasterMuteAsync(mute.Value);
            }
            catch (Exception ex)
            {
                RuntimeLog.WriteException("提交系统主音量更改失败", ex);
            }
        }

        lock (masterSync)
            isMasterFlushRunning = false;
    }

    private static string CreateSessionFlowDeviceKey(string sessionKey, EDataFlow flow, string? deviceId)
    {
        return $"{(int)flow}:{deviceId ?? string.Empty}:{sessionKey}";
    }
}
