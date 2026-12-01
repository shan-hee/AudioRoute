using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.UI.Dispatching;
using Microsoft.UI.Windowing;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Input;
using Microsoft.UI.Xaml.Media;
using WinRT.Interop;
using Windows.UI;

namespace AudioRoute;

public sealed partial class MainWindow : Window
{
    private static readonly TimeSpan TrayReopenSuppressionDuration = TimeSpan.FromMilliseconds(220);
    private static readonly TimeSpan SnapshotHealthCheckInterval = TimeSpan.FromMinutes(2);
    private static readonly TimeSpan SnapshotRefreshOnOpenAge = TimeSpan.FromSeconds(30);
    private static readonly TimeSpan SnapshotRefreshWhileVisibleAge = TimeSpan.FromMinutes(3);
    private static readonly TimeSpan AudioChangeRefreshDebounceInterval = TimeSpan.FromMilliseconds(250);
    private static readonly TimeSpan RouteChangeRefreshDebounceInterval = TimeSpan.FromMilliseconds(150);
    private static readonly TimeSpan InitialSnapshotWarmupWait = TimeSpan.FromMilliseconds(160);
    private static readonly TimeSpan MasterVolumeHealthCheckInterval = TimeSpan.FromSeconds(15);
    private static readonly TimeSpan MasterVolumeHealthQuietWindow = TimeSpan.FromSeconds(10);
    private static readonly TimeSpan[] RoutedSessionStateRestoreRetryDelays =
    [
        TimeSpan.Zero,
        TimeSpan.FromMilliseconds(120),
        TimeSpan.FromMilliseconds(300),
        TimeSpan.FromMilliseconds(600),
        TimeSpan.FromMilliseconds(1200)
    ];
    private const uint TrayIconId = 1;
    private const uint TrayCallbackMessage = NativeMethods.WmApp + 1;

    private readonly DispatcherQueueTimer refreshTimer;
    private readonly DispatcherQueueTimer audioChangeRefreshTimer;
    private readonly DispatcherQueueTimer masterVolumeHealthTimer;
    private readonly StaThreadDispatcher refreshDispatcher;
    private readonly AudioChangeMonitor audioChangeMonitor;
    private readonly SessionVolumeCommitQueue volumeCommitQueue;
    private readonly ShellNotifyIconHost trayIconHost;
    private readonly TrayIconManager trayIconManager;
    private PanelController panelController = null!;
    private readonly Dictionary<string, SessionCardControl> sessionCards = new(StringComparer.OrdinalIgnoreCase);
    private readonly object masterVolumeUpdateSync = new();
    private readonly object sessionVolumeUpdateSync = new();
    private readonly Dictionary<string, ObservedSessionVolumeChangedEventArgs> pendingObservedSessionVolumeChanges = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, PendingRoutedSessionStateRestore> pendingRoutedSessionStateRestores = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> routedSessionStateRestoresInFlight = new(StringComparer.OrdinalIgnoreCase);
    private readonly Queue<string> pendingErrorMessages = new();

    private AppWindow? appWindow;
    private IntPtr hwnd;
    private bool isConfigured;
    private bool isExitRequested;
    private bool isRefreshing;
    private bool hasDeferredRefresh;
    private bool deferredRefreshCanReuseDevices;
    private RefreshSessionScope deferredRefreshScope = RefreshSessionScope.None;
    private bool isSnapshotStale = true;
    private MasterVolumeState? pendingObservedMasterVolumeState;
    private MasterVolumeState? lastObservedMasterVolumeState;
    private PanelSnapshot? lastSnapshot;
    private PanelSnapshot? lastAppliedSnapshot;
    private DateTimeOffset lastSnapshotUpdatedAt;
    private int interactionDepth;
    private int refreshGeneration;
    private bool scheduledRefreshCanReuseDevices;
    private RefreshSessionScope scheduledRefreshScope = RefreshSessionScope.None;
    private Task? latestRefreshTask;
    private bool isMasterVolumeUpdateQueued;
    private bool isSessionVolumeUpdateQueued;
    private bool isMasterVolumeHealthCheckInFlight;
    private long lastObservedMasterVolumeEventTick;
    private bool isErrorDialogOpen;
    private WndProcDelegate? windowProcDelegate;
    private IntPtr originalWindowProc;

    public MainWindow()
    {
        RuntimeLog.BeginSession();
        var assembly = typeof(MainWindow).Assembly;
        var fileVersion = FileVersionInfo.GetVersionInfo(assembly.Location);
        RuntimeLog.Write(
            $"应用启动: assemblyVersion={assembly.GetName().Version}, " +
            $"fileVersion={fileVersion.FileVersion}, productVersion={fileVersion.ProductVersion}, " +
            $"processId={Environment.ProcessId}, os={Environment.OSVersion}");
        Interlocked.Exchange(ref lastObservedMasterVolumeEventTick, Environment.TickCount64);
        InitializeComponent();

        refreshDispatcher = new StaThreadDispatcher("AudioRoute.Refresh");
        trayIconHost = new ShellNotifyIconHost(TrayIconId, TrayCallbackMessage);
        trayIconManager = new TrayIconManager(() => hwnd, trayIconHost, DispatcherQueue);
        trayIconManager.TogglePanelRequested += () => { _ = TogglePanelVisibilityAsync(); return Task.CompletedTask; };
        trayIconManager.ShowPanelRequested += () => { _ = ShowOrBringToFrontAsync(); return Task.CompletedTask; };
        trayIconManager.ExitRequested += RequestExit;
        trayIconManager.ErrorOccurred += ShowError;
        trayIconManager.MasterVolumeAdjustmentRequested += delta => _ = AdjustMasterVolumeFromTrayAsync(delta);
        trayIconManager.MasterMuteToggleRequested += () => _ = ToggleMasterMuteFromTrayAsync();

        audioChangeMonitor = new AudioChangeMonitor();
        trayIconManager.QueryMasterVolumeStateAsync = audioChangeMonitor.GetMasterVolumeStateAsync;
        audioChangeMonitor.Changed += OnAudioEnvironmentChanged;
        audioChangeMonitor.SessionStructureChanged += OnObservedSessionStructureChanged;
        audioChangeMonitor.SessionVolumeChanged += OnObservedSessionVolumeChanged;
        audioChangeMonitor.MasterVolumeChanged += OnObservedMasterVolumeChanged;
        audioChangeMonitor.SessionDisplayNameChanged += OnObservedSessionDisplayNameChanged;

        volumeCommitQueue = new SessionVolumeCommitQueue(
            audioChangeMonitor,
            refreshDispatcher,
            () => isExitRequested,
            OnSessionVolumeCommitsCompleted,
            OnSessionVolumeCommitsFailed);

        MasterVolumeControl.VolumeChangeRequested += (volume, isMuted) => volumeCommitQueue.EnqueueMasterChange(volume, isMuted);
        MasterVolumeControl.InteractionStateChanged += isInteracting => AdjustInteractionDepth(isInteracting ? +1 : -1);

        ConfigureWindow();

        Activated += OnWindowActivated;
        Closed += OnWindowClosed;

        refreshTimer = DispatcherQueue.GetForCurrentThread().CreateTimer();
        refreshTimer.Interval = SnapshotHealthCheckInterval;
        refreshTimer.Tick += (_, _) =>
        {
            if (!isExitRequested && panelController.IsPanelVisible)
                RefreshDataIfNeeded(SnapshotRefreshWhileVisibleAge);
        };

        audioChangeRefreshTimer = DispatcherQueue.GetForCurrentThread().CreateTimer();
        audioChangeRefreshTimer.Interval = AudioChangeRefreshDebounceInterval;
        audioChangeRefreshTimer.IsRepeating = false;
        audioChangeRefreshTimer.Tick += (_, _) =>
        {
            audioChangeRefreshTimer.Stop();
            var canReuseDevices = scheduledRefreshCanReuseDevices;
            var scope = scheduledRefreshScope;
            scheduledRefreshCanReuseDevices = false;
            scheduledRefreshScope = RefreshSessionScope.None;

            if (!isExitRequested && panelController.IsPanelVisible)
                RefreshData(canReuseDevices, scope);
        };

        masterVolumeHealthTimer = DispatcherQueue.GetForCurrentThread().CreateTimer();
        masterVolumeHealthTimer.Interval = MasterVolumeHealthCheckInterval;
        masterVolumeHealthTimer.IsRepeating = true;
        masterVolumeHealthTimer.Tick += async (_, _) =>
        {
            if (isExitRequested || !trayIconManager.IsCreated || isMasterVolumeHealthCheckInFlight)
                return;

            if (Environment.TickCount64 - Interlocked.Read(ref lastObservedMasterVolumeEventTick) < (long)MasterVolumeHealthQuietWindow.TotalMilliseconds)
                return;

            isMasterVolumeHealthCheckInFlight = true;
            try
            {
                var polledState = await audioChangeMonitor.GetMasterVolumeStateAsync();
                if (!isExitRequested && trayIconManager.IsCreated)
                {
                    if (trayIconManager.ShouldQueueTrayIconUpdate(polledState))
                        trayIconManager.ScheduleTrayIconUpdate(polledState, force: true);

                    ApplyObservedMasterVolumeToPanel(polledState);
                }
            }
            catch (Exception ex)
            {
                RuntimeLog.WriteException("主音量健康检查失败", ex);
            }
            finally
            {
                isMasterVolumeHealthCheckInFlight = false;
            }
        };

        EnsureConfigured();
    }

    public bool IsPanelVisible => panelController.IsPanelVisible;

    public Task ShowOrBringToFrontAsync()
    {
        panelController.CancelDeactivateHide();

        if (!isConfigured && hwnd == IntPtr.Zero)
            Activate();

        EnsureConfigured();

        if (!isConfigured || isExitRequested || panelController.IsVisibilityTransitioning)
            return Task.CompletedTask;

        if (panelController.IsPanelVisible)
        {
            panelController.BringPanelToFront(() => Activate());
            return Task.CompletedTask;
        }

        return ShowPanelAsync();
    }

    public void PrepareForExit()
    {
        if (isExitRequested)
            return;

        isExitRequested = true;
        panelController.StopTimers();
        refreshTimer.Stop();
        audioChangeRefreshTimer.Stop();
        masterVolumeHealthTimer.Stop();
        isMasterVolumeHealthCheckInFlight = false;
        panelController.DetachForegroundEventHook();
        audioChangeMonitor.Changed -= OnAudioEnvironmentChanged;
        audioChangeMonitor.SessionStructureChanged -= OnObservedSessionStructureChanged;
        audioChangeMonitor.SessionVolumeChanged -= OnObservedSessionVolumeChanged;
        audioChangeMonitor.MasterVolumeChanged -= OnObservedMasterVolumeChanged;
        audioChangeMonitor.SessionDisplayNameChanged -= OnObservedSessionDisplayNameChanged;
        audioChangeMonitor.Dispose();
        lock (masterVolumeUpdateSync)
        {
            pendingObservedMasterVolumeState = null;
            isMasterVolumeUpdateQueued = false;
        }
        panelController.Dispose();
        trayIconManager.Dispose();
        DetachWindowProc();
        refreshDispatcher.Dispose();
        TrayVolumeIconService.Dispose();
        AudioPolicyManager.Cleanup();
        RuntimeLog.Flush();
    }

    private void OnWindowActivated(object sender, WindowActivatedEventArgs args)
    {
        if (args.WindowActivationState == WindowActivationState.Deactivated)
            panelController.HandlePanelDeactivated();
    }

    private void WindowRoot_KeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (e.Key == Windows.System.VirtualKey.Escape && panelController.IsPanelVisible && !panelController.IsVisibilityTransitioning)
        {
            e.Handled = true;
            _ = HideToTrayAsync();
        }
    }

    private void EnsureConfigured()
    {
        if (isConfigured || isExitRequested)
            return;

        ConfigureWindow();
        if (hwnd == IntPtr.Zero)
            return;

        isConfigured = true;
        panelController.AttachForegroundEventHook();
        trayIconManager.Initialize();
        masterVolumeHealthTimer.Start();
        RefreshData();
    }

    private void OnAudioEnvironmentChanged(object? sender, EventArgs e)
    {
        if (!isExitRequested)
            DispatcherQueue.TryEnqueue(HandleAudioEnvironmentChanged);
    }

    private void OnObservedSessionStructureChanged(object? sender, ObservedSessionStructureChangedEventArgs e)
    {
        if (!isExitRequested)
            DispatcherQueue.TryEnqueue(() => HandleObservedSessionStructureChanged(e));
    }

    private void OnObservedSessionVolumeChanged(object? sender, ObservedSessionVolumeChangedEventArgs e)
    {
        if (isExitRequested)
            return;

        lock (sessionVolumeUpdateSync)
        {
            pendingObservedSessionVolumeChanges[CreateSessionFlowDeviceKey(e.SessionKey, e.Flow, e.DeviceId)] = e;
            if (isSessionVolumeUpdateQueued)
                return;

            isSessionVolumeUpdateQueued = true;
        }

        if (!DispatcherQueue.TryEnqueue(DispatcherQueuePriority.High, FlushObservedSessionVolumeChanged))
        {
            lock (sessionVolumeUpdateSync)
                isSessionVolumeUpdateQueued = false;
        }
    }

    private void OnObservedMasterVolumeChanged(object? sender, ObservedMasterVolumeChangedEventArgs e)
    {
        if (isExitRequested)
            return;

        Interlocked.Exchange(ref lastObservedMasterVolumeEventTick, Environment.TickCount64);

        lock (masterVolumeUpdateSync)
        {
            pendingObservedMasterVolumeState = e.State;
            if (isMasterVolumeUpdateQueued)
                return;

            isMasterVolumeUpdateQueued = true;
        }

        if (!DispatcherQueue.TryEnqueue(DispatcherQueuePriority.High, FlushObservedMasterVolumeChanged))
        {
            lock (masterVolumeUpdateSync)
                isMasterVolumeUpdateQueued = false;
        }
    }

    private void OnObservedSessionDisplayNameChanged(object? sender, ObservedSessionDisplayNameChangedEventArgs e)
    {
        if (!isExitRequested)
            DispatcherQueue.TryEnqueue(() => HandleObservedSessionDisplayNameChanged(e));
    }

    private void HandleAudioEnvironmentChanged()
    {
        if (isExitRequested)
            return;

        isSnapshotStale = true;
        if (!panelController.IsPanelVisible)
            return;

        ScheduleAudioRefresh(canReuseDevices: false, scope: RefreshSessionScope.All);
    }

    private void HandleObservedSessionStructureChanged(ObservedSessionStructureChangedEventArgs e)
    {
        if (isExitRequested)
            return;

        isSnapshotStale = true;
        RetryPendingRoutedSessionStateRestores(e.Flow);

        if (!panelController.IsPanelVisible)
            return;

        ScheduleAudioRefresh(
            canReuseDevices: lastSnapshot is not null,
            scope: MixerSnapshotService.GetRefreshScope(e.Flow));
    }

    private void FlushObservedSessionVolumeChanged()
    {
        List<ObservedSessionVolumeChangedEventArgs> pendingChanges;
        lock (sessionVolumeUpdateSync)
        {
            if (pendingObservedSessionVolumeChanges.Count == 0)
            {
                isSessionVolumeUpdateQueued = false;
                return;
            }

            pendingChanges = pendingObservedSessionVolumeChanges.Values.ToList();
            pendingObservedSessionVolumeChanges.Clear();
            isSessionVolumeUpdateQueued = false;
        }

        foreach (var change in pendingChanges)
        {
            if (isExitRequested)
                return;

            UpdateCachedSessionAudioState(change.SessionKey, change.Flow, change.DeviceId, change.Volume, change.IsMuted);

            if (panelController.IsPanelVisible && sessionCards.TryGetValue(change.SessionKey, out var card))
                card.ApplyObservedVolume(change.Flow, change.DeviceId, change.Volume, change.IsMuted);
        }
    }

    private void FlushObservedMasterVolumeChanged()
    {
        MasterVolumeState? currentState;
        lock (masterVolumeUpdateSync)
        {
            currentState = pendingObservedMasterVolumeState;
            pendingObservedMasterVolumeState = null;
            isMasterVolumeUpdateQueued = false;
        }

        if (isExitRequested)
            return;

        if (trayIconManager.IsCreated && trayIconManager.ShouldQueueTrayIconUpdate(currentState))
            trayIconManager.ScheduleTrayIconUpdate(currentState, force: true);

        ApplyObservedMasterVolumeToPanel(currentState);
    }

    private void ApplyObservedMasterVolumeToPanel(MasterVolumeState? state)
    {
        lastObservedMasterVolumeState = state;
        MasterVolumeControl.ApplyObservedState(state);
    }

    private void HandleObservedSessionDisplayNameChanged(ObservedSessionDisplayNameChangedEventArgs e)
    {
        if (isExitRequested)
            return;

        if (string.IsNullOrWhiteSpace(e.DisplayName))
        {
            isSnapshotStale = true;
            if (!panelController.IsPanelVisible)
                return;

            ScheduleAudioRefresh(
                canReuseDevices: lastSnapshot is not null,
                scope: MixerSnapshotService.GetRefreshScope(e.Flow));
            return;
        }

        if (lastSnapshot is null ||
            !MixerSnapshotService.TryUpdateSessionDisplayName(
                lastSnapshot,
                e.SessionKey,
                e.Flow,
                e.DisplayName,
                out var updatedSnapshot,
                out var updatedAppSession) ||
            updatedAppSession is null)
        {
            return;
        }

        CommitSnapshotUpdate(updatedSnapshot);

        if (!panelController.IsPanelVisible)
            return;

        if (sessionCards.TryGetValue(e.SessionKey, out var card))
            card.UpdateSession(updatedAppSession, updatedSnapshot.Devices);

        if (interactionDepth == 0)
            ReorderSessionCardsFromSnapshot();
    }

    private void ScheduleAudioRefresh(
        bool canReuseDevices,
        RefreshSessionScope scope = RefreshSessionScope.All,
        TimeSpan? debounceInterval = null)
    {
        scope &= RefreshSessionScope.All;
        if (scope == RefreshSessionScope.None)
            return;

        if (!audioChangeRefreshTimer.IsRunning)
        {
            scheduledRefreshCanReuseDevices = canReuseDevices;
            scheduledRefreshScope = scope;
        }
        else
        {
            scheduledRefreshCanReuseDevices &= canReuseDevices;
            scheduledRefreshScope |= scope;
        }

        audioChangeRefreshTimer.Stop();
        audioChangeRefreshTimer.Interval = debounceInterval ?? AudioChangeRefreshDebounceInterval;
        audioChangeRefreshTimer.Start();
    }

    private void RefreshData(bool canReuseDevices = false, RefreshSessionScope scope = RefreshSessionScope.All)
    {
        if (isExitRequested)
            return;

        scope &= RefreshSessionScope.All;
        if (scope == RefreshSessionScope.None)
            return;

        EnsureConfigured();

        if (isRefreshing || interactionDepth > 0)
        {
            deferredRefreshCanReuseDevices = hasDeferredRefresh
                ? deferredRefreshCanReuseDevices && canReuseDevices
                : canReuseDevices;
            deferredRefreshScope = hasDeferredRefresh
                ? deferredRefreshScope | scope
                : scope;
            hasDeferredRefresh = true;
            return;
        }

        hasDeferredRefresh = false;
        deferredRefreshCanReuseDevices = false;
        deferredRefreshScope = RefreshSessionScope.None;
        isRefreshing = true;
        var refreshVersion = ++refreshGeneration;
        var cachedSnapshot = lastSnapshot;
        var cachedDevices = canReuseDevices ? cachedSnapshot?.Devices : null;
        var refreshTask = RefreshDataAsync(refreshVersion, cachedSnapshot, cachedDevices, scope);
        latestRefreshTask = refreshTask;
        _ = refreshTask;
    }

    private async Task RefreshDataAsync(
        int refreshVersion,
        PanelSnapshot? cachedSnapshot,
        IReadOnlyList<AudioDevice>? cachedDevices,
        RefreshSessionScope scope)
    {
        try
        {
            var snapshot = await refreshDispatcher.InvokeAsync(() =>
                MixerSnapshotService.BuildPanelSnapshot(cachedSnapshot, cachedDevices, scope));

            if (isExitRequested || refreshVersion != refreshGeneration)
                return;

            var previousSnapshot = lastSnapshot;
            lastSnapshot = snapshot;
            lastSnapshotUpdatedAt = DateTimeOffset.UtcNow;
            isSnapshotStale = false;

            if (panelController.IsPanelVisible)
                ApplyPanelSnapshot(snapshot, previousSnapshot);
        }
        catch when (isExitRequested)
        {
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("刷新音频会话失败", ex);
            if (refreshVersion == refreshGeneration && panelController.IsPanelVisible)
                ShowPlaceholder($"刷新音频会话失败: {ex.Message}");
        }
        finally
        {
            if (refreshVersion == refreshGeneration)
                isRefreshing = false;

            if (hasDeferredRefresh && interactionDepth == 0 && !isExitRequested && panelController.IsPanelVisible)
            {
                var canReuseDevices = deferredRefreshCanReuseDevices;
                var deferredScope = deferredRefreshScope;
                hasDeferredRefresh = false;
                deferredRefreshCanReuseDevices = false;
                deferredRefreshScope = RefreshSessionScope.None;
                RefreshData(canReuseDevices, deferredScope);
            }
        }
    }

    private void ApplyPanelSnapshot(PanelSnapshot snapshot, PanelSnapshot? previousSnapshot = null)
    {
        MasterVolumeControl.UpdateDeviceLabel(snapshot.Devices);

        if (snapshot.Sessions.Count == 0)
        {
            lastAppliedSnapshot = snapshot;
            RemoveInactiveCards(Array.Empty<string>());
            ShowPlaceholder("当前没有活跃的音频会话。");
            return;
        }

        var previousSessionMap = previousSnapshot?.Sessions.ToDictionary(session => session.SessionKey, StringComparer.OrdinalIgnoreCase);
        var devicesChanged = !MixerSnapshotService.AreDevicesEquivalent(previousSnapshot?.Devices, snapshot.Devices);
        var desiredCards = new List<SessionCardControl>(snapshot.Sessions.Count);
        var activeKeys = new List<string>(snapshot.Sessions.Count);

        foreach (var session in snapshot.Sessions)
        {
            activeKeys.Add(session.SessionKey);

            if (!sessionCards.TryGetValue(session.SessionKey, out var card))
            {
                card = new SessionCardControl(session, snapshot.Devices);
                card.DeviceChanged += OnDeviceChanged;
                card.VolumeChanged += OnVolumeChanged;
                card.InteractionStateChanged += OnInteractionStateChanged;
                sessionCards.Add(session.SessionKey, card);
            }
            else
            {
                var needsUpdate = devicesChanged ||
                    previousSessionMap is null ||
                    !previousSessionMap.TryGetValue(session.SessionKey, out var previousSession) ||
                    !MixerSnapshotService.AreAppSessionsEquivalent(previousSession, session);

                if (needsUpdate)
                    card.UpdateSession(session, snapshot.Devices);
            }

            desiredCards.Add(card);
        }

        RemoveInactiveCards(activeKeys);
        ReplaceSessionHostChildren(desiredCards);
        lastAppliedSnapshot = snapshot;
    }

    private bool ShowCachedSnapshotOrLoading()
    {
        if (lastObservedMasterVolumeState is not null)
            ApplyObservedMasterVolumeToPanel(lastObservedMasterVolumeState);

        if (lastSnapshot is not null)
        {
            if (ReferenceEquals(lastAppliedSnapshot, lastSnapshot) && SessionHost.Children.Count > 0)
                return false;

            ApplyPanelSnapshot(lastSnapshot, lastAppliedSnapshot);
            return true;
        }

        ShowPlaceholder("正在加载音频会话...");
        return true;
    }

    private async Task WaitForInitialSnapshotWarmupAsync()
    {
        if (lastSnapshot is not null || !isRefreshing)
            return;

        var refreshTask = latestRefreshTask;
        if (refreshTask is null || refreshTask.IsCompleted)
            return;

        try
        {
            await Task.WhenAny(refreshTask, Task.Delay(InitialSnapshotWarmupWait));
        }
        catch when (isExitRequested)
        {
        }
    }

    private void RefreshDataIfNeeded(TimeSpan maxSnapshotAge)
    {
        if (lastSnapshot is null || isSnapshotStale || DateTimeOffset.UtcNow - lastSnapshotUpdatedAt >= maxSnapshotAge)
            RefreshData();
    }

    private async void OnDeviceChanged(object? sender, MixerDeviceChangedEventArgs e)
    {
        try
        {
            if (e.Session.ProcessId <= 0)
                return;

            if (!e.Session.IsRoutingSupported)
            {
                ShowError(e.Session.RoutingUnavailableReason ?? "当前系统不支持应用级音频路由。");
                return;
            }

            var selectedDeviceId = e.DeviceId ?? lastSnapshot?.Devices.FirstOrDefault(device =>
                device.Flow == e.Session.Flow && device.IsDefault)?.Id;
            var cachedSession = lastSnapshot?.Sessions.FirstOrDefault(session =>
                string.Equals(session.SessionKey, e.Session.SessionKey, StringComparison.OrdinalIgnoreCase))
                ?.GetSession(e.Session.Flow) ?? e.Session;
            var rememberedDeviceState = cachedSession.DeviceStates.FirstOrDefault(state =>
                string.Equals(state.DeviceId, selectedDeviceId, StringComparison.OrdinalIgnoreCase));

            if (string.IsNullOrWhiteSpace(e.DeviceId))
                await AudioPolicyManager.ClearAppDefaultDeviceAsync((uint)e.Session.ProcessId, e.Session.Flow);
            else
                await AudioPolicyManager.SetAppDefaultDeviceAsync((uint)e.Session.ProcessId, e.DeviceId, e.Session.Flow);

            UpdateCachedSessionRoute(e.Session.SessionKey, e.Session.Flow, e.DeviceId, e.SelectedDeviceSummary);
            isSnapshotStale = true;

            if (panelController.IsPanelVisible)
            {
                ScheduleAudioRefresh(
                    canReuseDevices: true,
                    scope: MixerSnapshotService.GetRefreshScope(e.Session.Flow),
                    debounceInterval: RouteChangeRefreshDebounceInterval);
            }

            if (!string.IsNullOrWhiteSpace(selectedDeviceId) && rememberedDeviceState is not null)
            {
                QueueRoutedSessionStateRestore(new PendingRoutedSessionStateRestore(
                    e.Session.SessionKey,
                    e.Session.Flow,
                    selectedDeviceId,
                    rememberedDeviceState.Volume,
                    rememberedDeviceState.IsMuted));
            }
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("更改设备失败", ex);
            hasDeferredRefresh = true;
            deferredRefreshCanReuseDevices = false;
            RefreshData();
            ShowError($"更改设备失败: {ex.Message}");
        }
    }

    private void QueueRoutedSessionStateRestore(PendingRoutedSessionStateRestore restore)
    {
        var restoreKey = CreateSessionFlowDeviceKey(restore.SessionKey, restore.Flow, restore.DeviceId);
        pendingRoutedSessionStateRestores[restoreKey] = restore;
        if (!routedSessionStateRestoresInFlight.Add(restoreKey))
            return;

        _ = RestoreRoutedSessionStateAsync(restoreKey);
    }

    private void RetryPendingRoutedSessionStateRestores(EDataFlow flow)
    {
        foreach (var restore in pendingRoutedSessionStateRestores.Values.Where(restore => restore.Flow == flow).ToList())
            QueueRoutedSessionStateRestore(restore);
    }

    private async Task RestoreRoutedSessionStateAsync(string restoreKey)
    {
        PendingRoutedSessionStateRestore? lastAttemptedRestore = null;
        try
        {
            if (!pendingRoutedSessionStateRestores.TryGetValue(restoreKey, out var restore))
                return;

            foreach (var delay in RoutedSessionStateRestoreRetryDelays)
            {
                if (isExitRequested || !pendingRoutedSessionStateRestores.TryGetValue(restoreKey, out restore))
                    return;

                if (delay > TimeSpan.Zero)
                    await Task.Delay(delay);

                if (isExitRequested || !pendingRoutedSessionStateRestores.TryGetValue(restoreKey, out restore))
                    return;

                lastAttemptedRestore = restore;

                bool restored;
                try
                {
                    restored = await refreshDispatcher.InvokeAsync(() =>
                    {
                        try
                        {
                            if (audioChangeMonitor.TrySetSessionAudioState(
                                    restore.SessionKey,
                                    restore.Flow,
                                    restore.DeviceId,
                                    restore.Volume,
                                    restore.IsMuted))
                            {
                                return true;
                            }
                        }
                        catch (Exception ex)
                        {
                            RuntimeLog.WriteException(
                                $"路由切换后快速恢复会话状态失败: session={restore.SessionKey}, " +
                                $"flow={restore.Flow}, device={restore.DeviceId}",
                                ex);
                        }

                        return AudioSessionService.SetSessionAudioState(
                            restore.SessionKey,
                            restore.Flow,
                            restore.DeviceId,
                            restore.Volume,
                            restore.IsMuted);
                    });
                }
                catch (Exception ex)
                {
                    RuntimeLog.WriteException(
                        $"路由切换后恢复会话状态失败: session={restore.SessionKey}, " +
                        $"flow={restore.Flow}, device={restore.DeviceId}",
                        ex);
                    return;
                }

                if (restored)
                {
                    if (pendingRoutedSessionStateRestores.TryGetValue(restoreKey, out var currentRestore) &&
                        currentRestore != restore)
                    {
                        continue;
                    }

                    pendingRoutedSessionStateRestores.Remove(restoreKey);
                    RuntimeLog.Write(
                        $"路由切换后已恢复设备会话状态: session={restore.SessionKey}, " +
                        $"flow={restore.Flow}, device={restore.DeviceId}, volume={restore.Volume:F3}, mute={restore.IsMuted}");
                    return;
                }
            }

            RuntimeLog.Write(
                $"路由切换后本轮未发现目标设备会话，继续保留设备状态记忆: " +
                $"session={restore.SessionKey}, flow={restore.Flow}, " +
                $"device={restore.DeviceId}, volume={restore.Volume:F3}, mute={restore.IsMuted}");
        }
        finally
        {
            routedSessionStateRestoresInFlight.Remove(restoreKey);

            if (!isExitRequested &&
                lastAttemptedRestore is not null &&
                pendingRoutedSessionStateRestores.TryGetValue(restoreKey, out var currentRestore) &&
                currentRestore != lastAttemptedRestore)
            {
                QueueRoutedSessionStateRestore(currentRestore);
            }
        }
    }

    private void OnVolumeChanged(object? sender, MixerVolumeChangedEventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(e.Session.VolumeDeviceId))
        {
            var restoreKey = CreateSessionFlowDeviceKey(
                e.Session.SessionKey,
                e.Session.Flow,
                e.Session.VolumeDeviceId);
            if (pendingRoutedSessionStateRestores.ContainsKey(restoreKey))
            {
                pendingRoutedSessionStateRestores[restoreKey] = new PendingRoutedSessionStateRestore(
                    e.Session.SessionKey,
                    e.Session.Flow,
                    e.Session.VolumeDeviceId,
                    e.Volume ?? e.Session.Volume,
                    e.IsMuted ?? e.Session.IsMuted);
            }
        }

        volumeCommitQueue.EnqueueSessionChange(e, sender as SessionCardControl);
    }

    private void OnSessionVolumeCommitsCompleted(
        IReadOnlyList<PendingSessionVolumeCommit> succeeded,
        IReadOnlyList<PendingSessionVolumeCommit> deferred)
    {
        foreach (var item in succeeded.Concat(deferred))
        {
            var change = item.Change;
            UpdateCachedSessionAudioState(
                change.Session.SessionKey,
                change.Session.Flow,
                change.Session.VolumeDeviceId,
                change.Volume,
                change.IsMuted);

            if (!string.IsNullOrWhiteSpace(change.Session.VolumeDeviceId))
            {
                var restoreKey = CreateSessionFlowDeviceKey(
                    change.Session.SessionKey,
                    change.Session.Flow,
                    change.Session.VolumeDeviceId);
                pendingRoutedSessionStateRestores.Remove(restoreKey);
            }
        }

        foreach (var item in deferred)
        {
            var change = item.Change;
            if (!string.IsNullOrWhiteSpace(change.Session.VolumeDeviceId))
            {
                QueueRoutedSessionStateRestore(new PendingRoutedSessionStateRestore(
                    change.Session.SessionKey,
                    change.Session.Flow,
                    change.Session.VolumeDeviceId,
                    change.Volume ?? change.Session.Volume,
                    change.IsMuted ?? change.Session.IsMuted));
            }
        }
    }

    private void OnSessionVolumeCommitsFailed(IReadOnlyList<SessionVolumeCommitFailure> failures)
    {
        foreach (var failure in failures)
        {
            failure.Commit.SourceCard?.NotifyVolumeCommitFailed();
            RuntimeLog.WriteException(
                $"主页调节音量失败: session={failure.Commit.Change.Session.SessionKey}, flow={failure.Commit.Change.Session.Flow}",
                failure.Exception);
        }

        hasDeferredRefresh = true;
        RefreshData();
        ShowError($"调整音量失败: {failures[0].Exception.Message}");
    }

    private void OnInteractionStateChanged(object? sender, MixerInteractionStateChangedEventArgs e)
    {
        AdjustInteractionDepth(e.IsInteracting ? +1 : -1);
    }

    private void AdjustInteractionDepth(int delta)
    {
        interactionDepth = Math.Max(0, interactionDepth + delta);

        if (interactionDepth != 0)
            return;

        if (hasDeferredRefresh && panelController.IsPanelVisible)
        {
            var canReuseDevices = deferredRefreshCanReuseDevices;
            var scope = deferredRefreshScope;
            hasDeferredRefresh = false;
            deferredRefreshCanReuseDevices = false;
            deferredRefreshScope = RefreshSessionScope.None;
            ScheduleAudioRefresh(canReuseDevices, scope);
        }

        panelController.CheckForegroundAfterInteractionEnded();
    }

    private Task TogglePanelVisibilityAsync()
    {
        panelController.CancelDeactivateHide();

        if (!isConfigured && hwnd == IntPtr.Zero)
            Activate();

        EnsureConfigured();

        if (!isConfigured || isExitRequested || panelController.IsVisibilityTransitioning)
            return Task.CompletedTask;

        return panelController.IsPanelVisible
            ? HideToTrayAsync()
            : ShowPanelAsync();
    }

    private async Task ShowPanelAsync()
    {
        if (!isConfigured || isExitRequested)
            return;

        await panelController.ShowPanelAsync(() => Activate());
    }

    private async Task HideToTrayAsync()
    {
        if (!isConfigured || isExitRequested)
            return;

        refreshTimer.Stop();
        await panelController.HideToTrayAsync();
        trayIconManager.SuppressReopenUntil(DateTimeOffset.UtcNow + TrayReopenSuppressionDuration);
    }

    private void ConfigureWindow()
    {
        if (hwnd == IntPtr.Zero)
            hwnd = WindowNative.GetWindowHandle(this);

        if (hwnd == IntPtr.Zero)
            return;

        var windowId = Microsoft.UI.Win32Interop.GetWindowIdFromWindow(hwnd);
        appWindow = AppWindow.GetFromWindowId(windowId);

        if (appWindow.Presenter is OverlappedPresenter presenter)
        {
            presenter.SetBorderAndTitleBar(false, false);
            presenter.IsResizable = false;
            presenter.IsMaximizable = false;
            presenter.IsMinimizable = false;
        }

        NativeMethods.ApplyToolWindowStyle(hwnd);
        NativeMethods.ApplyWindowCornerPreference(hwnd);
        AttachWindowProc();
        panelController = new PanelController(hwnd, appWindow, DispatcherQueue, PanelSurface, trayIconManager);
        trayIconManager.IsPanelVisible = () => isConfigured && panelController.IsPanelVisible;
        trayIconManager.CancelDeactivateHideRequested = () =>
        {
            if (isConfigured)
                panelController.CancelDeactivateHide();
        };
        panelController.IsExitRequested = () => isExitRequested;
        panelController.IsInteracting = () => interactionDepth > 0;
        panelController.OnBeforeShow = async () =>
        {
            await WaitForInitialSnapshotWarmupAsync();
            var contentChanged = ShowCachedSnapshotOrLoading();
            refreshTimer.Start();
            if (contentChanged)
                WindowRoot.UpdateLayout();
        };
        panelController.PanelShown += () =>
        {
            RefreshDataIfNeeded(SnapshotRefreshOnOpenAge);
            _ = SyncMasterVolumeOnOpenAsync();
        };
        panelController.PanelHidden += () => trayIconManager.SuppressReopenUntil(DateTimeOffset.UtcNow + TrayReopenSuppressionDuration);
        panelController.UpdateWindowSizeAndPosition();
        NativeMethods.SetTopMost(hwnd);
        NativeMethods.SetWindowCloaked(hwnd, true);
    }

    private async Task SyncMasterVolumeOnOpenAsync()
    {
        try
        {
            var state = await audioChangeMonitor.GetMasterVolumeStateAsync();
            if (!isExitRequested)
            {
                ApplyObservedMasterVolumeToPanel(state);
                if (trayIconManager.IsCreated && trayIconManager.ShouldQueueTrayIconUpdate(state))
                    trayIconManager.ScheduleTrayIconUpdate(state, force: true);
            }
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("打开面板同步主音量失败", ex);
        }
    }

    private async Task AdjustMasterVolumeFromTrayAsync(int deltaPercentage)
    {
        try
        {
            var state = await audioChangeMonitor.AdjustMasterVolumeAsync(deltaPercentage);
            if (!isExitRequested && state is not null)
            {
                ApplyObservedMasterVolumeToPanel(state);
                if (trayIconManager.IsCreated && trayIconManager.ShouldQueueTrayIconUpdate(state))
                    trayIconManager.ScheduleTrayIconUpdate(state, force: true);
            }
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("托盘滚轮调整主音量失败", ex);
        }
    }

    private async Task ToggleMasterMuteFromTrayAsync()
    {
        try
        {
            var state = await audioChangeMonitor.ToggleMasterMuteAsync();
            if (!isExitRequested && state is not null)
            {
                ApplyObservedMasterVolumeToPanel(state);
                if (trayIconManager.IsCreated && trayIconManager.ShouldQueueTrayIconUpdate(state))
                    trayIconManager.ScheduleTrayIconUpdate(state, force: true);
            }
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("托盘中键切换主静音失败", ex);
        }
    }

    private void AttachWindowProc()
    {
        if (originalWindowProc != IntPtr.Zero)
            return;

        windowProcDelegate = WindowProc;
        var windowProcPointer = Marshal.GetFunctionPointerForDelegate(windowProcDelegate);
        originalWindowProc = NativeMethods.SetWindowProc(hwnd, windowProcPointer);
    }

    private void DetachWindowProc()
    {
        if (originalWindowProc == IntPtr.Zero || hwnd == IntPtr.Zero)
            return;

        _ = NativeMethods.SetWindowProc(hwnd, originalWindowProc);
        originalWindowProc = IntPtr.Zero;
        windowProcDelegate = null;
    }

    private void UpdateCachedSessionAudioState(
        string sessionKey,
        EDataFlow flow,
        string? deviceId,
        float? volume,
        bool? isMuted)
    {
        if (lastSnapshot is null)
            return;

        var updated = MixerSnapshotService.UpdateSessionAudioState(lastSnapshot, sessionKey, flow, deviceId, volume, isMuted, out var changed);
        if (changed)
            CommitSnapshotUpdate(updated);
    }

    private static string CreateSessionFlowDeviceKey(string sessionKey, EDataFlow flow, string deviceId)
    {
        return $"{(int)flow}:{deviceId}:{sessionKey}";
    }

    private void UpdateCachedSessionRoute(string sessionKey, EDataFlow flow, string? boundDeviceId, string boundDeviceSummary)
    {
        if (lastSnapshot is null)
            return;

        var updated = MixerSnapshotService.UpdateSessionRoute(lastSnapshot, sessionKey, flow, boundDeviceId, boundDeviceSummary, out var changed);
        if (changed)
            CommitSnapshotUpdate(updated);
    }

    private void CommitSnapshotUpdate(PanelSnapshot updatedSnapshot)
    {
        var wasApplied = ReferenceEquals(lastAppliedSnapshot, lastSnapshot);
        lastSnapshot = updatedSnapshot;
        if (wasApplied)
            lastAppliedSnapshot = updatedSnapshot;
    }

    private void ReorderSessionCardsFromSnapshot()
    {
        if (lastSnapshot is null)
            return;

        var desiredCards = new List<SessionCardControl>(lastSnapshot.Sessions.Count);
        foreach (var session in lastSnapshot.Sessions)
        {
            if (sessionCards.TryGetValue(session.SessionKey, out var card))
                desiredCards.Add(card);
        }

        ReplaceSessionHostChildren(desiredCards);
    }

    private IntPtr WindowProc(IntPtr windowHandle, uint message, IntPtr wParam, IntPtr lParam)
    {
        if ((message == NativeMethods.WmActivate && NativeMethods.GetLowWord(wParam) == NativeMethods.WaInactive) ||
            (message == NativeMethods.WmActivateApp && wParam == IntPtr.Zero))
        {
            panelController.HandlePanelDeactivated();
        }

        if (message == NativeMethods.WmCommand)
        {
            var commandId = NativeMethods.GetLowWord(wParam);
            if (trayIconManager.TryHandleWmCommand(commandId))
                return IntPtr.Zero;
        }

        return originalWindowProc != IntPtr.Zero
            ? NativeMethods.CallWindowProc(originalWindowProc, windowHandle, message, wParam, lParam)
            : NativeMethods.DefWindowProc(windowHandle, message, wParam, lParam);
    }

    private void RequestExit()
    {
        PrepareForExit();
        Close();
        App.Current.Exit();
    }

    private void OnWindowClosed(object sender, WindowEventArgs args)
    {
        PrepareForExit();
    }

    private void ShowError(string message)
    {
        RuntimeLog.Write($"界面错误提示: {message}");

        if (isExitRequested || WindowRoot.XamlRoot is null || !panelController.IsPanelVisible)
            return;

        pendingErrorMessages.Enqueue(message);
        if (!isErrorDialogOpen)
            _ = ProcessErrorDialogQueueAsync();
    }

    private async Task ProcessErrorDialogQueueAsync()
    {
        isErrorDialogOpen = true;
        try
        {
            while (pendingErrorMessages.Count > 0 && !isExitRequested && WindowRoot.XamlRoot is not null && panelController.IsPanelVisible)
            {
                var nextMessage = pendingErrorMessages.Dequeue();
                var dialog = new ContentDialog
                {
                    Title = "AudioRoute",
                    Content = nextMessage,
                    CloseButtonText = "确定",
                    XamlRoot = WindowRoot.XamlRoot
                };

                try
                {
                    await dialog.ShowAsync();
                }
                catch (Exception ex)
                {
                    RuntimeLog.WriteException("显示错误对话框失败", ex);
                    break;
                }
            }
        }
        finally
        {
            pendingErrorMessages.Clear();
            isErrorDialogOpen = false;
        }
    }

    private void ShowPlaceholder(string message)
    {
        if (SessionHost.Children.Count == 1 &&
            SessionHost.Children[0] is Border existingPlaceholder &&
            existingPlaceholder.Tag as string == "placeholder" &&
            existingPlaceholder.Child is TextBlock textBlock)
        {
            textBlock.Text = message;
            return;
        }

        var placeholder = new Border
        {
            Tag = "placeholder",
            Padding = new Thickness(16, 14, 16, 14),
            CornerRadius = new CornerRadius(8),
            Background = new SolidColorBrush(Color.FromArgb(10, 255, 255, 255)),
            Child = new TextBlock
            {
                Text = message,
                TextWrapping = TextWrapping.WrapWholeWords,
                FontSize = 12,
                Foreground = new SolidColorBrush(Color.FromArgb(255, 160, 160, 160))
            }
        };

        SessionHost.Children.Clear();
        SessionHost.Children.Add(placeholder);
    }

    private void RemoveInactiveCards(IReadOnlyCollection<string> activeKeys)
    {
        var activeLookup = new HashSet<string>(activeKeys, StringComparer.OrdinalIgnoreCase);
        var staleKeys = sessionCards.Keys.Where(key => !activeLookup.Contains(key)).ToList();

        foreach (var key in staleKeys)
        {
            var card = sessionCards[key];
            card.DeviceChanged -= OnDeviceChanged;
            card.VolumeChanged -= OnVolumeChanged;
            card.InteractionStateChanged -= OnInteractionStateChanged;
            sessionCards.Remove(key);

            foreach (var restoreKey in pendingRoutedSessionStateRestores
                         .Where(pair => string.Equals(pair.Value.SessionKey, key, StringComparison.OrdinalIgnoreCase))
                         .Select(pair => pair.Key)
                         .ToList())
            {
                pendingRoutedSessionStateRestores.Remove(restoreKey);
            }
        }
    }

    private void ReplaceSessionHostChildren(IReadOnlyList<SessionCardControl> desiredCards)
    {
        if (SessionHost.Children.Count == 0)
        {
            foreach (var card in desiredCards)
                SessionHost.Children.Add(card);

            return;
        }

        if (SessionHost.Children.OfType<UIElement>().Any(child => child is not SessionCardControl))
            SessionHost.Children.Clear();

        var desiredLookup = new HashSet<SessionCardControl>(desiredCards);

        for (var index = SessionHost.Children.Count - 1; index >= 0; index--)
        {
            if (SessionHost.Children[index] is not SessionCardControl existingCard || !desiredLookup.Contains(existingCard))
                SessionHost.Children.RemoveAt(index);
        }

        for (var index = 0; index < desiredCards.Count; index++)
        {
            var desiredCard = desiredCards[index];
            if (index < SessionHost.Children.Count && ReferenceEquals(SessionHost.Children[index], desiredCard))
                continue;

            var existingIndex = FindSessionHostChildIndex(desiredCard);
            if (existingIndex >= 0)
                SessionHost.Children.RemoveAt(existingIndex);

            SessionHost.Children.Insert(index, desiredCard);
        }

        while (SessionHost.Children.Count > desiredCards.Count)
            SessionHost.Children.RemoveAt(SessionHost.Children.Count - 1);
    }

    private int FindSessionHostChildIndex(SessionCardControl card)
    {
        for (var index = 0; index < SessionHost.Children.Count; index++)
        {
            if (ReferenceEquals(SessionHost.Children[index], card))
                return index;
        }

        return -1;
    }
}
