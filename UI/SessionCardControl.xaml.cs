using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Input;
using Microsoft.UI.Xaml.Media;
using Windows.UI;

namespace AudioRoute;

public sealed partial class SessionCardControl : UserControl
{
    private static readonly TimeSpan PendingSyncTimeout = TimeSpan.FromSeconds(3);
    private static readonly SolidColorBrush ActiveIconBrush = new(Color.FromArgb(255, 255, 255, 255));
    private static readonly SolidColorBrush MutedIconBrush = new(Color.FromArgb(255, 150, 150, 150));

    private MixerAppSessionInfo appSession;
    private IReadOnlyList<AudioDevice> devices;
    private EDataFlow volumeFlow;
    private bool updatingUi;
    private bool isVolumeInteracting;
    private bool isRoutePickerInteracting;
    private bool isInteracting;
    private bool hasPendingVolumeCommit;
    private float lastCommittedVolume;
    private float lastAudibleVolume = 1f;
    private float? pendingUiVolume;
    private DateTimeOffset pendingUiVolumeUntil;
    private bool? pendingUiMute;
    private DateTimeOffset pendingUiMuteUntil;
    private bool isMuted;
    private string? loadedIconPath;
    private int iconLoadVersion;

    public SessionCardControl(MixerAppSessionInfo appSession, IReadOnlyList<AudioDevice> devices)
    {
        this.appSession = appSession;
        this.devices = devices;
        volumeFlow = appSession.GetAvailableFlow(EDataFlow.eRender);
        InitializeComponent();

        // WinUI Slider marks PointerPressed/PointerReleased as Handled on its Thumb/Container,
        // so we must subscribe with handledEventsToo: true to reliably track user dragging.
        VolumeSlider.AddHandler(PointerPressedEvent, new PointerEventHandler(VolumeSlider_PointerPressed), true);
        VolumeSlider.AddHandler(PointerReleasedEvent, new PointerEventHandler(VolumeSlider_PointerReleased), true);
        VolumeSlider.AddHandler(PointerCaptureLostEvent, new PointerEventHandler(VolumeSlider_PointerCaptureLost), true);

        ApplySession();
    }

    public event EventHandler<MixerDeviceChangedEventArgs>? DeviceChanged;

    public event EventHandler<MixerVolumeChangedEventArgs>? VolumeChanged;

    public event EventHandler<MixerInteractionStateChangedEventArgs>? InteractionStateChanged;

    public void UpdateSession(MixerAppSessionInfo updatedSession, IReadOnlyList<AudioDevice> updatedDevices)
    {
        appSession = updatedSession;
        devices = updatedDevices;
        volumeFlow = appSession.GetAvailableFlow(volumeFlow);
        ApplySession();
    }

    public void NotifyVolumeCommitFailed()
    {
        ClearPendingOverrides();
        var session = VolumeSession;
        if (session is not null)
        {
            lastCommittedVolume = session.Volume;
            isMuted = session.IsMuted;
            if (lastCommittedVolume > 0.005f)
                lastAudibleVolume = lastCommittedVolume;

            updatingUi = true;
            VolumeSlider.Value = Math.Clamp((int)Math.Round(session.Volume * 100), 0, 100);
            updatingUi = false;
            UpdateMuteVisuals();
            UpdateVolumeText();
        }
    }

    public void ApplyObservedVolume(EDataFlow flow, string deviceId, float volume, bool muted)
    {
        if (!TryUpdateSessionVolume(flow, deviceId, volume, muted))
            return;

        var activeDeviceId = VolumeSession?.VolumeDeviceId;
        if (flow != volumeFlow ||
            (!string.IsNullOrWhiteSpace(activeDeviceId) &&
             !string.IsNullOrWhiteSpace(deviceId) &&
             !string.Equals(activeDeviceId, deviceId, StringComparison.OrdinalIgnoreCase)))
        {
            return;
        }

        if (isVolumeInteracting)
        {
            if (pendingUiVolume is float optimisticVolume && Math.Abs(optimisticVolume - volume) < 0.01f)
                ClearPendingVolumeOverride();

            if (pendingUiMute is bool optimisticMute && optimisticMute == muted)
                ClearPendingMuteOverride();

            return;
        }

        var displayVolume = ResolveDisplayedVolume(volume);
        var displayMuted = ResolveDisplayedMute(muted);
        hasPendingVolumeCommit = false;
        lastCommittedVolume = displayVolume;
        if (displayVolume > 0.005f)
            lastAudibleVolume = displayVolume;
        isMuted = displayMuted;

        updatingUi = true;
        VolumeSlider.Value = Math.Clamp((int)Math.Round(displayVolume * 100), 0, 100);
        updatingUi = false;
        UpdateMuteVisuals();
        UpdateVolumeText();
    }

    private MixerSessionInfo? VolumeSession => appSession.GetSession(volumeFlow);

    private void ApplySession()
    {
        TitleTextBlock.Text = appSession.DisplayName;
        ProcessTextBlock.Text = appSession.IsSystemSession
            ? "系统音频会话"
            : $"{appSession.ProcessName} | PID {appSession.ProcessId}";
        SessionFallbackIcon.Glyph = appSession.IsSystemSession
            ? "\uE7F5"
            : "\uE77B";

        ToolTipService.SetToolTip(TitleTextBlock, appSession.DisplayName);

        UpdateRoutePicker(OutputRouteButton, OutputRouteTextBlock, appSession.GetRouteSession(EDataFlow.eRender), EDataFlow.eRender);
        UpdateRoutePicker(InputRouteButton, InputRouteTextBlock, appSession.GetRouteSession(EDataFlow.eCapture), EDataFlow.eCapture);
        ApplyVolumeSession();
        _ = UpdateSessionIconAsync();
    }

    private void UpdateRoutePicker(Button button, TextBlock textBlock, MixerSessionInfo? session, EDataFlow flow)
    {
        if (session is null)
        {
            button.Visibility = Visibility.Collapsed;
            button.IsEnabled = false;
            return;
        }

        button.Visibility = Visibility.Visible;
        var label = GetFlowLabel(flow);
        var summary = session switch
        {
            _ when session.CanChangeDevice => $"{label} · {session.BoundDeviceSummary}",
            _ when session.ProcessId > 0 && !session.IsRoutingSupported => $"{label} · {session.RoutingUnavailableReason ?? session.BoundDeviceSummary}",
            _ => $"{label} · {session.ActualDeviceSummary}"
        };

        button.IsEnabled = session.CanChangeDevice;
        button.Opacity = 1d;
        textBlock.Text = summary;
        textBlock.Opacity = button.IsEnabled ? 1d : 0.58d;
        ToolTipService.SetToolTip(button, summary);
    }

    private void ApplyVolumeSession()
    {
        var volumeSession = VolumeSession;
        if (volumeSession is null)
        {
            ClearPendingOverrides();
            VolumeSlider.IsEnabled = false;
            MuteButton.IsEnabled = false;
            VolumePercentTextBlock.Text = string.Empty;
            return;
        }

        VolumeSlider.IsEnabled = true;
        MuteButton.IsEnabled = true;

        if (!isVolumeInteracting)
        {
            var displayVolume = ResolveDisplayedVolume(volumeSession.Volume);
            var displayMuted = ResolveDisplayedMute(volumeSession.IsMuted);
            isMuted = displayMuted;

            updatingUi = true;
            VolumeSlider.Value = Math.Clamp((int)Math.Round(displayVolume * 100), 0, 100);
            updatingUi = false;

            lastCommittedVolume = displayVolume;
            if (displayVolume > 0.005f)
                lastAudibleVolume = displayVolume;
            hasPendingVolumeCommit = false;
        }

        UpdateMuteVisuals();
        UpdateVolumeText();
    }

    private void UpdateMuteVisuals()
    {
        var visuallyMuted = isMuted || VolumeSlider.Value <= 0;
        if (volumeFlow == EDataFlow.eCapture)
        {
            MuteIcon.Glyph = visuallyMuted ? "\uEC54" : "\uE720";
        }
        else if (visuallyMuted)
        {
            MuteIcon.Glyph = "\uE74F";
        }
        else if (VolumeSlider.Value < 34)
        {
            MuteIcon.Glyph = "\uE993";
        }
        else if (VolumeSlider.Value < 67)
        {
            MuteIcon.Glyph = "\uE994";
        }
        else
        {
            MuteIcon.Glyph = "\uE767";
        }

        MuteIcon.Foreground = visuallyMuted ? MutedIconBrush : ActiveIconBrush;
        VolumeSlider.Opacity = isMuted ? 0.5d : 1d;
        VolumePercentTextBlock.Opacity = visuallyMuted ? 0.5d : 0.9d;
        ToolTipService.SetToolTip(MuteButton, visuallyMuted ? "取消静音" : "静音");
    }

    private void MuteButton_Click(object sender, RoutedEventArgs e)
    {
        var volumeSession = VolumeSession;
        if (volumeSession is null)
            return;

        if (isMuted || VolumeSlider.Value <= 0)
        {
            float? restoredVolume = null;
            var effectiveVolume = (float)(VolumeSlider.Value / 100d);
            if (VolumeSlider.Value <= 0)
            {
                var restore = Math.Clamp(lastAudibleVolume, 0.05f, 1f);
                restoredVolume = restore;
                effectiveVolume = restore;
                updatingUi = true;
                VolumeSlider.Value = Math.Clamp((int)Math.Round(restore * 100), 0, 100);
                updatingUi = false;
                lastCommittedVolume = restore;
                pendingUiVolume = restore;
                pendingUiVolumeUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
            }

            isMuted = false;
            pendingUiMute = false;
            pendingUiMuteUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
            var updatedSession = UpdateCurrentDeviceState(volumeSession, effectiveVolume, isMuted: false);
            ReplaceSession(volumeFlow, updatedSession);
            UpdateMuteVisuals();
            UpdateVolumeText();
            VolumeChanged?.Invoke(this, new MixerVolumeChangedEventArgs(updatedSession, restoredVolume, isMuted: false));
        }
        else
        {
            var currentVolume = (float)(VolumeSlider.Value / 100d);
            if (currentVolume > 0.005f)
                lastAudibleVolume = currentVolume;

            isMuted = true;
            pendingUiMute = true;
            pendingUiMuteUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
            var updatedSession = UpdateCurrentDeviceState(volumeSession, currentVolume, isMuted: true);
            ReplaceSession(volumeFlow, updatedSession);
            UpdateMuteVisuals();
            UpdateVolumeText();
            VolumeChanged?.Invoke(this, new MixerVolumeChangedEventArgs(updatedSession, volume: null, isMuted: true));
        }
    }

    private void OutputRouteButton_Click(object sender, RoutedEventArgs e)
    {
        ShowRoutePicker(OutputRouteButton, appSession.GetRouteSession(EDataFlow.eRender), EDataFlow.eRender);
    }

    private void InputRouteButton_Click(object sender, RoutedEventArgs e)
    {
        ShowRoutePicker(InputRouteButton, appSession.GetRouteSession(EDataFlow.eCapture), EDataFlow.eCapture);
    }

    private void ShowRoutePicker(FrameworkElement anchor, MixerSessionInfo? session, EDataFlow flow)
    {
        if (session is null || !session.CanChangeDevice)
            return;

        var flyout = BuildRouteFlyout(session, flow);
        flyout.Opened += RouteFlyout_Opened;
        flyout.Closed += RouteFlyout_Closed;
        flyout.ShowAt(anchor);
    }

    private MenuFlyout BuildRouteFlyout(MixerSessionInfo session, EDataFlow flow)
    {
        var flyout = new MenuFlyout();
        var flowDevices = devices
            .Where(device => device.Flow == flow)
            .OrderByDescending(device => device.IsDefault)
            .ThenBy(device => device.Name, StringComparer.CurrentCultureIgnoreCase)
            .ToList();

        var defaultDevice = flowDevices.FirstOrDefault(device => device.IsDefault);
        var defaultMenuTitle = defaultDevice is not null
            ? $"跟随系统默认 ({defaultDevice.Name})"
            : "跟随系统默认";

        flyout.Items.Add(CreateRouteMenuItem(
            session,
            flow,
            deviceId: null,
            menuTitle: defaultMenuTitle,
            summaryTitle: "跟随系统默认",
            selected: string.IsNullOrWhiteSpace(session.BoundDeviceId)));

        if (flowDevices.Count > 0)
            flyout.Items.Add(new MenuFlyoutSeparator());

        foreach (var device in flowDevices)
        {
            var menuTitle = device.IsDefault ? $"{device.Name} (默认)" : device.Name;
            flyout.Items.Add(CreateRouteMenuItem(
                session,
                flow,
                device.Id,
                menuTitle,
                device.Name,
                string.Equals(device.Id, session.BoundDeviceId, StringComparison.OrdinalIgnoreCase)));
        }

        if (!string.IsNullOrWhiteSpace(session.BoundDeviceId) &&
            flowDevices.All(device => !string.Equals(device.Id, session.BoundDeviceId, StringComparison.OrdinalIgnoreCase)))
        {
            flyout.Items.Add(CreateRouteMenuItem(
                session,
                flow,
                session.BoundDeviceId,
                session.BoundDeviceSummary,
                session.BoundDeviceSummary,
                selected: true));
        }

        return flyout;
    }

    private MenuFlyoutItem CreateRouteMenuItem(
        MixerSessionInfo session,
        EDataFlow flow,
        string? deviceId,
        string menuTitle,
        string summaryTitle,
        bool selected)
    {
        var item = new MenuFlyoutItem
        {
            Text = menuTitle
        };

        if (selected)
            item.Icon = new FontIcon { Glyph = "\uE73E" };

        item.Click += (_, _) =>
        {
            if (selected)
                return;

            var latestSession = appSession.GetRouteSession(flow) ?? session;
            ApplyOptimisticRouteSelection(latestSession, flow, deviceId, summaryTitle);
            DeviceChanged?.Invoke(this, new MixerDeviceChangedEventArgs(latestSession, deviceId, summaryTitle));
        };

        return item;
    }

    private void ApplyOptimisticRouteSelection(MixerSessionInfo session, EDataFlow flow, string? deviceId, string title)
    {
        var selectedDeviceId = deviceId ?? devices.FirstOrDefault(device =>
            device.Flow == flow && device.IsDefault)?.Id;
        var isActiveFlowSession = appSession.GetSession(flow) is not null;
        var updatedSession = session with { BoundDeviceId = deviceId, BoundDeviceSummary = title };
        if (isActiveFlowSession)
            updatedSession = updatedSession.SelectVolumeDevice(selectedDeviceId);

        if (isActiveFlowSession && flow == volumeFlow)
            ClearPendingOverrides();

        ReplaceRouteSession(flow, updatedSession);
        ApplySession();
    }

    private void RouteFlyout_Opened(object? sender, object e)
    {
        isRoutePickerInteracting = true;
        UpdateInteractionState();
    }

    private void RouteFlyout_Closed(object? sender, object e)
    {
        isRoutePickerInteracting = false;
        UpdateInteractionState();
    }

    private void VolumeSlider_PointerPressed(object sender, PointerRoutedEventArgs e)
    {
        isVolumeInteracting = true;
        UpdateInteractionState();
    }

    private void VolumeSlider_PointerReleased(object sender, PointerRoutedEventArgs e)
    {
        CommitVolumeChange();
        isVolumeInteracting = false;
        UpdateInteractionState();
    }

    private void VolumeSlider_PointerCaptureLost(object sender, PointerRoutedEventArgs e)
    {
        CommitVolumeChange();
        isVolumeInteracting = false;
        UpdateInteractionState();
    }

    private void VolumeSlider_ValueChanged(object sender, Microsoft.UI.Xaml.Controls.Primitives.RangeBaseValueChangedEventArgs e)
    {
        UpdateVolumeText();

        if (updatingUi || VolumeSession is null)
        {
            UpdateMuteVisuals();
            return;
        }

        hasPendingVolumeCommit = true;
        CommitVolumeChange();
    }

    private void UpdateVolumeText()
    {
        var value = Math.Clamp((int)Math.Round(VolumeSlider.Value), 0, 100);
        VolumePercentTextBlock.Text = $"{value}%";
    }

    private async System.Threading.Tasks.Task UpdateSessionIconAsync()
    {
        var executablePath = appSession.ExecutablePath;
        var requestVersion = ++iconLoadVersion;

        if (appSession.IsSystemSession || string.IsNullOrWhiteSpace(executablePath))
        {
            loadedIconPath = null;
            ShowFallbackIcon(appSession.IsSystemSession, clearImageSource: true);
            return;
        }

        if (string.Equals(loadedIconPath, executablePath, StringComparison.OrdinalIgnoreCase) &&
            SessionIconImage.Source is not null)
        {
            ShowLoadedIcon();
            return;
        }

        if (AppIconService.TryGetCachedIcon(executablePath, out var cachedIcon) && cachedIcon is not null)
        {
            loadedIconPath = executablePath;
            SessionIconImage.Source = cachedIcon;
            ShowLoadedIcon();
            return;
        }

        ShowFallbackIcon(appSession.IsSystemSession, clearImageSource: true);

        var iconSource = await AppIconService.TryLoadIconAsync(executablePath);
        if (requestVersion != iconLoadVersion)
            return;

        if (iconSource is null)
        {
            loadedIconPath = null;
            ShowFallbackIcon(appSession.IsSystemSession, clearImageSource: true);
            return;
        }

        loadedIconPath = executablePath;
        SessionIconImage.Source = iconSource;
        ShowLoadedIcon();
    }

    private void ShowFallbackIcon(bool isSystemSession, bool clearImageSource)
    {
        SessionFallbackIcon.Glyph = isSystemSession ? "\uE7F5" : "\uE77B";
        SessionFallbackIcon.Visibility = Visibility.Visible;
        SessionIconImage.Visibility = Visibility.Collapsed;
        if (clearImageSource)
            SessionIconImage.Source = null;
    }

    private void ShowLoadedIcon()
    {
        SessionFallbackIcon.Visibility = Visibility.Collapsed;
        SessionIconImage.Visibility = Visibility.Visible;
    }

    private void CommitVolumeChange()
    {
        if (!hasPendingVolumeCommit)
            return;

        var volumeSession = VolumeSession;
        if (volumeSession is null)
        {
            hasPendingVolumeCommit = false;
            return;
        }

        var volume = (float)(VolumeSlider.Value / 100d);
        bool? muteUpdate = null;

        // If the user drags the slider above 0 while muted, automatically unmute.
        if (isMuted && volume > 0.005f)
        {
            isMuted = false;
            muteUpdate = false;
            pendingUiMute = false;
            pendingUiMuteUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
        }

        if (Math.Abs(volume - lastCommittedVolume) < 0.005f && muteUpdate is null)
        {
            hasPendingVolumeCommit = false;
            UpdateMuteVisuals();
            return;
        }

        hasPendingVolumeCommit = false;
        lastCommittedVolume = volume;
        if (volume > 0.005f)
            lastAudibleVolume = volume;

        pendingUiVolume = volume;
        pendingUiVolumeUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
        var updatedSession = UpdateCurrentDeviceState(volumeSession, volume, isMuted);
        ReplaceSession(volumeFlow, updatedSession);
        UpdateMuteVisuals();
        VolumeChanged?.Invoke(this, new MixerVolumeChangedEventArgs(updatedSession, volume, muteUpdate));
    }

    private float ResolveDisplayedVolume(float snapshotVolume)
    {
        if (pendingUiVolume is not float optimisticVolume)
            return snapshotVolume;

        if (Math.Abs(snapshotVolume - optimisticVolume) < 0.01f)
        {
            ClearPendingVolumeOverride();
            return snapshotVolume;
        }

        if (DateTimeOffset.UtcNow <= pendingUiVolumeUntil)
            return optimisticVolume;

        ClearPendingVolumeOverride();
        return snapshotVolume;
    }

    private bool ResolveDisplayedMute(bool snapshotMuted)
    {
        if (pendingUiMute is not bool optimisticMute)
            return snapshotMuted;

        if (snapshotMuted == optimisticMute)
        {
            ClearPendingMuteOverride();
            return snapshotMuted;
        }

        if (DateTimeOffset.UtcNow <= pendingUiMuteUntil)
            return optimisticMute;

        ClearPendingMuteOverride();
        return snapshotMuted;
    }

    private void ClearPendingVolumeOverride()
    {
        pendingUiVolume = null;
        pendingUiVolumeUntil = default;
    }

    private void ClearPendingMuteOverride()
    {
        pendingUiMute = null;
        pendingUiMuteUntil = default;
    }

    private void ClearPendingOverrides()
    {
        ClearPendingVolumeOverride();
        ClearPendingMuteOverride();
    }

    private bool TryUpdateSessionVolume(EDataFlow flow, string deviceId, float volume, bool muted)
    {
        var session = appSession.GetSession(flow);
        if (session is null)
            return false;

        var deviceName = devices.FirstOrDefault(device =>
            string.Equals(device.Id, deviceId, StringComparison.OrdinalIgnoreCase))?.Name ?? deviceId;
        ReplaceSession(flow, session.WithDeviceVolume(deviceId, deviceName, volume, muted));
        return true;
    }

    private MixerSessionInfo UpdateCurrentDeviceState(MixerSessionInfo session, float volume, bool isMuted)
    {
        if (string.IsNullOrWhiteSpace(session.VolumeDeviceId))
            return session with { Volume = volume, IsMuted = isMuted };

        var deviceName = devices.FirstOrDefault(device =>
            string.Equals(device.Id, session.VolumeDeviceId, StringComparison.OrdinalIgnoreCase))?.Name
            ?? session.VolumeDeviceId;
        return session.WithDeviceVolume(session.VolumeDeviceId, deviceName, volume, isMuted);
    }

    private void ReplaceSession(EDataFlow flow, MixerSessionInfo updatedSession)
    {
        var outputSession = flow == EDataFlow.eRender ? updatedSession : appSession.OutputSession;
        var inputSession = flow == EDataFlow.eCapture ? updatedSession : appSession.InputSession;

        appSession = new MixerAppSessionInfo
        {
            SessionKey = appSession.SessionKey,
            PrimarySession = outputSession ?? inputSession ?? updatedSession,
            OutputSession = outputSession,
            InputSession = inputSession,
            PresetOutputRoute = appSession.PresetOutputRoute,
            PresetInputRoute = appSession.PresetInputRoute
        };
    }

    private void ReplaceRouteSession(EDataFlow flow, MixerSessionInfo updatedRouteSession)
    {
        var outputSession = appSession.OutputSession;
        var inputSession = appSession.InputSession;
        var presetOutputRoute = appSession.PresetOutputRoute;
        var presetInputRoute = appSession.PresetInputRoute;

        if (flow == EDataFlow.eRender)
        {
            if (outputSession is not null)
                outputSession = updatedRouteSession;
            else
                presetOutputRoute = updatedRouteSession;
        }
        else if (flow == EDataFlow.eCapture)
        {
            if (inputSession is not null)
                inputSession = updatedRouteSession;
            else
                presetInputRoute = updatedRouteSession;
        }

        appSession = new MixerAppSessionInfo
        {
            SessionKey = appSession.SessionKey,
            PrimarySession = outputSession ?? inputSession ?? appSession.PrimarySession,
            OutputSession = outputSession,
            InputSession = inputSession,
            PresetOutputRoute = presetOutputRoute,
            PresetInputRoute = presetInputRoute
        };
    }

    private void UpdateInteractionState()
    {
        var nextState = isVolumeInteracting || isRoutePickerInteracting;
        if (nextState == isInteracting)
            return;

        isInteracting = nextState;
        InteractionStateChanged?.Invoke(this, new MixerInteractionStateChangedEventArgs(VolumeSession ?? appSession.PrimarySession, isInteracting));
    }

    private static string GetFlowLabel(EDataFlow flow)
    {
        return flow == EDataFlow.eRender ? "输出" : "输入";
    }
}
