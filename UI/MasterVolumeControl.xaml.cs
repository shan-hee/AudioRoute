using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Input;
using Microsoft.UI.Xaml.Media;
using Windows.UI;

namespace AudioRoute;

public sealed partial class MasterVolumeControl : UserControl
{
    private static readonly TimeSpan PendingSyncTimeout = TimeSpan.FromSeconds(3);
    private static readonly SolidColorBrush ActiveIconBrush = new(Color.FromArgb(255, 255, 255, 255));
    private static readonly SolidColorBrush MutedIconBrush = new(Color.FromArgb(255, 150, 150, 150));

    private bool updatingUi;
    private bool isInteracting;
    private bool isMuted;
    private float lastAudibleVolume = 0.5f;
    private float? pendingUiVolume;
    private DateTimeOffset pendingUiVolumeUntil;
    private bool? pendingUiMute;
    private DateTimeOffset pendingUiMuteUntil;

    public MasterVolumeControl()
    {
        InitializeComponent();
        MasterVolumeSlider.AddHandler(PointerPressedEvent, new PointerEventHandler(MasterVolumeSlider_PointerPressed), true);
        MasterVolumeSlider.AddHandler(PointerReleasedEvent, new PointerEventHandler(MasterVolumeSlider_PointerReleased), true);
        MasterVolumeSlider.AddHandler(PointerCaptureLostEvent, new PointerEventHandler(MasterVolumeSlider_PointerCaptureLost), true);
    }

    public event Action<float?, bool?>? VolumeChangeRequested;

    public event Action<bool>? InteractionStateChanged;

    public void UpdateDeviceLabel(IReadOnlyList<AudioDevice>? devices)
    {
        var defaultRender = devices?.FirstOrDefault(device => device.Flow == EDataFlow.eRender && device.IsDefault);
        var name = defaultRender?.Name ?? "无默认输出设备";
        MasterDeviceTextBlock.Text = name;
        ToolTipService.SetToolTip(MasterDeviceTextBlock, name);
    }

    public void ApplyObservedState(MasterVolumeState? state)
    {
        if (state is not MasterVolumeState value)
        {
            MasterVolumeSlider.IsEnabled = false;
            MasterMuteButton.IsEnabled = false;
            MasterVolumePercentTextBlock.Text = "--";
            MasterMuteIcon.Glyph = "\uE74F";
            MasterMuteIcon.Foreground = MutedIconBrush;
            return;
        }

        MasterVolumeSlider.IsEnabled = true;
        MasterMuteButton.IsEnabled = true;

        var observedVolume = value.Percentage / 100f;
        if (isInteracting)
        {
            if (pendingUiVolume is float optVol && Math.Abs(optVol - observedVolume) < 0.015f)
                ClearPendingVolumeOverride();

            if (pendingUiMute is bool optMute && optMute == value.IsMuted)
                ClearPendingMuteOverride();

            return;
        }

        var displayVolume = ResolveDisplayedVolume(observedVolume);
        var displayMuted = ResolveDisplayedMute(value.IsMuted);
        isMuted = displayMuted;
        if (displayVolume > 0.005f)
            lastAudibleVolume = displayVolume;

        var percentage = Math.Clamp((int)Math.Round(displayVolume * 100), 0, 100);
        updatingUi = true;
        MasterVolumeSlider.Value = percentage;
        updatingUi = false;

        UpdateVisuals(percentage);
    }

    private void UpdateVisuals(int percentage)
    {
        var visuallyMuted = isMuted || percentage <= 0;
        if (visuallyMuted)
            MasterMuteIcon.Glyph = "\uE74F";
        else if (percentage < 34)
            MasterMuteIcon.Glyph = "\uE993";
        else if (percentage < 67)
            MasterMuteIcon.Glyph = "\uE994";
        else
            MasterMuteIcon.Glyph = "\uE767";

        MasterMuteIcon.Foreground = visuallyMuted ? MutedIconBrush : ActiveIconBrush;
        MasterVolumeSlider.Opacity = isMuted ? 0.5d : 1d;
        MasterVolumePercentTextBlock.Opacity = visuallyMuted ? 0.5d : 0.9d;
        MasterVolumePercentTextBlock.Text = $"{percentage}%";
        ToolTipService.SetToolTip(MasterMuteButton, visuallyMuted ? "取消静音" : "静音");
    }

    private void MasterMuteButton_Click(object sender, RoutedEventArgs e)
    {
        var currentPercent = Math.Clamp((int)Math.Round(MasterVolumeSlider.Value), 0, 100);
        if (isMuted || currentPercent <= 0)
        {
            float? restoredVolume = null;
            if (currentPercent <= 0)
            {
                var restore = Math.Clamp(lastAudibleVolume, 0.05f, 1f);
                restoredVolume = restore;
                currentPercent = Math.Clamp((int)Math.Round(restore * 100), 0, 100);
                updatingUi = true;
                MasterVolumeSlider.Value = currentPercent;
                updatingUi = false;
                pendingUiVolume = restore;
                pendingUiVolumeUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
            }

            isMuted = false;
            pendingUiMute = false;
            pendingUiMuteUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
            UpdateVisuals(currentPercent);
            VolumeChangeRequested?.Invoke(restoredVolume, false);
        }
        else
        {
            lastAudibleVolume = currentPercent / 100f;
            isMuted = true;
            pendingUiMute = true;
            pendingUiMuteUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
            UpdateVisuals(currentPercent);
            VolumeChangeRequested?.Invoke(null, true);
        }
    }

    private void MasterVolumeSlider_PointerPressed(object sender, PointerRoutedEventArgs e)
    {
        if (isInteracting)
            return;

        isInteracting = true;
        InteractionStateChanged?.Invoke(true);
    }

    private void MasterVolumeSlider_PointerReleased(object sender, PointerRoutedEventArgs e)
    {
        EndInteraction();
    }

    private void MasterVolumeSlider_PointerCaptureLost(object sender, PointerRoutedEventArgs e)
    {
        EndInteraction();
    }

    private void EndInteraction()
    {
        if (!isInteracting)
            return;

        isInteracting = false;
        InteractionStateChanged?.Invoke(false);
    }

    private void MasterVolumeSlider_ValueChanged(object sender, Microsoft.UI.Xaml.Controls.Primitives.RangeBaseValueChangedEventArgs e)
    {
        var percentage = Math.Clamp((int)Math.Round(MasterVolumeSlider.Value), 0, 100);
        if (updatingUi)
        {
            UpdateVisuals(percentage);
            return;
        }

        var scalar = percentage / 100f;
        bool? muteUpdate = null;
        if (isMuted && scalar > 0.005f)
        {
            isMuted = false;
            muteUpdate = false;
            pendingUiMute = false;
            pendingUiMuteUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
        }

        if (scalar > 0.005f)
            lastAudibleVolume = scalar;

        pendingUiVolume = scalar;
        pendingUiVolumeUntil = DateTimeOffset.UtcNow + PendingSyncTimeout;
        UpdateVisuals(percentage);
        VolumeChangeRequested?.Invoke(scalar, muteUpdate);
    }

    private float ResolveDisplayedVolume(float observedVolume)
    {
        if (pendingUiVolume is not float optimisticVolume)
            return observedVolume;

        if (Math.Abs(observedVolume - optimisticVolume) < 0.015f)
        {
            ClearPendingVolumeOverride();
            return observedVolume;
        }

        if (DateTimeOffset.UtcNow <= pendingUiVolumeUntil)
            return optimisticVolume;

        ClearPendingVolumeOverride();
        return observedVolume;
    }

    private bool ResolveDisplayedMute(bool observedMuted)
    {
        if (pendingUiMute is not bool optimisticMute)
            return observedMuted;

        if (observedMuted == optimisticMute)
        {
            ClearPendingMuteOverride();
            return observedMuted;
        }

        if (DateTimeOffset.UtcNow <= pendingUiMuteUntil)
            return optimisticMute;

        ClearPendingMuteOverride();
        return observedMuted;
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
}
