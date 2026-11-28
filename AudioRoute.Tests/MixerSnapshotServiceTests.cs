using System.Collections.Generic;
using Xunit;

namespace AudioRoute.Tests;

public sealed class MixerSnapshotServiceTests
{
    private static readonly AudioDevice DefaultSpeaker = new()
    {
        Id = "render-1",
        Name = "Speakers",
        Flow = EDataFlow.eRender,
        IsDefault = true
    };

    private static readonly AudioDevice UsbMic = new()
    {
        Id = "capture-1",
        Name = "USB Mic",
        Flow = EDataFlow.eCapture,
        IsDefault = true
    };

    private static MixerSessionInfo CreateSession(
        string key,
        int pid,
        string displayName,
        EDataFlow flow,
        bool isSystem = false,
        float volume = 0.8f,
        bool isMuted = false)
    {
        return new MixerSessionInfo
        {
            SessionKey = key,
            ProcessId = pid,
            DisplayName = displayName,
            ProcessName = displayName,
            Flow = flow,
            IsSystemSession = isSystem,
            Volume = volume,
            IsMuted = isMuted,
            ActualDeviceSummary = flow == EDataFlow.eRender ? DefaultSpeaker.Name : UsbMic.Name,
            BoundDeviceSummary = "跟随系统默认"
        };
    }

    [Fact]
    public void MergeSessions_OrdersSystemFirstAndPopulatesPresetInputRoute()
    {
        var devices = new[] { DefaultSpeaker, UsbMic };
        var renderMap = MixerSnapshotService.CreateDeviceMap(devices, EDataFlow.eRender);
        var captureMap = MixerSnapshotService.CreateDeviceMap(devices, EDataFlow.eCapture);

        var outputSessions = new[]
        {
            CreateSession("pid:200", 200, "Zebra", EDataFlow.eRender),
            CreateSession("system", 0, "系统声音", EDataFlow.eRender, isSystem: true),
            CreateSession("pid:100", 100, "Alpha", EDataFlow.eRender)
        };

        var merged = MixerSnapshotService.MergeSessions(
            outputSessions,
            new List<MixerSessionInfo>(),
            renderMap,
            captureMap,
            AudioRoutingSupport.Supported,
            resolvePresetDevices: (pids, flow) => flow == EDataFlow.eCapture
                ? new Dictionary<uint, string?> { [100] = UsbMic.Id, [200] = null }
                : new Dictionary<uint, string?>());

        Assert.Equal(3, merged.Count);
        Assert.True(merged[0].IsSystemSession);
        Assert.Null(merged[0].PresetInputRoute);

        Assert.Equal("Alpha", merged[1].DisplayName);
        Assert.Null(merged[1].InputSession);
        Assert.NotNull(merged[1].PresetInputRoute);
        Assert.Equal(UsbMic.Id, merged[1].PresetInputRoute!.BoundDeviceId);
        Assert.Equal(UsbMic.Name, merged[1].PresetInputRoute!.BoundDeviceSummary);

        Assert.Equal("Zebra", merged[2].DisplayName);
        Assert.NotNull(merged[2].PresetInputRoute);
        Assert.Null(merged[2].PresetInputRoute!.BoundDeviceId);
        Assert.Equal("跟随系统默认", merged[2].PresetInputRoute!.BoundDeviceSummary);
    }

    [Fact]
    public void UpdateSessionRoute_UpdatesPresetInputRouteWhenNoActiveInputSession()
    {
        var devices = new[] { DefaultSpeaker, UsbMic };
        var renderMap = MixerSnapshotService.CreateDeviceMap(devices, EDataFlow.eRender);
        var captureMap = MixerSnapshotService.CreateDeviceMap(devices, EDataFlow.eCapture);

        var sessions = MixerSnapshotService.MergeSessions(
            new[] { CreateSession("pid:100", 100, "App", EDataFlow.eRender) },
            new List<MixerSessionInfo>(),
            renderMap,
            captureMap,
            AudioRoutingSupport.Supported,
            resolvePresetDevices: (_, _) => new Dictionary<uint, string?>());

        var snapshot = new PanelSnapshot(devices, sessions);
        var updated = MixerSnapshotService.UpdateSessionRoute(
            snapshot,
            "pid:100",
            EDataFlow.eCapture,
            UsbMic.Id,
            UsbMic.Name,
            out var changed);

        Assert.True(changed);
        Assert.Null(updated.Sessions[0].InputSession);
        Assert.Equal(UsbMic.Id, updated.Sessions[0].PresetInputRoute?.BoundDeviceId);
        Assert.Equal(UsbMic.Name, updated.Sessions[0].PresetInputRoute?.BoundDeviceSummary);
        Assert.False(MixerSnapshotService.AreAppSessionsEquivalent(snapshot.Sessions[0], updated.Sessions[0]));
    }

    [Fact]
    public void UpdateSessionAudioState_UpdatesVolumeAndMuteIndependently()
    {
        var devices = new[] { DefaultSpeaker };
        var output = CreateSession("pid:100", 100, "App", EDataFlow.eRender, volume: 0.75f, isMuted: false);
        var appSession = new MixerAppSessionInfo
        {
            SessionKey = "pid:100",
            PrimarySession = output,
            OutputSession = output
        };
        var snapshot = new PanelSnapshot(devices, new[] { appSession });

        var mutedSnapshot = MixerSnapshotService.UpdateSessionAudioState(snapshot, "pid:100", EDataFlow.eRender, volume: null, isMuted: true, out var changed);

        Assert.True(changed);
        Assert.True(mutedSnapshot.Sessions[0].OutputSession!.IsMuted);
        Assert.Equal(0.75f, mutedSnapshot.Sessions[0].OutputSession!.Volume, precision: 3);
    }
}
