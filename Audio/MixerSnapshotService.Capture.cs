using System.Collections.Generic;

namespace AudioRoute;

internal static partial class MixerSnapshotService
{
    public static PanelSnapshot BuildPanelSnapshot(
        PanelSnapshot? cachedSnapshot,
        IReadOnlyList<AudioDevice>? devices = null,
        RefreshSessionScope scope = RefreshSessionScope.All)
    {
        scope &= RefreshSessionScope.All;
        if (scope == RefreshSessionScope.None || cachedSnapshot is null)
            scope = RefreshSessionScope.All;

        devices ??= DeviceEnumerator.EnumerateDevices(EDataFlow.eAll);
        var renderDeviceMap = CreateDeviceMap(devices, EDataFlow.eRender);
        var captureDeviceMap = CreateDeviceMap(devices, EDataFlow.eCapture);
        var outputSessions = (scope & RefreshSessionScope.Render) != 0
            ? AudioSessionService.GetActiveSessions(EDataFlow.eRender, renderDeviceMap)
            : GetSessionsForFlow(cachedSnapshot!, EDataFlow.eRender);
        var inputSessions = (scope & RefreshSessionScope.Capture) != 0
            ? AudioSessionService.GetActiveSessions(EDataFlow.eCapture, captureDeviceMap)
            : GetSessionsForFlow(cachedSnapshot!, EDataFlow.eCapture);

        if (cachedSnapshot is not null)
        {
            outputSessions = PreserveKnownDeviceStates(
                outputSessions,
                GetSessionsForFlow(cachedSnapshot, EDataFlow.eRender),
                devices,
                EDataFlow.eRender);
            inputSessions = PreserveKnownDeviceStates(
                inputSessions,
                GetSessionsForFlow(cachedSnapshot, EDataFlow.eCapture),
                devices,
                EDataFlow.eCapture);
        }

        var routingSupport = AudioPolicyManager.GetRoutingSupport();
        var sessions = MergeSessions(
            outputSessions,
            inputSessions,
            renderDeviceMap,
            captureDeviceMap,
            routingSupport,
            resolvePresetDevices: routingSupport.IsSupported
                ? static (pids, flow) => AudioPolicyManager.GetAppDefaultDevices(pids, flow)
                : null);

        return new PanelSnapshot(devices, sessions);
    }
}
