using System;
using System.Collections.Generic;
using System.Linq;

namespace AudioRoute;

[Flags]
internal enum RefreshSessionScope
{
    None = 0,
    Render = 1,
    Capture = 2,
    All = Render | Capture
}

internal sealed record PanelSnapshot(IReadOnlyList<AudioDevice> Devices, IReadOnlyList<MixerAppSessionInfo> Sessions);

internal static partial class MixerSnapshotService
{
    public static IReadOnlyList<MixerAppSessionInfo> MergeSessions(
        IReadOnlyList<MixerSessionInfo> outputSessions,
        IReadOnlyList<MixerSessionInfo> inputSessions,
        IReadOnlyDictionary<string, AudioDevice> renderDeviceMap,
        IReadOnlyDictionary<string, AudioDevice> captureDeviceMap,
        AudioRoutingSupport routingSupport,
        Func<IReadOnlyCollection<uint>, EDataFlow, IReadOnlyDictionary<uint, string?>>? resolvePresetDevices = null)
    {
        var groupedSessions = new Dictionary<string, (MixerSessionInfo? Output, MixerSessionInfo? Input)>(StringComparer.OrdinalIgnoreCase);

        foreach (var session in outputSessions)
        {
            groupedSessions.TryGetValue(session.SessionKey, out var pair);
            pair.Output = session;
            groupedSessions[session.SessionKey] = pair;
        }

        foreach (var session in inputSessions)
        {
            groupedSessions.TryGetValue(session.SessionKey, out var pair);
            pair.Input = session;
            groupedSessions[session.SessionKey] = pair;
        }

        var missingInputPids = new List<uint>();
        var missingOutputPids = new List<uint>();

        if (routingSupport.IsSupported && resolvePresetDevices is not null)
        {
            foreach (var pair in groupedSessions.Values)
            {
                var primary = pair.Output ?? pair.Input;
                if (primary is null || primary.IsSystemSession || primary.ProcessId <= 0)
                    continue;

                if (pair.Input is null)
                    missingInputPids.Add((uint)primary.ProcessId);

                if (pair.Output is null)
                    missingOutputPids.Add((uint)primary.ProcessId);
            }
        }

        var presetInputDevices = missingInputPids.Count > 0 && resolvePresetDevices is not null
            ? resolvePresetDevices(missingInputPids, EDataFlow.eCapture)
            : null;
        var presetOutputDevices = missingOutputPids.Count > 0 && resolvePresetDevices is not null
            ? resolvePresetDevices(missingOutputPids, EDataFlow.eRender)
            : null;

        return OrderSessions(groupedSessions
            .Values
            .Select(pair =>
            {
                var primarySession = pair.Output ?? pair.Input
                    ?? throw new InvalidOperationException("会话聚合结果不能为空。");

                var presetOutputRoute = pair.Output is null && !primarySession.IsSystemSession && primarySession.ProcessId > 0
                    ? CreatePresetRouteSession(primarySession, EDataFlow.eRender, renderDeviceMap, routingSupport, presetOutputDevices)
                    : null;
                var presetInputRoute = pair.Input is null && !primarySession.IsSystemSession && primarySession.ProcessId > 0
                    ? CreatePresetRouteSession(primarySession, EDataFlow.eCapture, captureDeviceMap, routingSupport, presetInputDevices)
                    : null;

                return new MixerAppSessionInfo
                {
                    SessionKey = primarySession.SessionKey,
                    PrimarySession = primarySession,
                    OutputSession = pair.Output,
                    InputSession = pair.Input,
                    PresetOutputRoute = presetOutputRoute,
                    PresetInputRoute = presetInputRoute
                };
            }));
    }

    public static IReadOnlyList<MixerAppSessionInfo> OrderSessions(IEnumerable<MixerAppSessionInfo> sessions)
    {
        return sessions
            .OrderBy(session => session.IsSystemSession ? 0 : 1)
            .ThenBy(session => session.DisplayName, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
    }

    public static IReadOnlyList<MixerSessionInfo> PreserveKnownDeviceStates(
        IReadOnlyList<MixerSessionInfo> currentSessions,
        IReadOnlyList<MixerSessionInfo> previousSessions,
        IReadOnlyList<AudioDevice> devices,
        EDataFlow flow)
    {
        if (currentSessions.Count == 0 || previousSessions.Count == 0)
            return currentSessions;

        var previousMap = previousSessions.ToDictionary(
            session => session.SessionKey,
            StringComparer.OrdinalIgnoreCase);
        var defaultDeviceId = devices.FirstOrDefault(device => device.Flow == flow && device.IsDefault)?.Id;
        var mergedSessions = new List<MixerSessionInfo>(currentSessions.Count);

        foreach (var session in currentSessions)
        {
            if (!previousMap.TryGetValue(session.SessionKey, out var previousSession))
            {
                mergedSessions.Add(session);
                continue;
            }

            var statesByDevice = previousSession.DeviceStates.ToDictionary(
                state => state.DeviceId,
                StringComparer.OrdinalIgnoreCase);
            foreach (var state in session.DeviceStates)
                statesByDevice[state.DeviceId] = state;

            var merged = session with
            {
                DeviceStates = statesByDevice.Values
                    .OrderBy(state => state.DeviceName, StringComparer.CurrentCultureIgnoreCase)
                    .ToList()
            };
            var preferredDeviceId = merged.BoundDeviceId ?? defaultDeviceId ?? merged.VolumeDeviceId;
            mergedSessions.Add(merged.SelectVolumeDevice(preferredDeviceId));
        }

        return mergedSessions;
    }

    public static PanelSnapshot UpdateSessionAudioState(
        PanelSnapshot snapshot,
        string sessionKey,
        EDataFlow flow,
        string? deviceId,
        float? volume,
        bool? isMuted,
        out bool changed)
    {
        changed = false;
        if (volume is null && isMuted is null)
            return snapshot;

        var updatedSessions = new List<MixerAppSessionInfo>(snapshot.Sessions.Count);

        foreach (var appSession in snapshot.Sessions)
        {
            if (!string.Equals(appSession.SessionKey, sessionKey, StringComparison.OrdinalIgnoreCase))
            {
                updatedSessions.Add(appSession);
                continue;
            }

            var session = appSession.GetSession(flow);
            if (session is null)
            {
                updatedSessions.Add(appSession);
                continue;
            }

            var effectiveDeviceId = !string.IsNullOrWhiteSpace(deviceId)
                ? deviceId
                : session.VolumeDeviceId;

            MixerSessionInfo updatedSession;
            if (!string.IsNullOrWhiteSpace(effectiveDeviceId))
            {
                var existingState = session.DeviceStates.FirstOrDefault(state =>
                    string.Equals(state.DeviceId, effectiveDeviceId, StringComparison.OrdinalIgnoreCase));
                var nextVolume = volume ?? existingState?.Volume ?? session.Volume;
                var nextMuted = isMuted ?? existingState?.IsMuted ?? session.IsMuted;
                var deviceName = snapshot.Devices.FirstOrDefault(device =>
                    string.Equals(device.Id, effectiveDeviceId, StringComparison.OrdinalIgnoreCase))?.Name
                    ?? existingState?.DeviceName
                    ?? effectiveDeviceId;

                updatedSession = session.WithDeviceVolume(effectiveDeviceId, deviceName, nextVolume, nextMuted);
                if (updatedSession == session)
                {
                    updatedSessions.Add(appSession);
                    continue;
                }
            }
            else
            {
                var nextVolume = volume ?? session.Volume;
                var nextMuted = isMuted ?? session.IsMuted;
                if (Math.Abs(nextVolume - session.Volume) < 0.001f && nextMuted == session.IsMuted)
                {
                    updatedSessions.Add(appSession);
                    continue;
                }

                updatedSession = session with { Volume = nextVolume, IsMuted = nextMuted };
            }

            var outputSession = flow == EDataFlow.eRender ? updatedSession : appSession.OutputSession;
            var inputSession = flow == EDataFlow.eCapture ? updatedSession : appSession.InputSession;

            updatedSessions.Add(new MixerAppSessionInfo
            {
                SessionKey = appSession.SessionKey,
                PrimarySession = outputSession ?? inputSession ?? updatedSession,
                OutputSession = outputSession,
                InputSession = inputSession,
                PresetOutputRoute = appSession.PresetOutputRoute,
                PresetInputRoute = appSession.PresetInputRoute
            });

            changed = true;
        }

        return changed ? snapshot with { Sessions = updatedSessions } : snapshot;
    }

    public static PanelSnapshot UpdateSessionRoute(
        PanelSnapshot snapshot,
        string sessionKey,
        EDataFlow flow,
        string? boundDeviceId,
        string boundDeviceSummary,
        out bool changed)
    {
        changed = false;
        var updatedSessions = new List<MixerAppSessionInfo>(snapshot.Sessions.Count);
        var defaultDeviceId = snapshot.Devices.FirstOrDefault(device =>
            device.Flow == flow && device.IsDefault)?.Id;

        foreach (var appSession in snapshot.Sessions)
        {
            if (!string.Equals(appSession.SessionKey, sessionKey, StringComparison.OrdinalIgnoreCase))
            {
                updatedSessions.Add(appSession);
                continue;
            }

            var activeSession = appSession.GetSession(flow);
            var routeSession = activeSession ?? appSession.GetRouteSession(flow);
            if (routeSession is null)
            {
                updatedSessions.Add(appSession);
                continue;
            }

            var selectedDeviceId = boundDeviceId ?? defaultDeviceId;
            var updatedRoute = routeSession with { BoundDeviceId = boundDeviceId, BoundDeviceSummary = boundDeviceSummary };
            if (activeSession is not null)
                updatedRoute = updatedRoute.SelectVolumeDevice(selectedDeviceId);

            var outputSession = appSession.OutputSession;
            var inputSession = appSession.InputSession;
            var presetOutputRoute = appSession.PresetOutputRoute;
            var presetInputRoute = appSession.PresetInputRoute;

            if (flow == EDataFlow.eRender)
            {
                if (activeSession is not null)
                    outputSession = updatedRoute;
                else
                    presetOutputRoute = updatedRoute;
            }
            else if (flow == EDataFlow.eCapture)
            {
                if (activeSession is not null)
                    inputSession = updatedRoute;
                else
                    presetInputRoute = updatedRoute;
            }

            updatedSessions.Add(new MixerAppSessionInfo
            {
                SessionKey = appSession.SessionKey,
                PrimarySession = outputSession ?? inputSession ?? appSession.PrimarySession,
                OutputSession = outputSession,
                InputSession = inputSession,
                PresetOutputRoute = presetOutputRoute,
                PresetInputRoute = presetInputRoute
            });

            changed = true;
        }

        return changed ? snapshot with { Sessions = updatedSessions } : snapshot;
    }

    public static bool TryUpdateSessionDisplayName(
        PanelSnapshot snapshot,
        string sessionKey,
        EDataFlow flow,
        string displayName,
        out PanelSnapshot updatedSnapshot,
        out MixerAppSessionInfo? updatedAppSession)
    {
        updatedSnapshot = snapshot;
        updatedAppSession = null;

        var changed = false;
        var updatedSessions = new List<MixerAppSessionInfo>(snapshot.Sessions.Count);

        foreach (var appSession in snapshot.Sessions)
        {
            if (!string.Equals(appSession.SessionKey, sessionKey, StringComparison.OrdinalIgnoreCase))
            {
                updatedSessions.Add(appSession);
                continue;
            }

            var session = appSession.GetSession(flow);
            if (session is null || string.Equals(session.DisplayName, displayName, StringComparison.Ordinal))
            {
                updatedSessions.Add(appSession);
                continue;
            }

            var updatedSession = session with { DisplayName = displayName };
            var outputSession = flow == EDataFlow.eRender ? updatedSession : appSession.OutputSession;
            var inputSession = flow == EDataFlow.eCapture ? updatedSession : appSession.InputSession;

            updatedAppSession = new MixerAppSessionInfo
            {
                SessionKey = appSession.SessionKey,
                PrimarySession = outputSession ?? inputSession ?? updatedSession,
                OutputSession = outputSession,
                InputSession = inputSession,
                PresetOutputRoute = appSession.PresetOutputRoute,
                PresetInputRoute = appSession.PresetInputRoute
            };

            updatedSessions.Add(updatedAppSession);
            changed = true;
        }

        if (!changed)
            return false;

        updatedSnapshot = snapshot with { Sessions = OrderSessions(updatedSessions) };
        return true;
    }

    public static bool AreDevicesEquivalent(IReadOnlyList<AudioDevice>? left, IReadOnlyList<AudioDevice>? right)
    {
        if (ReferenceEquals(left, right))
            return true;

        if (left is null || right is null || left.Count != right.Count)
            return false;

        for (var index = 0; index < left.Count; index++)
        {
            var leftDevice = left[index];
            var rightDevice = right[index];
            if (!string.Equals(leftDevice.Id, rightDevice.Id, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(leftDevice.Name, rightDevice.Name, StringComparison.Ordinal) ||
                leftDevice.Flow != rightDevice.Flow ||
                leftDevice.IsDefault != rightDevice.IsDefault)
            {
                return false;
            }
        }

        return true;
    }

    public static bool AreAppSessionsEquivalent(MixerAppSessionInfo left, MixerAppSessionInfo right)
    {
        return string.Equals(left.SessionKey, right.SessionKey, StringComparison.OrdinalIgnoreCase) &&
            left.OutputSession == right.OutputSession &&
            left.InputSession == right.InputSession &&
            left.PresetOutputRoute == right.PresetOutputRoute &&
            left.PresetInputRoute == right.PresetInputRoute;
    }

    public static RefreshSessionScope GetRefreshScope(EDataFlow flow)
    {
        return flow switch
        {
            EDataFlow.eRender => RefreshSessionScope.Render,
            EDataFlow.eCapture => RefreshSessionScope.Capture,
            _ => RefreshSessionScope.All
        };
    }

    public static IReadOnlyDictionary<string, AudioDevice> CreateDeviceMap(IReadOnlyList<AudioDevice> devices, EDataFlow flow)
    {
        var deviceMap = new Dictionary<string, AudioDevice>(devices.Count, StringComparer.OrdinalIgnoreCase);

        foreach (var device in devices)
        {
            if (device.Flow == flow)
                deviceMap[device.Id] = device;
        }

        return deviceMap;
    }

    private static IReadOnlyList<MixerSessionInfo> GetSessionsForFlow(PanelSnapshot snapshot, EDataFlow flow)
    {
        var sessions = new List<MixerSessionInfo>(snapshot.Sessions.Count);

        foreach (var appSession in snapshot.Sessions)
        {
            var session = appSession.GetSession(flow);
            if (session is not null)
                sessions.Add(session);
        }

        return sessions;
    }

    private static MixerSessionInfo CreatePresetRouteSession(
        MixerSessionInfo primarySession,
        EDataFlow flow,
        IReadOnlyDictionary<string, AudioDevice> deviceMap,
        AudioRoutingSupport routingSupport,
        IReadOnlyDictionary<uint, string?>? presetDeviceMap)
    {
        string? boundDeviceId = null;
        var boundDeviceSummary = "跟随系统默认";

        if (!routingSupport.IsSupported)
        {
            boundDeviceSummary = routingSupport.UnavailableReason ?? "当前系统不支持应用级音频路由。";
        }
        else if (presetDeviceMap is not null && presetDeviceMap.TryGetValue((uint)primarySession.ProcessId, out boundDeviceId))
        {
            if (!string.IsNullOrWhiteSpace(boundDeviceId) && deviceMap.TryGetValue(boundDeviceId, out var boundDevice))
                boundDeviceSummary = boundDevice.Name;
            else if (!string.IsNullOrWhiteSpace(boundDeviceId))
                boundDeviceSummary = boundDeviceId;
        }

        return new MixerSessionInfo
        {
            SessionKey = primarySession.SessionKey,
            DisplayName = primarySession.DisplayName,
            ProcessName = primarySession.ProcessName,
            ExecutablePath = primarySession.ExecutablePath,
            Flow = flow,
            ProcessId = primarySession.ProcessId,
            Volume = 1f,
            IsMuted = false,
            IsSystemSession = false,
            IsRoutingSupported = routingSupport.IsSupported,
            RoutingUnavailableReason = routingSupport.UnavailableReason,
            ActualDeviceSummary = "未占用",
            BoundDeviceId = boundDeviceId,
            BoundDeviceSummary = boundDeviceSummary
        };
    }
}
