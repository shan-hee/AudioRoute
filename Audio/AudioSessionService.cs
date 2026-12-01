using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using NAudio.CoreAudioApi;
using NAudioAudioSessionState = NAudio.CoreAudioApi.Interfaces.AudioSessionState;
using NAudioDataFlow = NAudio.CoreAudioApi.DataFlow;
using NAudioDeviceState = NAudio.CoreAudioApi.DeviceState;

namespace AudioRoute;

public static class AudioSessionService
{
    private const uint ProcessQueryLimitedInformation = 0x1000;
    private static readonly TimeSpan ProcessMetadataCacheDuration = TimeSpan.FromMinutes(2);
    private static readonly TimeSpan FileDescriptionCacheDuration = TimeSpan.FromMinutes(30);
    private static readonly ExpiringCache<int, ProcessMetadata> ProcessMetadataCache = new(ProcessMetadataCacheDuration, 256);
    private static readonly ExpiringCache<string, string> FileDescriptionCache = new(FileDescriptionCacheDuration, 256, StringComparer.OrdinalIgnoreCase);

    public static IReadOnlyList<MixerSessionInfo> GetActiveSessions(EDataFlow flow, IReadOnlyDictionary<string, AudioDevice>? deviceMap = null)
    {
        deviceMap ??= CreateDeviceMap(DeviceEnumerator.EnumerateDevices(flow), flow);
        var routingSupport = AudioPolicyManager.GetRoutingSupport();
        var aggregates = new Dictionary<string, SessionAggregate>(StringComparer.OrdinalIgnoreCase);

        using var enumerator = new MMDeviceEnumerator();
        var audioDevices = enumerator.EnumerateAudioEndPoints(ToNaudioFlow(flow), NAudioDeviceState.Active);

        for (var deviceIndex = 0; deviceIndex < audioDevices.Count; deviceIndex++)
        {
            using var audioDevice = audioDevices[deviceIndex];
            var audioDeviceId = audioDevice.ID;
            var audioDeviceName = deviceMap.TryGetValue(audioDeviceId, out var mappedDevice)
                ? mappedDevice.Name
                : audioDevice.FriendlyName;
            var audioSessionManager = audioDevice.AudioSessionManager;
            try
            {
                var sessions = audioSessionManager.Sessions;
                for (var sessionIndex = 0; sessionIndex < sessions.Count; sessionIndex++)
                {
                    using var session = sessions[sessionIndex];
                    if (!ShouldIncludeSession(session))
                        continue;

                    var processId = checked((int)session.GetProcessID);
                    var sessionKey = BuildSessionKey(session, processId);
                    if (!aggregates.TryGetValue(sessionKey, out var aggregate))
                    {
                        aggregate = CreateAggregate(session, flow, processId);
                        aggregates.Add(sessionKey, aggregate);
                    }

                    var simpleAudioVolume = session.SimpleAudioVolume;
                    try
                    {
                        aggregate.AddSample(audioDeviceId, audioDeviceName, simpleAudioVolume.Volume, simpleAudioVolume.Mute);
                    }
                    finally
                    {
                        simpleAudioVolume.Dispose();
                    }
                }
            }
            catch (Exception ex)
            {
                RuntimeLog.WriteException($"枚举设备音频会话失败: flow={flow}, deviceIndex={deviceIndex}", ex);
            }
            finally
            {
                // NAudio.CoreAudioApi.AudioSessionManager has a public Dispose() method but does NOT implement IDisposable.
                audioSessionManager.Dispose();
            }
        }

        IReadOnlyDictionary<uint, string?>? boundDeviceMap = null;
        if (routingSupport.IsSupported && aggregates.Count > 0)
        {
            var processIds = aggregates.Values
                .Where(aggregate => aggregate.ProcessId > 0)
                .Select(aggregate => (uint)aggregate.ProcessId)
                .Distinct()
                .ToArray();

            if (processIds.Length > 0)
                boundDeviceMap = AudioPolicyManager.GetAppDefaultDevices(processIds, flow);
        }

        return aggregates.Values
            .Select(aggregate => aggregate.ToSnapshot(flow, deviceMap, routingSupport, boundDeviceMap))
            .OrderBy(session => session.IsSystemSession ? 0 : 1)
            .ThenBy(session => session.DisplayName, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
    }

    public static bool SetSessionAudioState(
        string sessionKey,
        EDataFlow flow,
        string? deviceId,
        float? volume,
        bool? isMuted)
    {
        if (volume is null && isMuted is null)
            return false;

        float? clampedVolume = volume.HasValue ? Math.Clamp(volume.Value, 0f, 1f) : null;
        var sessionMatcher = SessionMatcher.Create(sessionKey);
        return UpdateMatchingSessions(sessionMatcher, flow, deviceId, session =>
        {
            var simpleAudioVolume = session.SimpleAudioVolume;
            try
            {
                if (clampedVolume.HasValue)
                    simpleAudioVolume.Volume = clampedVolume.Value;

                if (isMuted.HasValue)
                    simpleAudioVolume.Mute = isMuted.Value;
            }
            finally
            {
                simpleAudioVolume.Dispose();
            }
        });
    }

    private static bool UpdateMatchingSessions(
        SessionMatcher sessionMatcher,
        EDataFlow flow,
        string? deviceId,
        Action<AudioSessionControl> update)
    {
        var updated = false;
        using var enumerator = new MMDeviceEnumerator();
        var audioDevices = enumerator.EnumerateAudioEndPoints(ToNaudioFlow(flow), NAudioDeviceState.Active);

        for (var deviceIndex = 0; deviceIndex < audioDevices.Count; deviceIndex++)
        {
            using var audioDevice = audioDevices[deviceIndex];
            if (!string.IsNullOrWhiteSpace(deviceId) &&
                !string.Equals(audioDevice.ID, deviceId, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var audioSessionManager = audioDevice.AudioSessionManager;
            try
            {
                var sessions = audioSessionManager.Sessions;
                for (var sessionIndex = 0; sessionIndex < sessions.Count; sessionIndex++)
                {
                    using var session = sessions[sessionIndex];
                    if (!sessionMatcher.IsMatch(session))
                        continue;

                    update(session);
                    updated = true;
                }
            }
            finally
            {
                audioSessionManager.Dispose();
            }
        }

        return updated;
    }

    private static SessionAggregate CreateAggregate(AudioSessionControl session, EDataFlow flow, int processId)
    {
        if (session.IsSystemSoundsSession || processId <= 0)
        {
            return new SessionAggregate(
                sessionKey: BuildSessionKey(session, processId),
                processId: 0,
                flow: flow,
                displayName: "系统声音",
                processName: "系统声音",
                executablePath: null,
                isSystemSession: true);
        }

        var displayName = session.DisplayName;
        var processMetadata = TryGetProcessMetadata(processId);
        var processName = processMetadata?.ProcessName ?? $"PID {processId}";
        var executablePath = processMetadata?.ExecutablePath;

        if (string.IsNullOrWhiteSpace(displayName))
            displayName = processMetadata?.FileDescription;

        if (string.IsNullOrWhiteSpace(displayName))
            displayName = processMetadata?.MainWindowTitle;

        if (string.IsNullOrWhiteSpace(displayName))
            displayName = processName;

        return new SessionAggregate(
            sessionKey: BuildSessionKey(session, processId),
            processId: processId,
            flow: flow,
            displayName: displayName,
            processName: processName,
            executablePath: executablePath,
            isSystemSession: false);
    }

    private static bool ShouldIncludeSession(AudioSessionControl session)
    {
        try
        {
            if (session.IsSystemSoundsSession)
                return true;

            if (session.GetProcessID == 0)
                return false;

            return session.State != NAudioAudioSessionState.AudioSessionStateExpired;
        }
        catch
        {
            return false;
        }
    }

    private static string BuildSessionKey(AudioSessionControl session, int processId)
    {
        if (session.IsSystemSoundsSession || processId <= 0)
            return "system";

        return $"pid:{processId}";
    }

    private static string? TryGetProcessImagePath(int processId)
    {
        var handle = OpenProcess(ProcessQueryLimitedInformation, false, (uint)processId);
        if (handle == IntPtr.Zero)
            return null;

        try
        {
            var capacity = 1024;
            var buffer = new char[capacity];
            var size = (uint)capacity;
            if (QueryFullProcessImageName(handle, 0, buffer, ref size) && size > 0)
                return new string(buffer, 0, (int)size);

            return null;
        }
        finally
        {
            _ = CloseHandle(handle);
        }
    }

    private static string? TryGetFileDescription(string? executablePath)
    {
        if (string.IsNullOrWhiteSpace(executablePath) || !File.Exists(executablePath))
            return null;

        try
        {
            var fileVersionInfo = FileVersionInfo.GetVersionInfo(executablePath);
            return string.IsNullOrWhiteSpace(fileVersionInfo.FileDescription)
                ? Path.GetFileNameWithoutExtension(executablePath)
                : fileVersionInfo.FileDescription;
        }
        catch
        {
            return Path.GetFileNameWithoutExtension(executablePath);
        }
    }

    private static IReadOnlyDictionary<string, AudioDevice> CreateDeviceMap(IReadOnlyList<AudioDevice> devices, EDataFlow flow)
    {
        var deviceMap = new Dictionary<string, AudioDevice>(devices.Count, StringComparer.OrdinalIgnoreCase);

        foreach (var device in devices)
        {
            if (device.Flow == flow)
                deviceMap[device.Id] = device;
        }

        return deviceMap;
    }

    private static ProcessMetadata? TryGetProcessMetadata(int processId)
    {
        if (ProcessMetadataCache.TryGetValue(processId, out var cachedMetadata))
            return cachedMetadata;

        try
        {
            var executablePath = TryGetProcessImagePath(processId);
            string? processName = null;
            string? mainWindowTitle = null;

            try
            {
                using var process = Process.GetProcessById(processId);
                processName = process.ProcessName;
                if (!string.IsNullOrWhiteSpace(process.MainWindowTitle))
                    mainWindowTitle = process.MainWindowTitle;
            }
            catch
            {
                if (!string.IsNullOrWhiteSpace(executablePath))
                    processName = Path.GetFileNameWithoutExtension(executablePath);
            }

            if (string.IsNullOrWhiteSpace(processName) && string.IsNullOrWhiteSpace(executablePath))
                return null;

            var metadata = new ProcessMetadata(
                processName ?? $"PID {processId}",
                executablePath,
                TryGetCachedFileDescription(executablePath),
                mainWindowTitle);

            ProcessMetadataCache.Set(processId, metadata);
            return metadata;
        }
        catch
        {
            return null;
        }
    }

    private static string? TryGetCachedFileDescription(string? executablePath)
    {
        if (string.IsNullOrWhiteSpace(executablePath))
            return null;

        if (FileDescriptionCache.TryGetValue(executablePath, out var cachedDescription))
            return cachedDescription;

        var description = TryGetFileDescription(executablePath);
        if (string.IsNullOrWhiteSpace(description))
            return null;

        FileDescriptionCache.Set(executablePath, description);
        return description;
    }

    private static NAudioDataFlow ToNaudioFlow(EDataFlow flow)
    {
        return flow switch
        {
            EDataFlow.eRender => NAudioDataFlow.Render,
            EDataFlow.eCapture => NAudioDataFlow.Capture,
            _ => throw new NotSupportedException($"Unsupported flow: {flow}")
        };
    }

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr OpenProcess(uint dwDesiredAccess, [MarshalAs(UnmanagedType.Bool)] bool bInheritHandle, uint dwProcessId);

    [DllImport("kernel32.dll", EntryPoint = "QueryFullProcessImageNameW", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool QueryFullProcessImageName(IntPtr hProcess, uint dwFlags, [Out] char[] lpExeName, ref uint lpdwSize);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CloseHandle(IntPtr hObject);

    private sealed class SessionAggregate
    {
        private readonly Dictionary<string, DeviceSessionAggregate> deviceSessions = new(StringComparer.OrdinalIgnoreCase);

        public SessionAggregate(string sessionKey, int processId, EDataFlow flow, string displayName, string processName, string? executablePath, bool isSystemSession)
        {
            SessionKey = sessionKey;
            ProcessId = processId;
            Flow = flow;
            DisplayName = displayName;
            ProcessName = processName;
            ExecutablePath = executablePath;
            IsSystemSession = isSystemSession;
        }

        public string SessionKey { get; }

        public int ProcessId { get; }

        public EDataFlow Flow { get; }

        public string DisplayName { get; }

        public string ProcessName { get; }

        public string? ExecutablePath { get; }

        public bool IsSystemSession { get; }

        public void AddSample(string deviceId, string deviceName, float volume, bool isMuted)
        {
            if (string.IsNullOrWhiteSpace(deviceId))
                return;

            if (!deviceSessions.TryGetValue(deviceId, out var aggregate))
            {
                aggregate = new DeviceSessionAggregate(deviceId, deviceName);
                deviceSessions.Add(deviceId, aggregate);
            }

            aggregate.AddSample(volume, isMuted);
        }

        public MixerSessionInfo ToSnapshot(
            EDataFlow flow,
            IReadOnlyDictionary<string, AudioDevice> deviceMap,
            AudioRoutingSupport routingSupport,
            IReadOnlyDictionary<uint, string?>? boundDeviceMap)
        {
            string? boundDeviceId = null;
            var boundDeviceSummary = "跟随系统默认";
            var routingUnavailableReason = routingSupport.UnavailableReason;

            if (!routingSupport.IsSupported)
            {
                boundDeviceSummary = routingUnavailableReason ?? "当前系统不支持应用级音频路由。";
            }
            else if (ProcessId > 0)
            {
                if (boundDeviceMap is null || !boundDeviceMap.TryGetValue((uint)ProcessId, out boundDeviceId))
                    boundDeviceId = AudioPolicyManager.GetAppDefaultDevice((uint)ProcessId, flow);

                if (!string.IsNullOrWhiteSpace(boundDeviceId) && deviceMap.TryGetValue(boundDeviceId, out var boundDevice))
                    boundDeviceSummary = boundDevice.Name;
                else if (!string.IsNullOrWhiteSpace(boundDeviceId))
                    boundDeviceSummary = boundDeviceId;
            }

            var deviceStates = deviceSessions.Values
                .Select(aggregate => aggregate.ToSnapshot())
                .OrderBy(state => state.DeviceName, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
            var actualDeviceNames = deviceStates
                .Select(state => state.DeviceName)
                .Where(name => !string.IsNullOrWhiteSpace(name))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            var actualSummary = actualDeviceNames.Count switch
            {
                0 => "无活跃会话",
                1 => actualDeviceNames[0],
                _ => $"多个设备: {string.Join(", ", actualDeviceNames.Take(3))}"
            };

            var preferredDeviceId = boundDeviceId;
            if (string.IsNullOrWhiteSpace(preferredDeviceId))
                preferredDeviceId = deviceMap.Values.FirstOrDefault(device => device.IsDefault)?.Id;

            var volumeState = deviceStates.FirstOrDefault(state =>
                    string.Equals(state.DeviceId, preferredDeviceId, StringComparison.OrdinalIgnoreCase))
                ?? deviceStates.FirstOrDefault();

            return new MixerSessionInfo
            {
                SessionKey = SessionKey,
                DisplayName = DisplayName,
                ProcessName = ProcessName,
                ExecutablePath = ExecutablePath,
                Flow = Flow,
                ProcessId = ProcessId,
                Volume = volumeState?.Volume ?? 0f,
                IsMuted = volumeState?.IsMuted ?? true,
                IsSystemSession = IsSystemSession,
                IsRoutingSupported = routingSupport.IsSupported,
                RoutingUnavailableReason = routingUnavailableReason,
                ActualDeviceSummary = actualSummary,
                BoundDeviceId = boundDeviceId,
                BoundDeviceSummary = boundDeviceSummary,
                VolumeDeviceId = volumeState?.DeviceId ?? preferredDeviceId,
                DeviceStates = deviceStates
            };
        }
    }

    private sealed class DeviceSessionAggregate
    {
        private int sampleCount;
        private float totalVolume;
        private bool muted = true;

        public DeviceSessionAggregate(string deviceId, string deviceName)
        {
            DeviceId = deviceId;
            DeviceName = deviceName;
        }

        public string DeviceId { get; }

        public string DeviceName { get; }

        public void AddSample(float volume, bool isMuted)
        {
            totalVolume += volume;
            sampleCount++;
            muted &= isMuted;
        }

        public MixerDeviceSessionState ToSnapshot()
        {
            return new MixerDeviceSessionState(
                DeviceId,
                DeviceName,
                sampleCount == 0 ? 0f : totalVolume / sampleCount,
                muted);
        }
    }

    private sealed record ProcessMetadata(
        string ProcessName,
        string? ExecutablePath,
        string? FileDescription,
        string? MainWindowTitle);

    private readonly record struct SessionMatcher(bool IsSystemSession, int ProcessId)
    {
        public static SessionMatcher Create(string sessionKey)
        {
            if (string.Equals(sessionKey, "system", StringComparison.OrdinalIgnoreCase))
                return new SessionMatcher(true, 0);

            if (sessionKey.StartsWith("pid:", StringComparison.OrdinalIgnoreCase))
            {
                if (int.TryParse(sessionKey.AsSpan(4), out var processId))
                    return new SessionMatcher(false, processId);
            }

            return new SessionMatcher(false, int.MinValue);
        }

        public bool IsMatch(AudioSessionControl session)
        {
            if (IsSystemSession)
                return session.IsSystemSoundsSession;

            if (ProcessId <= 0)
                return false;

            return !session.IsSystemSoundsSession &&
                checked((int)session.GetProcessID) == ProcessId;
        }
    }
}
