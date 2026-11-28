using System;
using System.Runtime.InteropServices;

namespace AudioRoute;

public readonly record struct MasterVolumeState(int Percentage, bool IsMuted, TrayVolumeIconKind IconKind);

public enum TrayVolumeIconKind
{
    NoDevice,
    Muted,
    ZeroBars,
    Low,
    Medium,
    High
}

public static class MasterVolumeService
{
    private const uint ClsCtxAll = 0x17;
    private static readonly Guid AudioEndpointVolumeInterfaceId = new("5CDF2C82-841E-4546-9722-0CF74078229A");

    public static MasterVolumeState? TryGetMasterVolumeState()
    {
        try
        {
            return WithDefaultRenderEndpointVolume(endpointVolume =>
            {
                if (endpointVolume.GetMasterVolumeLevelScalar(out var volumeScalar) != 0)
                    return (MasterVolumeState?)null;

                if (endpointVolume.GetMute(out var isMuted) != 0)
                    return null;

                return CreateState(volumeScalar, isMuted);
            });
        }
        catch
        {
            return null;
        }
    }

    public static bool TrySetMasterVolume(float volumeScalar)
    {
        try
        {
            var clamped = Math.Clamp(volumeScalar, 0f, 1f);
            return WithDefaultRenderEndpointVolume(endpointVolume =>
            {
                var context = Guid.Empty;
                var hr = endpointVolume.SetMasterVolumeLevelScalar(clamped, ref context);
                if (hr == 0 && clamped > 0.005f &&
                    endpointVolume.GetMute(out var isMuted) == 0 &&
                    isMuted)
                {
                    _ = endpointVolume.SetMute(false, ref context);
                }

                return hr == 0;
            });
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("设置系统主音量失败", ex);
            return false;
        }
    }

    public static bool TrySetMasterMute(bool isMuted)
    {
        try
        {
            return WithDefaultRenderEndpointVolume(endpointVolume =>
            {
                var context = Guid.Empty;
                return endpointVolume.SetMute(isMuted, ref context) == 0;
            });
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("设置系统主静音失败", ex);
            return false;
        }
    }

    public static MasterVolumeState? TryAdjustMasterVolume(int deltaPercentage)
    {
        try
        {
            return WithDefaultRenderEndpointVolume(endpointVolume =>
            {
                if (endpointVolume.GetMasterVolumeLevelScalar(out var currentScalar) != 0)
                    return (MasterVolumeState?)null;

                var currentPercentage = Math.Clamp((int)Math.Round(currentScalar * 100), 0, 100);
                var nextPercentage = Math.Clamp(currentPercentage + deltaPercentage, 0, 100);
                var context = Guid.Empty;
                if (endpointVolume.SetMasterVolumeLevelScalar(nextPercentage / 100f, ref context) != 0)
                    return null;

                var isMuted = endpointVolume.GetMute(out var muted) == 0 && muted;
                if (nextPercentage > 0 && isMuted && endpointVolume.SetMute(false, ref context) == 0)
                    isMuted = false;

                return CreateState(nextPercentage / 100f, isMuted);
            });
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("调整系统主音量失败", ex);
            return null;
        }
    }

    public static MasterVolumeState? TryToggleMasterMute()
    {
        try
        {
            return WithDefaultRenderEndpointVolume(endpointVolume =>
            {
                if (endpointVolume.GetMute(out var currentMuted) != 0)
                    return (MasterVolumeState?)null;

                var nextMuted = !currentMuted;
                var context = Guid.Empty;
                if (endpointVolume.SetMute(nextMuted, ref context) != 0)
                    return null;

                var scalar = endpointVolume.GetMasterVolumeLevelScalar(out var level) == 0 ? level : 0f;
                return CreateState(scalar, nextMuted);
            });
        }
        catch (Exception ex)
        {
            RuntimeLog.WriteException("切换系统主静音失败", ex);
            return null;
        }
    }

    public static MasterVolumeState CreateState(float volumeScalar, bool isMuted)
    {
        var percentage = Math.Clamp((int)Math.Round(volumeScalar * 100), 0, 100);

        return new MasterVolumeState(
            percentage,
            isMuted,
            ResolveIconKind(percentage, isMuted));
    }

    private static T WithDefaultRenderEndpointVolume<T>(Func<IAudioEndpointVolume, T> action)
    {
        IMMDeviceEnumerator? enumerator = null;
        IMMDevice? device = null;
        var endpointPtr = IntPtr.Zero;
        IAudioEndpointVolume? endpointVolume = null;

        try
        {
            enumerator = DeviceEnumerator.CreateDeviceEnumerator();

            if (enumerator.GetDefaultAudioEndpoint(EDataFlow.eRender, ERole.eMultimedia, out device) != 0 || device is null)
                return default!;

            var iid = AudioEndpointVolumeInterfaceId;
            if (device.Activate(ref iid, ClsCtxAll, IntPtr.Zero, out endpointPtr) != 0 || endpointPtr == IntPtr.Zero)
                return default!;

            endpointVolume = (IAudioEndpointVolume)Marshal.GetObjectForIUnknown(endpointPtr);
            return action(endpointVolume);
        }
        finally
        {
            DeviceEnumerator.ReleaseComObject(endpointVolume);

            if (endpointPtr != IntPtr.Zero)
                Marshal.Release(endpointPtr);

            DeviceEnumerator.ReleaseComObject(device);
            DeviceEnumerator.ReleaseComObject(enumerator);
        }
    }

    private static TrayVolumeIconKind ResolveIconKind(int percentage, bool isMuted)
    {
        if (isMuted)
            return TrayVolumeIconKind.Muted;

        if (percentage == 0)
            return TrayVolumeIconKind.ZeroBars;

        if (percentage < 34)
            return TrayVolumeIconKind.Low;

        if (percentage < 67)
            return TrayVolumeIconKind.Medium;

        return TrayVolumeIconKind.High;
    }

    [Guid("5CDF2C82-841E-4546-9722-0CF74078229A")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IAudioEndpointVolume
    {
        [PreserveSig]
        int RegisterControlChangeNotify(IntPtr pNotify);

        [PreserveSig]
        int UnregisterControlChangeNotify(IntPtr pNotify);

        [PreserveSig]
        int GetChannelCount(out uint pnChannelCount);

        [PreserveSig]
        int SetMasterVolumeLevel(float fLevelDB, ref Guid pguidEventContext);

        [PreserveSig]
        int SetMasterVolumeLevelScalar(float fLevel, ref Guid pguidEventContext);

        [PreserveSig]
        int GetMasterVolumeLevel(out float pfLevelDB);

        [PreserveSig]
        int GetMasterVolumeLevelScalar(out float pfLevel);

        [PreserveSig]
        int SetChannelVolumeLevel(uint nChannel, float fLevelDB, ref Guid pguidEventContext);

        [PreserveSig]
        int SetChannelVolumeLevelScalar(uint nChannel, float fLevel, ref Guid pguidEventContext);

        [PreserveSig]
        int GetChannelVolumeLevel(uint nChannel, out float pfLevelDB);

        [PreserveSig]
        int GetChannelVolumeLevelScalar(uint nChannel, out float pfLevel);

        [PreserveSig]
        int SetMute([MarshalAs(UnmanagedType.Bool)] bool bMute, ref Guid pguidEventContext);

        [PreserveSig]
        int GetMute([MarshalAs(UnmanagedType.Bool)] out bool pbMute);
    }
}
