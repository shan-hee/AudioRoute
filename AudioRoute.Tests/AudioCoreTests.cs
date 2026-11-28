using Xunit;

namespace AudioRoute.Tests;

public sealed class AudioCoreTests
{
    [Theory]
    [InlineData(0f, false, 0, TrayVolumeIconKind.ZeroBars)]
    [InlineData(0.2f, false, 20, TrayVolumeIconKind.Low)]
    [InlineData(0.5f, false, 50, TrayVolumeIconKind.Medium)]
    [InlineData(0.9f, false, 90, TrayVolumeIconKind.High)]
    [InlineData(0.8f, true, 80, TrayVolumeIconKind.Muted)]
    [InlineData(1.5f, false, 100, TrayVolumeIconKind.High)]
    [InlineData(-0.2f, false, 0, TrayVolumeIconKind.ZeroBars)]
    public void MasterVolumeCreateState_ResolvesPercentageAndIconKind(
        float scalar,
        bool isMuted,
        int expectedPercent,
        TrayVolumeIconKind expectedKind)
    {
        var state = MasterVolumeService.CreateState(scalar, isMuted);

        Assert.Equal(expectedPercent, state.Percentage);
        Assert.Equal(isMuted, state.IsMuted);
        Assert.Equal(expectedKind, state.IconKind);
    }

    [Theory]
    [InlineData("{0.0.0.00000000}.{11111111-2222-3333-4444-555555555555}", EDataFlow.eRender)]
    [InlineData("{0.0.1.00000000}.{aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee}", EDataFlow.eCapture)]
    public void AudioPolicy_PackAndUnpackDeviceId_RoundTrips(string deviceId, EDataFlow flow)
    {
        var packed = AudioPolicyManager.PackDeviceId(deviceId, flow);
        var unpacked = AudioPolicyManager.UnpackDeviceId(packed, flow);

        Assert.Equal(deviceId, unpacked);
    }

    [Fact]
    public void AudioPolicy_UnpackDeviceId_ReturnsRawStringWhenFormatUnrecognized()
    {
        const string raw = "custom-device-id";
        Assert.Equal(raw, AudioPolicyManager.UnpackDeviceId(raw, EDataFlow.eRender));
    }

    [Theory]
    [InlineData("--startup", true)]
    [InlineData("AudioRoute.exe --STARTUP", true)]
    [InlineData("", false)]
    [InlineData(null, false)]
    [InlineData("--other", false)]
    public void StartupManager_IsStartupLaunch_DetectsFlag(string? args, bool expected)
    {
        Assert.Equal(expected, StartupManager.IsStartupLaunch(args));
    }
}
