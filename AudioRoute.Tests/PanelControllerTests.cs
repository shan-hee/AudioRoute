using Windows.Graphics;
using Xunit;

namespace AudioRoute.Tests;

public sealed class PanelControllerTests
{
    private static readonly RectInt32 WorkArea = new(0, 0, 2560, 1392);

    [Fact]
    public void DetectTrayDockEdge_BottomTaskbar_ReturnsBottom()
    {
        var trayRect = new ShellNotifyIconRect(2300, 1392, 2332, 1440);
        Assert.Equal(TrayDockEdge.Bottom, PanelLayoutCalculator.DetectTrayDockEdge(WorkArea, trayRect));
    }

    [Fact]
    public void DetectTrayDockEdge_TopTaskbar_ReturnsTop()
    {
        var topWorkArea = new RectInt32(0, 48, 2560, 1392);
        var trayRect = new ShellNotifyIconRect(2300, 0, 2332, 48);
        Assert.Equal(TrayDockEdge.Top, PanelLayoutCalculator.DetectTrayDockEdge(topWorkArea, trayRect));
    }

    [Fact]
    public void DetectTrayDockEdge_LeftTaskbar_ReturnsLeft()
    {
        var leftWorkArea = new RectInt32(64, 0, 2496, 1440);
        var trayRect = new ShellNotifyIconRect(0, 1300, 64, 1332);
        Assert.Equal(TrayDockEdge.Left, PanelLayoutCalculator.DetectTrayDockEdge(leftWorkArea, trayRect));
    }

    [Fact]
    public void CalculatePanelPosition_BottomRight_RespectsMargin()
    {
        var trayRect = new ShellNotifyIconRect(2300, 1392, 2332, 1440);
        var position = PanelLayoutCalculator.CalculatePanelPosition(WorkArea, trayRect, panelWidth: 400, panelHeight: 460, margin: 18);

        Assert.Equal(2560 - 400 - 18, position.X);
        Assert.Equal(1392 - 460 - 18, position.Y);
    }
}
