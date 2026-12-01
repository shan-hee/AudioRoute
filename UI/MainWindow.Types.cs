namespace AudioRoute;

internal enum TrayDockEdge
{
    Bottom,
    Left,
    Right,
    Top
}

internal sealed record PendingRoutedSessionStateRestore(
    string SessionKey,
    EDataFlow Flow,
    string DeviceId,
    float Volume,
    bool IsMuted);
