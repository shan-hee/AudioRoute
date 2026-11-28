using System;
using System.Runtime.InteropServices;

namespace AudioRoute;

internal sealed class ShellNotifyIconHost : IDisposable
{
    private const uint NimAdd = 0x00000000;
    private const uint NimModify = 0x00000001;
    private const uint NimDelete = 0x00000002;
    private const uint NimSetFocus = 0x00000003;
    private const uint NimSetVersion = 0x00000004;
    private const uint NifMessage = 0x00000001;
    private const uint NifIcon = 0x00000002;
    private const uint NifTip = 0x00000004;
    private const uint NifShowTip = 0x00000080;
    private const uint NotifyIconVersion4 = 4;
    private const uint WmThemeChanged = 0x031A;
    private const uint WmSettingChange = 0x001A;
    private const uint WmDisplayChange = 0x007E;
    private const uint WmDpiChanged = 0x02E0;
    private const uint WmInput = 0x00FF;
    private const uint RidInput = 0x10000003;
    private const uint RimTypeMouse = 0;
    private const uint RidevRemove = 0x00000001;
    private const uint RidevInputSink = 0x00000100;
    private const ushort HidUsagePageGeneric = 0x01;
    private const ushort HidUsageMouse = 0x02;
    private const ushort RiMouseWheel = 0x0400;

    private static readonly uint RawInputHeaderSize = (uint)Marshal.SizeOf<RawInputHeader>();
    private static readonly uint RawInputStructSize = (uint)Marshal.SizeOf<RawInput>();

    private readonly uint iconId;
    private readonly uint callbackMessage;
    private readonly uint taskbarCreatedMessage;
    private bool disposed;
    private IntPtr windowHandle;
    private IntPtr originalWindowProc;
    private WndProcDelegate? windowProcDelegate;
    private bool rawMouseInputRegistered;

    public ShellNotifyIconHost(uint iconId, uint callbackMessage)
    {
        this.iconId = iconId;
        this.callbackMessage = callbackMessage;
        taskbarCreatedMessage = NativeMethods.RegisterWindowMessage("TaskbarCreated");
    }

    public event EventHandler<ShellNotifyIconMessageEventArgs>? MessageReceived;

    public event EventHandler? TaskbarCreated;

    public event EventHandler? EnvironmentChanged;

    public event EventHandler<TrayIconScrolledEventArgs>? Scrolled;

    public bool IsCreated { get; private set; }

    public bool UpdateIcon(IntPtr iconHandle, string toolTip)
    {
        if (disposed || iconHandle == IntPtr.Zero)
            return false;

        if (!EnsureMessageWindow())
            return false;

        var data = CreateNotifyIconData(iconHandle, toolTip);
        if (!IsCreated)
            return TryAddIcon(ref data);

        if (ShellNotifyIcon(NimModify, ref data))
            return true;

        IsCreated = false;
        return TryAddIcon(ref data);
    }

    public void DeleteIcon()
    {
        if (!IsCreated || windowHandle == IntPtr.Zero)
            return;

        var data = CreateNotifyIconData(IntPtr.Zero, string.Empty);
        _ = ShellNotifyIcon(NimDelete, ref data);
        IsCreated = false;
    }

    public bool TryGetIconRect(out ShellNotifyIconRect rect)
    {
        rect = default;
        if (windowHandle == IntPtr.Zero)
            return false;

        var identifier = new NotifyIconIdentifier
        {
            cbSize = (uint)Marshal.SizeOf<NotifyIconIdentifier>(),
            hWnd = windowHandle,
            uID = iconId
        };

        if (ShellNotifyIconGetRect(ref identifier, out var nativeRect) != 0)
            return false;

        rect = new ShellNotifyIconRect(nativeRect.Left, nativeRect.Top, nativeRect.Right, nativeRect.Bottom);
        return true;
    }

    public void SetFocus()
    {
        if (!IsCreated || windowHandle == IntPtr.Zero)
            return;

        var data = new NotifyIconData
        {
            cbSize = (uint)Marshal.SizeOf<NotifyIconData>(),
            hWnd = windowHandle,
            uID = iconId
        };

        _ = ShellNotifyIcon(NimSetFocus, ref data);
    }

    public void Dispose()
    {
        if (disposed)
            return;

        disposed = true;
        DeleteIcon();
        UnregisterRawMouseInput();

        if (windowHandle != IntPtr.Zero && originalWindowProc != IntPtr.Zero)
        {
            _ = NativeMethods.SetWindowProc(windowHandle, originalWindowProc);
            originalWindowProc = IntPtr.Zero;
        }

        if (windowHandle != IntPtr.Zero)
        {
            _ = NativeMethods.DestroyWindow(windowHandle);
            windowHandle = IntPtr.Zero;
        }

        windowProcDelegate = null;
    }

    private bool EnsureMessageWindow()
    {
        if (windowHandle != IntPtr.Zero)
            return true;

        windowHandle = NativeMethods.CreateWindowEx(
            0,
            "Static",
            "AudioRoute.TrayMessageWindow",
            0,
            0,
            0,
            0,
            0,
            IntPtr.Zero,
            IntPtr.Zero,
            IntPtr.Zero,
            IntPtr.Zero);

        if (windowHandle == IntPtr.Zero)
            return false;

        windowProcDelegate = WindowProc;
        var pointer = Marshal.GetFunctionPointerForDelegate(windowProcDelegate);
        originalWindowProc = NativeMethods.SetWindowProc(windowHandle, pointer);
        rawMouseInputRegistered = RegisterRawMouseInput(windowHandle);
        if (!rawMouseInputRegistered)
            RuntimeLog.Write($"注册托盘滚轮原始输入失败: win32={Marshal.GetLastWin32Error()}");

        return true;
    }

    private bool TryAddIcon(ref NotifyIconData data)
    {
        if (TryAddIconCore(ref data))
            return true;

        var firstError = Marshal.GetLastWin32Error();

        _ = ShellNotifyIcon(NimDelete, ref data);
        if (TryAddIconCore(ref data))
            return true;

        var finalError = Marshal.GetLastWin32Error();
        RuntimeLog.Write($"Shell_NotifyIcon(NIM_ADD) 失败: firstError={firstError}, finalError={finalError}, hwnd=0x{windowHandle.ToInt64():X}, hIcon=0x{data.hIcon.ToInt64():X}");
        return false;
    }

    private bool TryAddIconCore(ref NotifyIconData data)
    {
        if (!ShellNotifyIcon(NimAdd, ref data))
            return false;

        data.uVersionOrTimeout = NotifyIconVersion4;
        _ = ShellNotifyIcon(NimSetVersion, ref data);
        IsCreated = true;
        return true;
    }

    private NotifyIconData CreateNotifyIconData(IntPtr iconHandle, string toolTip)
    {
        var flags = NifMessage;

        if (iconHandle != IntPtr.Zero)
            flags |= NifIcon;

        if (!string.IsNullOrWhiteSpace(toolTip))
            flags |= NifTip | NifShowTip;

        return new NotifyIconData
        {
            cbSize = (uint)Marshal.SizeOf<NotifyIconData>(),
            hWnd = windowHandle,
            uID = iconId,
            uFlags = flags,
            uCallbackMessage = callbackMessage,
            hIcon = iconHandle,
            szTip = toolTip,
            szInfo = string.Empty,
            szInfoTitle = string.Empty,
            uVersionOrTimeout = 0
        };
    }

    private IntPtr WindowProc(IntPtr hWnd, uint message, IntPtr wParam, IntPtr lParam)
    {
        if (message == taskbarCreatedMessage)
        {
            IsCreated = false;
            TaskbarCreated?.Invoke(this, EventArgs.Empty);
            return IntPtr.Zero;
        }

        if (message == WmThemeChanged ||
            message == WmSettingChange ||
            message == WmDisplayChange ||
            message == WmDpiChanged)
        {
            EnvironmentChanged?.Invoke(this, EventArgs.Empty);
            return IntPtr.Zero;
        }

        if (message == callbackMessage)
        {
            MessageReceived?.Invoke(this, new ShellNotifyIconMessageEventArgs(NativeMethods.GetLowWord(lParam), wParam));
            return IntPtr.Zero;
        }

        if (message == WmInput &&
            IsCreated &&
            TryGetMouseWheelDelta(lParam, out var wheelDelta) &&
            IsCursorWithinIconBounds())
        {
            Scrolled?.Invoke(this, new TrayIconScrolledEventArgs(wheelDelta));
        }

        return originalWindowProc != IntPtr.Zero
            ? NativeMethods.CallWindowProc(originalWindowProc, hWnd, message, wParam, lParam)
            : NativeMethods.DefWindowProc(hWnd, message, wParam, lParam);
    }

    private bool IsCursorWithinIconBounds()
    {
        if (!NativeMethods.GetCursorPos(out var cursorPosition) || !TryGetIconRect(out var iconRect))
            return false;

        return cursorPosition.X >= iconRect.Left &&
            cursorPosition.X < iconRect.Right &&
            cursorPosition.Y >= iconRect.Top &&
            cursorPosition.Y < iconRect.Bottom;
    }

    private static bool RegisterRawMouseInput(IntPtr targetWindow)
    {
        var devices = new[]
        {
            new RawInputDevice
            {
                UsagePage = HidUsagePageGeneric,
                Usage = HidUsageMouse,
                Flags = RidevInputSink,
                TargetWindow = targetWindow
            }
        };

        return RegisterRawInputDevices(devices, 1, (uint)Marshal.SizeOf<RawInputDevice>());
    }

    private void UnregisterRawMouseInput()
    {
        if (!rawMouseInputRegistered)
            return;

        var devices = new[]
        {
            new RawInputDevice
            {
                UsagePage = HidUsagePageGeneric,
                Usage = HidUsageMouse,
                Flags = RidevRemove,
                TargetWindow = IntPtr.Zero
            }
        };

        _ = RegisterRawInputDevices(devices, 1, (uint)Marshal.SizeOf<RawInputDevice>());
        rawMouseInputRegistered = false;
    }

    private static bool TryGetMouseWheelDelta(IntPtr rawInputHandle, out int wheelDelta)
    {
        wheelDelta = 0;
        var size = RawInputStructSize;
        var bytesRead = GetRawInputData(rawInputHandle, RidInput, out var rawInput, ref size, RawInputHeaderSize);
        if (bytesRead == unchecked((uint)-1) || bytesRead < RawInputStructSize)
            return false;

        if (rawInput.Header.Type != RimTypeMouse || (rawInput.Mouse.ButtonFlags & RiMouseWheel) == 0)
            return false;

        wheelDelta = unchecked((short)rawInput.Mouse.ButtonData);
        return wheelDelta != 0;
    }

    [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool Shell_NotifyIcon(uint dwMessage, ref NotifyIconData lpData);

    private static bool ShellNotifyIcon(uint message, ref NotifyIconData data) => Shell_NotifyIcon(message, ref data);

    [DllImport("shell32.dll", EntryPoint = "Shell_NotifyIconGetRect", SetLastError = true)]
    private static extern int ShellNotifyIconGetRect(ref NotifyIconIdentifier identifier, out NativeRect iconLocation);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool RegisterRawInputDevices(
        [In] RawInputDevice[] devices,
        uint deviceCount,
        uint structureSize);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint GetRawInputData(
        IntPtr rawInput,
        uint command,
        out RawInput data,
        ref uint size,
        uint headerSize);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct NotifyIconData
    {
        public uint cbSize;
        public IntPtr hWnd;
        public uint uID;
        public uint uFlags;
        public uint uCallbackMessage;
        public IntPtr hIcon;

        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 128)]
        public string szTip;

        public uint dwState;
        public uint dwStateMask;

        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)]
        public string szInfo;

        public uint uVersionOrTimeout;

        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)]
        public string szInfoTitle;

        public uint dwInfoFlags;
        public Guid guidItem;
        public IntPtr hBalloonIcon;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NotifyIconIdentifier
    {
        public uint cbSize;
        public IntPtr hWnd;
        public uint uID;
        public Guid guidItem;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct RawInputDevice
    {
        public ushort UsagePage;
        public ushort Usage;
        public uint Flags;
        public IntPtr TargetWindow;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct RawInputHeader
    {
        public uint Type;
        public uint Size;
        public IntPtr Device;
        public IntPtr WParam;
    }

    [StructLayout(LayoutKind.Explicit)]
    private struct RawMouse
    {
        [FieldOffset(0)]
        public ushort Flags;

        [FieldOffset(4)]
        public uint Buttons;

        [FieldOffset(4)]
        public ushort ButtonFlags;

        [FieldOffset(6)]
        public ushort ButtonData;

        [FieldOffset(8)]
        public uint RawButtons;

        [FieldOffset(12)]
        public int LastX;

        [FieldOffset(16)]
        public int LastY;

        [FieldOffset(20)]
        public uint ExtraInformation;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct RawInput
    {
        public RawInputHeader Header;
        public RawMouse Mouse;
    }
}

internal sealed class ShellNotifyIconMessageEventArgs : EventArgs
{
    public ShellNotifyIconMessageEventArgs(uint trayMessage, IntPtr invokePointData)
    {
        TrayMessage = trayMessage;
        InvokePointData = invokePointData;
    }

    public uint TrayMessage { get; }

    public IntPtr InvokePointData { get; }
}

internal sealed class TrayIconScrolledEventArgs : EventArgs
{
    public TrayIconScrolledEventArgs(int wheelDelta)
    {
        WheelDelta = wheelDelta;
    }

    public int WheelDelta { get; }
}

internal readonly record struct ShellNotifyIconRect(int Left, int Top, int Right, int Bottom);
