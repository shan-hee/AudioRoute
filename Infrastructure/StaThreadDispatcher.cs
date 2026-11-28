using System;
using System.Collections.Concurrent;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace AudioRoute;

internal sealed class StaThreadDispatcher : IDisposable
{
    private const uint QsAllInput = 0x04FF;
    private const uint MwmoAlertable = 0x0002;
    private const uint PmRemove = 0x0001;
    private const uint WaitObject0 = 0x00000000;
    private const uint WaitFailed = 0xFFFFFFFF;
    private const uint InfiniteTimeout = 0xFFFFFFFF;

    private readonly ConcurrentQueue<IWorkItem> workItems = new();
    private readonly AutoResetEvent workSignal = new(false);
    private readonly object enqueueSync = new();
    private readonly Thread thread;
    private volatile bool disposed;
    private int managedThreadId;

    public StaThreadDispatcher(string threadName)
    {
        thread = new Thread(Run)
        {
            IsBackground = true,
            Name = threadName
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
    }

    public Task<T> InvokeAsync<T>(Func<T> work)
    {
        if (disposed)
            throw new ObjectDisposedException(nameof(StaThreadDispatcher));

        if (Environment.CurrentManagedThreadId == managedThreadId)
        {
            try
            {
                return Task.FromResult(work());
            }
            catch (Exception ex)
            {
                return Task.FromException<T>(ex);
            }
        }

        var workItem = new WorkItem<T>(work);
        lock (enqueueSync)
        {
            if (disposed)
                throw new ObjectDisposedException(nameof(StaThreadDispatcher));

            workItems.Enqueue(workItem);
            workSignal.Set();
        }

        return workItem.Task;
    }

    public Task InvokeAsync(Action work)
    {
        return InvokeAsync(() =>
        {
            work();
            return true;
        });
    }

    public T Invoke<T>(Func<T> work)
    {
        return InvokeAsync(work).GetAwaiter().GetResult();
    }

    public void Invoke(Action work)
    {
        Invoke(() =>
        {
            work();
            return true;
        });
    }

    public void Dispose()
    {
        lock (enqueueSync)
        {
            if (disposed)
                return;

            disposed = true;
            workSignal.Set();
        }

        if (Environment.CurrentManagedThreadId != managedThreadId &&
            thread.IsAlive &&
            !thread.Join(TimeSpan.FromSeconds(2)))
        {
            RuntimeLog.Write($"后台线程未在清理时限内退出: name={thread.Name}, managedThreadId={managedThreadId}");
        }

        if (!thread.IsAlive)
            workSignal.Dispose();
    }

    private void Run()
    {
        managedThreadId = Environment.CurrentManagedThreadId;

        // Force Win32 message queue creation so STA COM marshaling works immediately.
        _ = PeekMessage(out _, IntPtr.Zero, 0, 0, 0);

        var handleAddedRef = false;
        var waitHandle = workSignal.SafeWaitHandle;

        try
        {
            waitHandle.DangerousAddRef(ref handleAddedRef);
            var handles = new[] { waitHandle.DangerousGetHandle() };

            while (true)
            {
                DrainWorkItems();
                PumpMessages();

                if (disposed && workItems.IsEmpty)
                    break;

                var waitResult = MsgWaitForMultipleObjectsEx(
                    1,
                    handles,
                    InfiniteTimeout,
                    QsAllInput,
                    MwmoAlertable);

                if (waitResult == WaitObject0 + 1)
                {
                    PumpMessages();
                }
                else if (waitResult == WaitFailed)
                {
                    if (disposed && workItems.IsEmpty)
                        break;

                    Thread.Sleep(5);
                }
            }
        }
        finally
        {
            if (handleAddedRef)
                waitHandle.DangerousRelease();
        }
    }

    private void DrainWorkItems()
    {
        while (workItems.TryDequeue(out var workItem))
        {
            workItem.Execute();
            PumpMessages();
        }
    }

    private static void PumpMessages()
    {
        while (PeekMessage(out var msg, IntPtr.Zero, 0, 0, PmRemove))
        {
            _ = TranslateMessage(ref msg);
            _ = DispatchMessage(ref msg);
        }
    }

    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint MsgWaitForMultipleObjectsEx(
        uint nCount,
        IntPtr[] pHandles,
        uint dwMilliseconds,
        uint dwWakeMask,
        uint dwFlags);

    [DllImport("user32.dll", EntryPoint = "PeekMessageW")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PeekMessage(
        out NativeMsg lpMsg,
        IntPtr hWnd,
        uint wMsgFilterMin,
        uint wMsgFilterMax,
        uint wRemoveMsg);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool TranslateMessage(ref NativeMsg lpMsg);

    [DllImport("user32.dll", EntryPoint = "DispatchMessageW")]
    private static extern IntPtr DispatchMessage(ref NativeMsg lpMsg);

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeMsg
    {
        public IntPtr hwnd;
        public uint message;
        public IntPtr wParam;
        public IntPtr lParam;
        public uint time;
        public int ptX;
        public int ptY;
    }

    private interface IWorkItem
    {
        void Execute();
    }

    private sealed class WorkItem<T> : IWorkItem
    {
        private readonly Func<T> work;
        private readonly TaskCompletionSource<T> completionSource = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public WorkItem(Func<T> work)
        {
            this.work = work;
        }

        public Task<T> Task => completionSource.Task;

        public void Execute()
        {
            try
            {
                completionSource.TrySetResult(work());
            }
            catch (Exception ex)
            {
                completionSource.TrySetException(ex);
            }
        }
    }
}
