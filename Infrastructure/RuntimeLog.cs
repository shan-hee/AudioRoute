using System;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;

namespace AudioRoute;

internal static class RuntimeLog
{
    private const int ArchivedLogRetentionCount = 10;
    private const long MaxCurrentLogLength = 5 * 1024 * 1024;
    private const int MaxQueuedEntries = 2048;
    private const string ArchivedLogSearchPattern = "AudioRoute-*.log";
    private static readonly object FileSyncRoot = new();
    private static readonly ConcurrentQueue<string> PendingLines = new();
    private static readonly AutoResetEvent WriteSignal = new(false);
    private static readonly ManualResetEventSlim IdleEvent = new(true);
    private static readonly string LogDirectory = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "AudioRoute",
        "Logs");
    private static readonly string LogPath = Path.Combine(LogDirectory, "AudioRoute.log");
    private static int queuedCount;
    private static int writesSinceRotationCheck;
    private static bool directoryEnsured;
    private static int writerStarted;

    public static string PathOnDisk => LogPath;

    public static void BeginSession()
    {
        EnsureWriterStarted();

        try
        {
            lock (FileSyncRoot)
            {
                Directory.CreateDirectory(LogDirectory);
                directoryEnsured = true;
                RotateOversizedLogCore();
                DeleteExpiredArchivesCore();
                DeleteLegacyTempLogsCore();
            }
        }
        catch
        {
        }

        Write("========== 新运行会话 ==========");
    }

    public static void Write(string message)
    {
        EnsureWriterStarted();

        if (Interlocked.Increment(ref queuedCount) > MaxQueuedEntries)
        {
            Interlocked.Decrement(ref queuedCount);
            return;
        }

        var line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} [T{Environment.CurrentManagedThreadId}] {message}";
        IdleEvent.Reset();
        PendingLines.Enqueue(line);
        WriteSignal.Set();
    }

    public static void WriteException(string operation, Exception exception)
    {
        Write($"{operation}: {exception}");
    }

    public static void Flush(int timeoutMilliseconds = 500)
    {
        if (Volatile.Read(ref writerStarted) == 0)
            return;

        WriteSignal.Set();
        _ = IdleEvent.Wait(timeoutMilliseconds);
    }

    public static bool TryOpenCurrentLog(out string? errorMessage)
    {
        try
        {
            Flush();

            lock (FileSyncRoot)
            {
                Directory.CreateDirectory(LogDirectory);
                directoryEnsured = true;
                EnsureCurrentLogExistsCore();
            }

            _ = Process.Start(new ProcessStartInfo
            {
                FileName = LogPath,
                UseShellExecute = true
            });

            errorMessage = null;
            return true;
        }
        catch (Exception ex)
        {
            errorMessage = ex.Message;
            return false;
        }
    }

    private static void EnsureWriterStarted()
    {
        if (Interlocked.CompareExchange(ref writerStarted, 1, 0) != 0)
            return;

        var writerThread = new Thread(RunWriterLoop)
        {
            IsBackground = true,
            Name = "AudioRoute.LogWriter",
            Priority = ThreadPriority.BelowNormal
        };
        writerThread.Start();
    }

    private static void RunWriterLoop()
    {
        var batch = new StringBuilder(4096);

        while (true)
        {
            WriteSignal.WaitOne();

            while (!PendingLines.IsEmpty)
            {
                batch.Clear();
                var batchLines = 0;

                while (batchLines < 128 && PendingLines.TryDequeue(out var line))
                {
                    Interlocked.Decrement(ref queuedCount);
                    batch.AppendLine(line);
                    batchLines++;
                }

                if (batch.Length > 0)
                    WriteBatchToDisk(batch.ToString(), batchLines);
            }

            if (PendingLines.IsEmpty)
                IdleEvent.Set();
        }
    }

    private static void WriteBatchToDisk(string content, int lineCount)
    {
        try
        {
            lock (FileSyncRoot)
            {
                if (!directoryEnsured)
                {
                    Directory.CreateDirectory(LogDirectory);
                    directoryEnsured = true;
                }

                writesSinceRotationCheck += lineCount;
                if (writesSinceRotationCheck >= 250)
                {
                    writesSinceRotationCheck = 0;
                    RotateOversizedLogCore();
                    DeleteExpiredArchivesCore();
                }

                File.AppendAllText(LogPath, content, Encoding.UTF8);
            }
        }
        catch (DirectoryNotFoundException)
        {
            try
            {
                lock (FileSyncRoot)
                {
                    Directory.CreateDirectory(LogDirectory);
                    directoryEnsured = true;
                    File.AppendAllText(LogPath, content, Encoding.UTF8);
                }
            }
            catch
            {
            }
        }
        catch
        {
        }
    }

    private static void EnsureCurrentLogExistsCore()
    {
        if (File.Exists(LogPath))
            return;

        File.WriteAllText(LogPath, string.Empty, Encoding.UTF8);
    }

    private static void RotateOversizedLogCore()
    {
        if (!File.Exists(LogPath))
            return;

        var logFile = new FileInfo(LogPath);
        if (logFile.Length < MaxCurrentLogLength)
            return;

        File.Move(LogPath, CreateArchivePathCore());
    }

    private static string CreateArchivePathCore()
    {
        var timestamp = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff");
        var candidatePath = Path.Combine(LogDirectory, $"AudioRoute-{timestamp}.log");
        var suffix = 1;

        while (File.Exists(candidatePath))
        {
            candidatePath = Path.Combine(LogDirectory, $"AudioRoute-{timestamp}-{suffix}.log");
            suffix++;
        }

        return candidatePath;
    }

    private static void DeleteExpiredArchivesCore()
    {
        var archivedLogs = new DirectoryInfo(LogDirectory)
            .GetFiles(ArchivedLogSearchPattern)
            .OrderByDescending(file => file.LastWriteTimeUtc)
            .Skip(ArchivedLogRetentionCount);

        foreach (var archivedLog in archivedLogs)
        {
            try
            {
                archivedLog.Delete();
            }
            catch
            {
            }
        }
    }

    private static void DeleteLegacyTempLogsCore()
    {
        var tempDirectory = new DirectoryInfo(Path.GetTempPath());
        foreach (var legacyLog in tempDirectory.GetFiles("AudioRoute*.log"))
        {
            try
            {
                legacyLog.Delete();
            }
            catch
            {
            }
        }
    }
}
