// ─────────────────────────────────────────────────────────────────────────────
//  Logger.cs
//  Structured JSON file logger with automatic log rotation.
//
//  LOG LOCATION:
//    %LOCALAPPDATA%\SlideNavigatorBridge\logs\bridge.log
//    (e.g. C:\Users\Alice\AppData\Local\SlideNavigatorBridge\logs\bridge.log)
//
//  ROTATION POLICY:
//    • Maximum file size:  5 MB per file
//    • Maximum kept files: 3  (bridge.log, bridge.1.log, bridge.2.log)
//    • On rotation: bridge.1 → bridge.2, bridge.log → bridge.1, new bridge.log
//
//  LOG FORMAT (one JSON object per line — machine and human readable):
//    {"ts":"2026-03-12T14:22:01.123Z","level":"INFO","pid":12345,"msg":"..."}
//
//  THREAD SAFETY:
//    All writes are protected by a lock.  This logger is called from the
//    message-loop thread AND from STA worker threads, so locking is essential.
//
//  STDOUT CONSTRAINT:
//    This logger NEVER writes to stdout or stderr.  Any output to those streams
//    would corrupt the Native Messaging framing protocol.
// ─────────────────────────────────────────────────────────────────────────────

using System;
using System.IO;
using System.Text.Json;

namespace SlideNavigatorHost;

internal sealed class Logger
{
    // ── Configuration ──────────────────────────────────────────────────────
    private const long   MaxFileSizeBytes = 5 * 1024 * 1024; // 5 MB
    private const int    MaxKeepFiles     = 3;
    private const string FileName         = "bridge.log";

    // ── Log level enumeration ───────────────────────────────────────────────
    public enum Level { DEBUG, INFO, WARNING, ERROR }

    // Minimum level to write — change to Level.DEBUG to see full trace output
    private static readonly Level MinLevel =
#if DEBUG
        Level.DEBUG;
#else
        Level.INFO;
#endif

    // ── State ───────────────────────────────────────────────────────────────
    private readonly string   _logPath;
    private readonly string   _logDir;
    private readonly object   _lock   = new();
    private readonly int      _pid    = Environment.ProcessId;

    // Cached to avoid repeated file-system stat calls
    private long _currentSizeBytes;

    // ── Construction ─────────────────────────────────────────────────────────

    public Logger()
    {
        _logDir  = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "SlideNavigatorBridge", "logs");
        _logPath = Path.Combine(_logDir, FileName);

        try
        {
            Directory.CreateDirectory(_logDir);
            _currentSizeBytes = File.Exists(_logPath)
                ? new FileInfo(_logPath).Length
                : 0;
        }
        catch
        {
            // If we can't create the log directory, all writes will simply no-op.
            _currentSizeBytes = 0;
        }
    }

    // ── Public API ────────────────────────────────────────────────────────────

    public void Debug(string message)   => Write(Level.DEBUG,   message);
    public void Info(string message)    => Write(Level.INFO,    message);
    public void Warning(string message) => Write(Level.WARNING, message);
    public void Error(string message)   => Write(Level.ERROR,   message);

    // ── Core write method ─────────────────────────────────────────────────────

    private void Write(Level level, string message)
    {
        if (level < MinLevel) return;

        // Build the JSON log line
        // We hand-build the JSON instead of using JsonSerializer to avoid
        // any chance of reflective serialisation touching stdout.
        string line = BuildLogLine(level, message);
        if (line is null) return;

        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(line + Environment.NewLine);

        lock (_lock)
        {
            try
            {
                RotateIfNeeded();

                File.AppendAllText(_logPath, line + Environment.NewLine,
                    System.Text.Encoding.UTF8);

                _currentSizeBytes += bytes.Length;
            }
            catch
            {
                // Swallow all logging exceptions — never let a logger crash the host
            }
        }
    }

    // ── Log rotation ──────────────────────────────────────────────────────────

    private void RotateIfNeeded()
    {
        if (_currentSizeBytes < MaxFileSizeBytes) return;

        try
        {
            // Shift existing rotated files:
            //   bridge.2.log  →  deleted  (beyond MaxKeepFiles)
            //   bridge.1.log  →  bridge.2.log
            //   bridge.log    →  bridge.1.log
            for (int i = MaxKeepFiles - 1; i >= 1; i--)
            {
                string older  = Path.Combine(_logDir, $"bridge.{i}.log");
                string newer  = Path.Combine(_logDir, i == MaxKeepFiles - 1
                    ? $"bridge.{MaxKeepFiles - 1}.log"
                    : $"bridge.{i + 1}.log");

                // Build destination name properly
                string dest = Path.Combine(_logDir, $"bridge.{i + 1}.log");

                if (File.Exists(older))
                {
                    if (i == MaxKeepFiles - 1)
                        File.Delete(older);
                    else
                        File.Move(older, dest, overwrite: true);
                }
            }

            // Rotate current log to bridge.1.log
            string rotated = Path.Combine(_logDir, "bridge.1.log");
            if (File.Exists(_logPath))
                File.Move(_logPath, rotated, overwrite: true);

            _currentSizeBytes = 0;
        }
        catch
        {
            // If rotation fails, keep writing to the existing file
        }
    }

    // ── Line builder ──────────────────────────────────────────────────────────

    private string BuildLogLine(Level level, string message)
    {
        // Escape the message for safe JSON embedding
        string escaped = JsonEncodedText.Encode(message).ToString();

        return $"{{\"ts\":\"{DateTime.UtcNow:yyyy-MM-ddTHH:mm:ss.fffZ}\"," +
               $"\"level\":\"{level}\"," +
               $"\"pid\":{_pid}," +
               $"\"msg\":{escaped}}}";
    }

    // ── Log path accessor (for diagnostics / tests) ───────────────────────────

    public string LogPath => _logPath;
}
