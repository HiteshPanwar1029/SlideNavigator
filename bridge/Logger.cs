using System;
using System.IO;

namespace SlideNavigatorBridge
{
    /// <summary>
    /// Simple file logger. VSTO add-ins don't have a console,
    /// so we log to a file in the user's temp folder.
    /// View logs at: %TEMP%\SlideNavigatorBridge.log
    /// </summary>
    public static class Logger
    {
        private static readonly string LogPath = Path.Combine(
            Path.GetTempPath(),
            "SlideNavigatorBridge.log"
        );

        private static readonly object _lock = new object();

        public static void Log(string message)
        {
            try
            {
                lock (_lock)
                {
                    var line = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}";
                    File.AppendAllText(LogPath, line + Environment.NewLine);
                }
            }
            catch { /* never let logging crash the add-in */ }
        }
    }
}
