using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace MobileScraperApi.Helper
{
    public static class Logger
    {
        // Configure your log file path here (or load from appsettings.json)
        private static readonly string LogFilePath = Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            "Logs",
            "application_log.txt"
        );

        /// <summary>
        /// Writes a log entry to a local text file, creating folders if necessary.
        /// </summary>
        /// <param name="message">Message to log.</param>
        public static void Log(string message)
        {
            try
            {
                // Ensure the Logs directory exists
                string logDir = Path.GetDirectoryName(LogFilePath);
                if (!Directory.Exists(logDir))
                    Directory.CreateDirectory(logDir);

                // Append message with timestamp and newline
                string logEntry = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} | {message}";
                File.AppendAllText(LogFilePath, logEntry + Environment.NewLine);
            }
            catch (Exception ex)
            {
                // Optionally write to Windows Event Log if file logging fails
                System.Diagnostics.Debug.WriteLine($"Logging failed: {ex.Message}");
            }
        }
    }
}
