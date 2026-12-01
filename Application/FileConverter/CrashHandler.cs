// <copyright file="CrashHandler.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter
{
    using System;
    using System.IO;
    using System.Text;
    using System.Threading.Tasks;
    using System.Windows;

    /// <summary>
    /// Şak Çevirici: beklenmeyen hataları %LOCALAPPDATA%\SakCevirici\crash-*.log dosyasına yazar ve Türkçe mesaj gösterir.
    /// </summary>
    public static class CrashHandler
    {
        private static bool installed;

        public static string LogFolder => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SakCevirici");

        public static void Install(System.Windows.Application application)
        {
            if (installed)
            {
                return;
            }

            installed = true;

            AppDomain.CurrentDomain.UnhandledException += (sender, args) =>
            {
                Report(args.ExceptionObject as Exception, "Beklenmeyen hata", showDialog: true);
            };

            application.DispatcherUnhandledException += (sender, args) =>
            {
                Report(args.Exception, "Beklenmeyen hata", showDialog: true);
                args.Handled = true;
            };

            TaskScheduler.UnobservedTaskException += (sender, args) =>
            {
                Report(args.Exception, "Arka plan hatası", showDialog: false);
                args.SetObserved();
            };
        }

        public static string Report(Exception exception, string title, bool showDialog = true)
        {
            string logPath = null;
            try
            {
                Directory.CreateDirectory(LogFolder);
                logPath = Path.Combine(LogFolder, $"crash-{DateTime.Now:yyyyMMdd-HHmmss}.log");
                StringBuilder builder = new StringBuilder();
                builder.AppendLine($"Şak Çevirici v{Application.ApplicationVersion} - {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
                builder.AppendLine($"Windows: {Environment.OSVersion}, 64 bit işletim sistemi: {Environment.Is64BitOperatingSystem}, 64 bit işlem: {Environment.Is64BitProcess}");
                builder.AppendLine($"Komut satırı: {Environment.CommandLine}");
                builder.AppendLine(title);
                builder.AppendLine(exception?.ToString() ?? "(ayrıntı yok)");
                File.AppendAllText(logPath, builder.ToString(), Encoding.UTF8);
                Diagnostics.Debug.Log($"{title}: {exception}");
            }
            catch
            {
            }

            if (showDialog && Environment.GetEnvironmentVariable("SAKCEVIRICI_NO_DIALOG") != "1")
            {
                try
                {
                    string message = $"{title}:\n{exception?.Message}\n\nAyrıntılar şu dosyaya kaydedildi:\n{logPath}";
                    System.Windows.Application.Current?.Dispatcher.Invoke(() => MessageBox.Show(message, "Şak Çevirici", MessageBoxButton.OK, MessageBoxImage.Error));
                }
                catch
                {
                }
            }

            return logPath;
        }
    }
}
