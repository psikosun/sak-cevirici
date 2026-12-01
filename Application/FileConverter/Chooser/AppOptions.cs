// <copyright file="AppOptions.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.Chooser
{
    using System;
    using System.IO;

    using CommunityToolkit.Mvvm.DependencyInjection;

    using FileConverter.Services;

    /// <summary>Şak Çevirici ana penceresinin kullandığı kayıtlı ayarlar.</summary>
    public static class AppOptions
    {
        public static Settings Current
        {
            get
            {
                try
                {
                    return Ioc.Default.GetRequiredService<ISettingsService>()?.Settings;
                }
                catch (Exception)
                {
                    return null;
                }
            }
        }

        public static int ImageQuality
        {
            get
            {
                Settings settings = Current;
                int quality = settings == null ? 80 : settings.ImageQuality;
                return Math.Max(1, Math.Min(100, quality == 0 ? 80 : quality));
            }
        }

        /// <summary>Ayarlanmış bir çıktı klasörü varsa onu, yoksa null (kaynağın yanı kullanılacak) döndürür.</summary>
        public static string CustomOutputFolder
        {
            get
            {
                Settings settings = Current;
                if (settings == null || string.IsNullOrWhiteSpace(settings.OutputFolder))
                {
                    return null;
                }

                return Directory.Exists(settings.OutputFolder) ? settings.OutputFolder : null;
            }
        }

        public static bool OpenFolderAfterConversion => Current?.OpenFolderAfterConversion == true;

        public static void Save()
        {
            try
            {
                Ioc.Default.GetRequiredService<ISettingsService>()?.SaveSettings();
            }
            catch (Exception exception)
            {
                Diagnostics.Debug.Log($"Ayarlar kaydedilemedi: {exception.Message}");
            }
        }
    }
}
