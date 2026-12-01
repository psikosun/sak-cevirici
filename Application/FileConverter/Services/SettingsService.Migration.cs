// <copyright file="SettingsService.Migration.cs" company="AAllard">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.Services
{
    using System;
    using FileConverter.ConversionJobs;

    public partial class SettingsService
    {
        // Şak Çevirici: İngilizce ön ayar adlarının Türkçe karşılıkları (ayar sürümü 5).
        private static readonly System.Collections.Generic.Dictionary<string, string> TurkishPresetNames = new System.Collections.Generic.Dictionary<string, string>
        {
            { "To Mkv", "MKV'ye çevir" },
            { "To Mp4", "MP4'e çevir" },
            { "To Mp4 (low quality)", "MP4'e çevir (düşük kalite)" },
            { "To Webm", "WEBM'e çevir" },
            { "To Ogv", "OGV'ye çevir" },
            { "To Avi", "AVI'ye çevir" },
            { "To Gif", "GIF'e çevir" },
            { "To Gif (low quality)", "GIF'e çevir (düşük kalite)" },
            { "To Ogg", "OGG'ye çevir" },
            { "To Flac", "FLAC'a çevir" },
            { "To Wav", "WAV'a çevir" },
            { "To Mp3", "MP3'e çevir" },
            { "To Aac", "AAC'ye çevir" },
            { "Extract DVD to Mp4", "DVD'den MP4'e aktar" },
            { "Extract DVD to Mkv", "DVD'den MKV'ye aktar" },
            { "Extract DVD to Flac", "DVD'den FLAC'a aktar" },
            { "Extract DVD to Ogg", "DVD'den OGG'ye aktar" },
            { "Extract DVD to Mp3", "DVD'den MP3'e aktar" },
            { "Extract CDA to Flac", "CD'den FLAC'a aktar" },
            { "Extract CDA to Ogg", "CD'den OGG'ye aktar" },
            { "Extract CDA to Mp3", "CD'den MP3'e aktar" },
            { "To Png", "PNG'ye çevir" },
            { "To Png (paged)", "PNG'ye çevir (sayfa sayfa)" },
            { "To Webp", "WEBP'ye çevir" },
            { "To Avif", "AVIF'e çevir" },
            { "To Jpg", "JPG'ye çevir" },
            { "To Ico", "ICO'ya çevir" },
            { "To Pdf", "PDF'e çevir" },
            { "Scale 75%/To Mkv", "%75 küçült/MKV'ye çevir" },
            { "Scale 75%/To Mp4", "%75 küçült/MP4'e çevir" },
            { "Scale 75%/To Webm", "%75 küçült/WEBM'e çevir" },
            { "Scale 75%/To Ogv", "%75 küçült/OGV'ye çevir" },
            { "Scale 75%/To Avi", "%75 küçült/AVI'ye çevir" },
            { "Scale 75%/To Png", "%75 küçült/PNG'ye çevir" },
            { "Scale 75%/To Webp", "%75 küçült/WEBP'ye çevir" },
            { "Scale 75%/To Jpg", "%75 küçült/JPG'ye çevir" },
            { "Scale 25%/To Mkv", "%25 küçült/MKV'ye çevir" },
            { "Scale 25%/To Mp4", "%25 küçült/MP4'e çevir" },
            { "Scale 25%/To Webm", "%25 küçült/WEBM'e çevir" },
            { "Scale 25%/To Ogv", "%25 küçült/OGV'ye çevir" },
            { "Scale 25%/To Avi", "%25 küçült/AVI'ye çevir" },
            { "Scale 25%/To Png", "%25 küçült/PNG'ye çevir" },
            { "Scale 25%/To Webp", "%25 küçült/WEBP'ye çevir" },
            { "Scale 25%/To Jpg", "%25 küçült/JPG'ye çevir" },
            { "Scale 720p/To Mkv", "720p'ye küçült/MKV'ye çevir" },
            { "Scale 720p/To Mp4", "720p'ye küçült/MP4'e çevir" },
            { "Scale 720p/To Webm", "720p'ye küçült/WEBM'e çevir" },
            { "Scale 720p/To Ogv", "720p'ye küçült/OGV'ye çevir" },
            { "Scale 720p/To Avi", "720p'ye küçült/AVI'ye çevir" },
            { "Scale 1080p/To Mkv", "1080p'ye küçült/MKV'ye çevir" },
            { "Scale 1080p/To Mp4", "1080p'ye küçült/MP4'e çevir" },
            { "Scale 1080p/To Webm", "1080p'ye küçült/WEBM'e çevir" },
            { "Scale 1080p/To Ogv", "1080p'ye küçült/OGV'ye çevir" },
            { "Scale 1080p/To Avi", "1080p'ye küçült/AVI'ye çevir" },
            { "Rotate left/To Mkv", "Sola döndür/MKV'ye çevir" },
            { "Rotate left/To Mp4", "Sola döndür/MP4'e çevir" },
            { "Rotate left/To Mp4 (low quality)", "Sola döndür/MP4'e çevir (düşük kalite)" },
            { "Rotate left/To Webm", "Sola döndür/WEBM'e çevir" },
            { "Rotate left/To Ogv", "Sola döndür/OGV'ye çevir" },
            { "Rotate left/To Avi", "Sola döndür/AVI'ye çevir" },
            { "Rotate left/To Png", "Sola döndür/PNG'ye çevir" },
            { "Rotate left/To Webp", "Sola döndür/WEBP'ye çevir" },
            { "Rotate left/To Jpg", "Sola döndür/JPG'ye çevir" },
            { "Rotate right/To Mkv", "Sağa döndür/MKV'ye çevir" },
            { "Rotate right/To Mp4", "Sağa döndür/MP4'e çevir" },
            { "Rotate right/To Mp4 (low quality)", "Sağa döndür/MP4'e çevir (düşük kalite)" },
            { "Rotate right/To Webm", "Sağa döndür/WEBM'e çevir" },
            { "Rotate right/To Ogv", "Sağa döndür/OGV'ye çevir" },
            { "Rotate right/To Avi", "Sağa döndür/AVI'ye çevir" },
            { "Rotate right/To Png", "Sağa döndür/PNG'ye çevir" },
            { "Rotate right/To Webp", "Sağa döndür/WEBP'ye çevir" },
            { "Rotate right/To Jpg", "Sağa döndür/JPG'ye çevir" },
            { "Tempo - Pitch/To Mp3 (25% slower)", "Tempo - Ton/MP3'e çevir (%25 yavaş)" },
            { "Tempo - Pitch/To Mp3 (25% faster)", "Tempo - Ton/MP3'e çevir (%25 hızlı)" },
            { "Tempo - Pitch/To Mp3 (pitched -1st)", "Tempo - Ton/MP3'e çevir (1 yarım ton pes)" },
            { "Tempo - Pitch/To Mp3 (pitched +1st)", "Tempo - Ton/MP3'e çevir (1 yarım ton tiz)" },
        };

        private void MigrateSettingsToCurrentVersion(Settings settings)
        {
            int settingsVersion = settings.SerializationVersion;

            // Migrate conversion settings.
            if (settings.ConversionPresets != null)
            {
                foreach (ConversionPreset conversionPreset in settings.ConversionPresets)
                {
                    this.MigrateConversionPresetToCurrentVersion(conversionPreset, settingsVersion);
                }
            }
        }

        private void MigrateConversionPresetToCurrentVersion(ConversionPreset preset, int settingsVersion)
        {
            if (settingsVersion <= 2)
            {
                // Migrate video encoding speed.
                string videoEncodingSpeed = preset.GetSettingsValue(ConversionPreset.ConversionSettingKeys.VideoEncodingSpeed);
                if (videoEncodingSpeed != null)
                {
                    VideoEncodingSpeed encodingSpeed;
                    if (!Enum.TryParse(videoEncodingSpeed, out encodingSpeed))
                    {
                        switch (videoEncodingSpeed)
                        {
                            case "Ultra Fast":
                                preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.VideoEncodingSpeed, VideoEncodingSpeed.UltraFast.ToString());
                                break;

                            case "Super Fast":
                                preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.VideoEncodingSpeed, VideoEncodingSpeed.SuperFast.ToString());
                                break;

                            case "Very Fast":
                                preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.VideoEncodingSpeed, VideoEncodingSpeed.VeryFast.ToString());
                                break;

                            case "Very Slow":
                                preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.VideoEncodingSpeed, VideoEncodingSpeed.VerySlow.ToString());
                                break;
                        }
                    }
                }
            }

            if (settingsVersion <= 4)
            {
                if (preset.FullName != null && TurkishPresetNames.TryGetValue(preset.FullName, out string turkishName))
                {
                    preset.FullName = turkishName;
                }
            }

            if (settingsVersion <= 3)
            {
                // Try to fix corrupted settings (GitHub issue #5).
                string scale = preset.GetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageScale);
                if (scale != null)
                {
                    preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageScale, scale.Replace(',', '.'));
                }

                scale = preset.GetSettingsValue(ConversionPreset.ConversionSettingKeys.VideoScale);
                if (scale != null)
                {
                    preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.VideoScale, scale.Replace(',', '.'));
                }
            }
        }
    }
}
