// <copyright file="FormatCatalog.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.Chooser
{
    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.Linq;

    using FileConverter.ConversionJobs;

    public enum TargetKind
    {
        Convert,
        Resize,
        MergePdf,
        PdfToWord,
    }

    public class ConversionTarget
    {
        public ConversionTarget(string id, string group, string label, TargetKind kind, OutputType outputType, params string[] sameExtensions)
        {
            this.Id = id;
            this.Group = group;
            this.Label = label;
            this.Kind = kind;
            this.OutputType = outputType;
            this.SameExtensions = sameExtensions ?? new string[0];
        }

        public string Id { get; }

        public string Group { get; }

        public string Label { get; }

        public TargetKind Kind { get; }

        public OutputType OutputType { get; }

        public string[] SameExtensions { get; }

        public string ResizeTemplateSuffix { get; set; }

        public string ResizeScale { get; set; }

        public string ResizeMaximumSize { get; set; }
    }

    public class TargetAvailability
    {
        public TargetAvailability(bool available, string reason)
        {
            this.Available = available;
            this.Reason = reason;
        }

        public bool Available { get; }

        public string Reason { get; }
    }

    /// <summary>
    /// Şak Çevirici: dönüştürme penceresindeki tüm hedef biçimler ve seçili dosyalar için uygunluk kuralları.
    /// </summary>
    public static class FormatCatalog
    {
        public const string GroupImage = "Görsel";
        public const string GroupDocument = "Belge / PDF";
        public const string GroupVideo = "Video";
        public const string GroupAudio = "Ses";
        public const string GroupTools = "Araçlar";

        public static readonly string[] Groups = { GroupImage, GroupDocument, GroupVideo, GroupAudio, GroupTools };

        private static readonly HashSet<OutputType> ImageOutputs = new HashSet<OutputType>
        {
            OutputType.Jpg, OutputType.Png, OutputType.Webp, OutputType.Bmp, OutputType.Tiff, OutputType.Ico, OutputType.Avif, OutputType.Gif,
        };

        // PDF ve Office girişinden sayfa sayfa görsel çıkarılabilecek biçimler.
        private static readonly HashSet<OutputType> PageImageOutputs = new HashSet<OutputType>
        {
            OutputType.Jpg, OutputType.Png, OutputType.Webp, OutputType.Bmp, OutputType.Tiff,
        };

        public static readonly IReadOnlyList<ConversionTarget> Targets = new List<ConversionTarget>
        {
            new ConversionTarget("jpg", GroupImage, "JPG", TargetKind.Convert, OutputType.Jpg, "jpg", "jpeg", "jfif"),
            new ConversionTarget("png", GroupImage, "PNG", TargetKind.Convert, OutputType.Png, "png"),
            new ConversionTarget("webp", GroupImage, "WEBP", TargetKind.Convert, OutputType.Webp, "webp"),
            new ConversionTarget("bmp", GroupImage, "BMP", TargetKind.Convert, OutputType.Bmp, "bmp"),
            new ConversionTarget("tiff", GroupImage, "TIFF", TargetKind.Convert, OutputType.Tiff, "tif", "tiff"),
            new ConversionTarget("ico", GroupImage, "ICO (simge)", TargetKind.Convert, OutputType.Ico, "ico"),
            new ConversionTarget("avif", GroupImage, "AVIF", TargetKind.Convert, OutputType.Avif, "avif"),
            new ConversionTarget("gif", GroupImage, "GIF", TargetKind.Convert, OutputType.Gif, "gif"),

            new ConversionTarget("pdf", GroupDocument, "PDF", TargetKind.Convert, OutputType.Pdf, "pdf"),
            new ConversionTarget("docx", GroupDocument, "Word (DOCX)", TargetKind.PdfToWord, OutputType.Pdf, "docx"),

            new ConversionTarget("mp4", GroupVideo, "MP4", TargetKind.Convert, OutputType.Mp4, "mp4"),
            new ConversionTarget("mkv", GroupVideo, "MKV", TargetKind.Convert, OutputType.Mkv, "mkv"),
            new ConversionTarget("webm", GroupVideo, "WEBM", TargetKind.Convert, OutputType.Webm, "webm"),
            new ConversionTarget("avi", GroupVideo, "AVI", TargetKind.Convert, OutputType.Avi, "avi"),
            new ConversionTarget("ogv", GroupVideo, "OGV", TargetKind.Convert, OutputType.Ogv, "ogv"),

            new ConversionTarget("mp3", GroupAudio, "MP3", TargetKind.Convert, OutputType.Mp3, "mp3"),
            new ConversionTarget("aac", GroupAudio, "AAC", TargetKind.Convert, OutputType.Aac, "aac"),
            new ConversionTarget("flac", GroupAudio, "FLAC", TargetKind.Convert, OutputType.Flac, "flac"),
            new ConversionTarget("wav", GroupAudio, "WAV", TargetKind.Convert, OutputType.Wav, "wav"),
            new ConversionTarget("ogg", GroupAudio, "OGG", TargetKind.Convert, OutputType.Ogg, "ogg"),

            new ConversionTarget("merge-pdf", GroupTools, "PDF birleştir (tek PDF)", TargetKind.MergePdf, OutputType.Pdf),
            new ConversionTarget("resize-50", GroupTools, "%50 küçült (JPG)", TargetKind.Resize, OutputType.Jpg) { ResizeScale = "0.5", ResizeTemplateSuffix = "-%50" },
            new ConversionTarget("resize-1920", GroupTools, "En fazla 1920 px (JPG)", TargetKind.Resize, OutputType.Jpg) { ResizeMaximumSize = "1920", ResizeTemplateSuffix = "-1920px" },
            new ConversionTarget("resize-1280", GroupTools, "En fazla 1280 px (JPG)", TargetKind.Resize, OutputType.Jpg) { ResizeMaximumSize = "1280", ResizeTemplateSuffix = "-1280px" },
        };

        public static ConversionTarget Find(string id)
        {
            return Targets.FirstOrDefault(target => string.Equals(target.Id, id, StringComparison.OrdinalIgnoreCase));
        }

        public static string GetExtension(string path)
        {
            return (Path.GetExtension(path) ?? string.Empty).TrimStart('.').ToLowerInvariant();
        }

        private static bool IsMergeable(string extension)
        {
            return extension == "pdf" || Helpers.GetExtensionCategory(extension) == Helpers.InputCategoryNames.Image || extension == "gif";
        }

        public static TargetAvailability Evaluate(ConversionTarget target, IList<string> files)
        {
            if (files == null || files.Count == 0)
            {
                return new TargetAvailability(false, "Önce dosya seçin");
            }

            List<string> extensions = files.Select(GetExtension).Distinct().ToList();

            switch (target.Kind)
            {
                case TargetKind.PdfToWord:
                    return extensions.All(e => e == "pdf")
                        ? new TargetAvailability(true, OfficeAutomation.IsMicrosoftOfficeAvailable(ConversionJob_Office.ApplicationName.Word)
                            ? "Word 2013 ve sonrası düzeni korur; eski Word'de yalnızca metin aktarılır"
                            : "Word kurulu değil: yalnızca metin aktarılır")
                        : new TargetAvailability(false, "Sadece PDF dosyaları Word'e çevrilebilir");

                case TargetKind.MergePdf:
                    if (files.Count < 2)
                    {
                        return new TargetAvailability(false, "Birleştirmek için en az 2 PDF veya görsel seçin");
                    }

                    return extensions.All(IsMergeable)
                        ? new TargetAvailability(true, "Dosya adına göre sıralanıp tek PDF yapılır")
                        : new TargetAvailability(false, "Sadece PDF ve görseller birleştirilebilir");

                case TargetKind.Resize:
                    return extensions.All(e => Helpers.GetExtensionCategory(e) == Helpers.InputCategoryNames.Image)
                        ? new TargetAvailability(true, "JPG olarak, orijinalin yanına kaydedilir")
                        : new TargetAvailability(false, "Sadece görseller yeniden boyutlandırılabilir");
            }

            if (extensions.All(e => target.SameExtensions.Contains(e)))
            {
                return new TargetAvailability(false, $"Dosya zaten {target.Label}");
            }

            foreach (string extension in extensions)
            {
                TargetAvailability availability = EvaluateSingle(target, extension);
                if (!availability.Available)
                {
                    return availability;
                }
            }

            return new TargetAvailability(true, "Çevirmek için tıklayın");
        }

        private static TargetAvailability EvaluateSingle(ConversionTarget target, string extension)
        {
            string upper = extension.ToUpperInvariant();
            if (target.SameExtensions.Contains(extension))
            {
                // Karışık seçimde aynı biçimdeki dosyalar da yeniden kaydedilir.
                return new TargetAvailability(true, null);
            }

            string category = Helpers.GetExtensionCategory(extension);
            if (category == Helpers.InputCategoryNames.Misc || !Helpers.CompatibleInputExtensions.Contains(extension))
            {
                return new TargetAvailability(false, $"{(string.IsNullOrEmpty(upper) ? "Bu" : upper)} dosya türü desteklenmiyor");
            }

            ConversionJob_Office.ApplicationName office = Helpers.GetOfficeApplicationCompatibleWithExtension(extension);
            if (office != ConversionJob_Office.ApplicationName.None)
            {
                if (target.OutputType != OutputType.Pdf && !PageImageOutputs.Contains(target.OutputType))
                {
                    return new TargetAvailability(false, $"{upper} belgesi {target.Label} biçimine çevrilemez");
                }

                if (!OfficeAutomation.CanConvert(office))
                {
                    return new TargetAvailability(false, OfficeAutomation.GetUnavailableReason(office));
                }

                return new TargetAvailability(true, null);
            }

            if (extension == "pdf" && ImageOutputs.Contains(target.OutputType) && !PageImageOutputs.Contains(target.OutputType))
            {
                return new TargetAvailability(false, $"PDF, {target.Label} biçimine çevrilemez");
            }

            if (!Helpers.IsOutputTypeCompatibleWithCategory(target.OutputType, category))
            {
                return new TargetAvailability(false, $"{upper} dosyası {target.Label} biçimine çevrilemez");
            }

            return new TargetAvailability(true, null);
        }

        /// <summary>Seçilen hedef için dönüştürme işlerini oluşturur.</summary>
        public static List<ConversionJob> CreateJobs(ConversionTarget target, IList<string> files)
        {
            List<ConversionJob> jobs = new List<ConversionJob>();
            switch (target.Kind)
            {
                case TargetKind.MergePdf:
                    jobs.Add(new ConversionJob_PdfMerge(new ConversionPreset("PDF birleştir", OutputType.Pdf, "pdf"), files));
                    return jobs;

                case TargetKind.PdfToWord:
                    foreach (string file in files)
                    {
                        jobs.Add(new ConversionJob_PdfToWord(new ConversionPreset("PDF'ten Word'e", OutputType.Pdf, "pdf"), file));
                    }

                    return jobs;
            }

            foreach (string file in files)
            {
                ConversionPreset preset = new ConversionPreset(target.Label, target.OutputType, GetExtension(file));
                if (target.OutputType == OutputType.Webp)
                {
                    preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageQuality, "80");
                }
                else if (target.OutputType == OutputType.Avif)
                {
                    preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageQuality, "60");
                }
                if (target.Kind == TargetKind.Resize)
                {
                    preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageQuality, "85");
                    if (target.ResizeScale != null)
                    {
                        preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageScale, target.ResizeScale);
                    }

                    if (target.ResizeMaximumSize != null)
                    {
                        preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageMaximumSize, target.ResizeMaximumSize);
                    }

                    preset.OutputFileNameTemplate = "(p)(f)" + target.ResizeTemplateSuffix;
                }

                jobs.Add(ConversionJobFactory.Create(preset, file));
            }

            return jobs;
        }
    }
}
