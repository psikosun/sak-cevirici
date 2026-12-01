// <copyright file="FormatCatalog.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.Chooser
{
    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.Linq;
    using System.Text;

    using FileConverter.ConversionJobs;

    public enum TargetKind
    {
        Convert,
        Resize,
        MergePdf,
        PdfToWord,
        Custom,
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

        /// <summary>Tıklanınca sayfa aralığı sorulur (PDF'ten sayfa seç).</summary>
        public bool NeedsPageRange { get; set; }
    }

    public class TargetAvailability
    {
        public TargetAvailability(bool available, string reason, bool relevant = false)
        {
            this.Available = available;
            this.Reason = reason;
            this.Relevant = available || relevant;
        }

        /// <summary>Kırmızı olsa da bu dosya türü için anlamlı (ör. gereken program kurulu değil, dosya zaten bu biçimde).</summary>
        public bool Relevant { get; }

        public bool Available { get; }

        public string Reason { get; }
    }

    /// <summary>Bir kaynak türünden bir hedefe özel dönüştürme yolu.</summary>
    public class ConversionRoute
    {
        public ConversionRoute(Func<TargetAvailability> check, Func<string, ConversionJob> create)
        {
            this.Check = check;
            this.Create = create;
        }

        public Func<TargetAvailability> Check { get; }

        public Func<string, ConversionJob> Create { get; }
    }

    /// <summary>
    /// Şak Çevirici: dönüştürme penceresindeki tüm hedef biçimler ve seçili dosyalar için uygunluk kuralları.
    /// </summary>
    public static class FormatCatalog
    {
        public const string GroupImage = "Görsel";
        public const string GroupDocument = "Belge / PDF";
        public const string GroupSheet = "Tablo";
        public const string GroupSlides = "Sunum";
        public const string GroupEbook = "E-kitap";
        public const string GroupVideo = "Video";
        public const string GroupAudio = "Ses";
        public const string GroupTools = "Araçlar";

        public static readonly string[] Groups = { GroupImage, GroupDocument, GroupSheet, GroupSlides, GroupEbook, GroupVideo, GroupAudio, GroupTools };

        public static readonly string[] WordExtensions = { "doc", "docx", "docm", "odt", "rtf" };
        public static readonly string[] SheetExtensions = { "xls", "xlsx", "xlsm", "ods", "csv" };
        public static readonly string[] SlideExtensions = { "ppt", "pptx", "pps", "ppsx", "odp" };
        public static readonly string[] TextExtensions = { "txt", "md", "markdown", "html", "htm" };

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
            new ConversionTarget("docx", GroupDocument, "Word (DOCX)", TargetKind.Custom, OutputType.None, "docx"),
            new ConversionTarget("doc", GroupDocument, "Word 97-2003 (DOC)", TargetKind.Custom, OutputType.None, "doc"),
            new ConversionTarget("odt", GroupDocument, "ODT (OpenDocument)", TargetKind.Custom, OutputType.None, "odt"),
            new ConversionTarget("rtf", GroupDocument, "RTF", TargetKind.Custom, OutputType.None, "rtf"),
            new ConversionTarget("txt", GroupDocument, "Düz metin (TXT)", TargetKind.Custom, OutputType.None, "txt"),
            new ConversionTarget("html", GroupDocument, "Web sayfası (HTML)", TargetKind.Custom, OutputType.None, "html", "htm"),

            new ConversionTarget("xlsx", GroupSheet, "Excel (XLSX)", TargetKind.Custom, OutputType.None, "xlsx"),
            new ConversionTarget("xls", GroupSheet, "Excel 97-2003 (XLS)", TargetKind.Custom, OutputType.None, "xls"),
            new ConversionTarget("ods", GroupSheet, "ODS (OpenDocument)", TargetKind.Custom, OutputType.None, "ods"),
            new ConversionTarget("csv", GroupSheet, "CSV", TargetKind.Custom, OutputType.None, "csv"),

            new ConversionTarget("pptx", GroupSlides, "PowerPoint (PPTX)", TargetKind.Custom, OutputType.None, "pptx"),
            new ConversionTarget("ppt", GroupSlides, "PowerPoint 97-2003 (PPT)", TargetKind.Custom, OutputType.None, "ppt"),
            new ConversionTarget("odp", GroupSlides, "ODP (OpenDocument)", TargetKind.Custom, OutputType.None, "odp"),

            new ConversionTarget("epub", GroupEbook, "EPUB", TargetKind.Custom, OutputType.None, "epub"),

            new ConversionTarget("mp4", GroupVideo, "MP4", TargetKind.Convert, OutputType.Mp4, "mp4"),
            new ConversionTarget("mkv", GroupVideo, "MKV", TargetKind.Convert, OutputType.Mkv, "mkv"),
            new ConversionTarget("webm", GroupVideo, "WEBM", TargetKind.Convert, OutputType.Webm, "webm"),
            new ConversionTarget("mov", GroupVideo, "MOV", TargetKind.Custom, OutputType.None, "mov"),
            new ConversionTarget("avi", GroupVideo, "AVI", TargetKind.Convert, OutputType.Avi, "avi"),
            new ConversionTarget("ogv", GroupVideo, "OGV", TargetKind.Convert, OutputType.Ogv, "ogv"),

            new ConversionTarget("mp3", GroupAudio, "MP3", TargetKind.Convert, OutputType.Mp3, "mp3"),
            new ConversionTarget("m4a", GroupAudio, "M4A", TargetKind.Custom, OutputType.None, "m4a"),
            new ConversionTarget("aac", GroupAudio, "AAC", TargetKind.Convert, OutputType.Aac, "aac"),
            new ConversionTarget("opus", GroupAudio, "OPUS", TargetKind.Custom, OutputType.None, "opus"),
            new ConversionTarget("ogg", GroupAudio, "OGG", TargetKind.Convert, OutputType.Ogg, "ogg"),
            new ConversionTarget("flac", GroupAudio, "FLAC", TargetKind.Convert, OutputType.Flac, "flac"),
            new ConversionTarget("wav", GroupAudio, "WAV", TargetKind.Convert, OutputType.Wav, "wav"),

            new ConversionTarget("merge-pdf", GroupTools, "PDF birleştir (tek PDF)", TargetKind.MergePdf, OutputType.Pdf),
            new ConversionTarget("pdf-split", GroupTools, "PDF'i sayfalara ayır", TargetKind.Custom, OutputType.None),
            new ConversionTarget("pdf-extract", GroupTools, "Sayfa seç (yeni PDF)", TargetKind.Custom, OutputType.None) { NeedsPageRange = true },
            new ConversionTarget("pdf-rotate-right", GroupTools, "Sağa döndür 90°", TargetKind.Custom, OutputType.None),
            new ConversionTarget("pdf-rotate-left", GroupTools, "Sola döndür 90°", TargetKind.Custom, OutputType.None),
            new ConversionTarget("pdf-compress", GroupTools, "PDF sıkıştır (küçült)", TargetKind.Custom, OutputType.None),
            new ConversionTarget("pdf-a", GroupTools, "PDF/A (arşiv)", TargetKind.Custom, OutputType.None),
            new ConversionTarget("zip-create", GroupTools, "ZIP'e sıkıştır", TargetKind.Custom, OutputType.None),
            new ConversionTarget("zip-extract", GroupTools, "ZIP'i aç", TargetKind.Custom, OutputType.None),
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

        private static bool In(string extension, params string[] set)
        {
            return set.Contains(extension);
        }

        private static bool IsVideo(string extension) => Helpers.GetExtensionCategory(extension) == Helpers.InputCategoryNames.Video;

        private static bool IsAudio(string extension) => Helpers.GetExtensionCategory(extension) == Helpers.InputCategoryNames.Audio;

        private static TargetAvailability Yes(string reason = null) => new TargetAvailability(true, reason);

        private static TargetAvailability No(string reason) => new TargetAvailability(false, reason);

        private static TargetAvailability Missing(string reason) => new TargetAvailability(false, reason, true);

        // ------------------------------------------------------------------ çıktı yolları

        private static Func<string, string[]> OutputBeside(string extension, string suffix = "")
        {
            return input =>
            {
                string folder = Path.GetDirectoryName(input);
                string name = Path.GetFileNameWithoutExtension(input) + suffix + "." + extension;
                return new[] { PathHelpers.GenerateUniquePath(Path.Combine(folder, name)) };
            };
        }

        private static string UniqueFolder(string folder)
        {
            string candidate = folder;
            for (int counter = 2; Directory.Exists(candidate) || File.Exists(candidate); counter++)
            {
                candidate = $"{folder} ({counter})";
            }

            return candidate;
        }

        // ------------------------------------------------------------------ yollar (kaynak türü -> hedef)

        private static ConversionRoute Custom(string label, Func<string, string[]> outputs, Action<ConversionJob_Custom, string> work)
        {
            return new ConversionRoute(() => Yes(), file => new ConversionJob_Custom(label, file, outputs, job => work(job, file)));
        }

        private static ConversionRoute Custom(string label, Func<TargetAvailability> check, Func<string, string[]> outputs, Action<ConversionJob_Custom, string> work)
        {
            return new ConversionRoute(check, file => new ConversionJob_Custom(label, file, outputs, job => work(job, file)));
        }

        /// <summary>Microsoft Office (yoksa LibreOffice) ile "farklı kaydet".</summary>
        private static ConversionRoute OfficeSave(ConversionJob_Office.ApplicationName application, string targetExtension, string sourceExtension)
        {
            Func<TargetAvailability> check = () =>
            {
                if (!OfficeAutomation.MicrosoftOfficeSupports(application, targetExtension))
                {
                    return OfficeAutomation.IsLibreOfficeAvailable
                        ? Yes("LibreOffice ile")
                        : Missing($"{targetExtension.ToUpperInvariant()} için LibreOffice gerekir");
                }

                return OfficeAutomation.CanConvert(application)
                    ? Yes(OfficeAutomation.IsMicrosoftOfficeAvailable(application) ? OfficeAutomation.GetDisplayName(application) + " ile" : "LibreOffice ile")
                    : Missing(OfficeAutomation.GetUnavailableReason(application));
            };

            return Custom(targetExtension.ToUpperInvariant(), check, OutputBeside(targetExtension), (job, file) =>
            {
                string folder = null;
                try
                {
                    string input = file;
                    if (In(sourceExtension, "txt", "md", "markdown", "epub"))
                    {
                        // Office'e HTML olarak verilir (kodlama ve biçim korunur).
                        folder = ExtraTools.NewTempFolder();
                        input = ExtraTools.WriteTempHtmlBeside(file, ExtraTools.LoadAsHtml(file), folder);
                    }

                    OfficeAutomation.ConvertToFormat(application, input, job.OutputFilePath, targetExtension, state => job.Report(state, -1));
                }
                finally
                {
                    if (folder != null)
                    {
                        ExtraTools.TryDeleteFolder(folder);
                    }
                }
            });
        }

        private static ConversionRoute OfficeViaHtml(ConversionJob_Office.ApplicationName source, ConversionJob_Office.ApplicationName destination, string targetExtension, string reason)
        {
            return Custom(targetExtension.ToUpperInvariant(),
                () => OfficeAutomation.CanCrossConvert(source, destination)
                    ? Yes(reason)
                    : Missing(OfficeAutomation.GetCrossUnavailableReason(source, destination)),
                OutputBeside(targetExtension),
                (job, file) => OfficeAutomation.ConvertViaHtml(source, destination, file, job.OutputFilePath, targetExtension, state => job.Report(state, -1)));
        }

        private static ConversionRoute OfficeSlidesToWord(string targetExtension)
        {
            Func<TargetAvailability> check = () =>
            {
                if (!OfficeAutomation.CanConvert(ConversionJob_Office.ApplicationName.PowerPoint))
                {
                    return Missing(OfficeAutomation.GetUnavailableReason(ConversionJob_Office.ApplicationName.PowerPoint));
                }

                if (targetExtension != "docx" && !OfficeAutomation.CanConvert(ConversionJob_Office.ApplicationName.Word))
                {
                    return Missing($"{targetExtension.ToUpperInvariant()} için Microsoft Word veya LibreOffice gerekir");
                }

                if (!ExtraTools.IsGhostscriptAvailable)
                {
                    return Missing("Ghostscript bileşeni eksik, yeniden kurun");
                }

                return Yes("Her slayt bir Word sayfası olarak aktarılır");
            };

            return Custom(targetExtension.ToUpperInvariant(), check, OutputBeside(targetExtension), (job, file) =>
            {
                string work = ExtraTools.NewTempFolder();
                try
                {
                    string pdf = Path.Combine(work, "sunum.pdf");
                    job.Report("Sunum PDF'e aktarılıyor", 0.1f);
                    OfficeAutomation.ConvertToFormat(ConversionJob_Office.ApplicationName.PowerPoint, file, pdf, "pdf", state => job.Report(state, 0.2f));
                    job.Report("Slaytlar görsele çevriliyor", 0.5f);
                    string[] pngs = ExtraTools.PdfToPagePngs(pdf, Path.Combine(work, "sayfalar"));
                    string docx = targetExtension == "docx" ? job.OutputFilePath : Path.Combine(work, "sunum.docx");
                    ExtraTools.WriteDocxWithImages(docx, pngs);
                    if (targetExtension != "docx")
                    {
                        job.Report("Word belgesine kaydediliyor", 0.85f);
                        OfficeAutomation.ConvertToFormat(ConversionJob_Office.ApplicationName.Word, docx, job.OutputFilePath, targetExtension, state => job.Report(state, 0.9f));
                    }
                }
                finally
                {
                    ExtraTools.TryDeleteFolder(work);
                }
            });
        }

        /// <summary>Kaynak türe göre ilgili hedefleri (ör. Excel→Word) kendi grubunda gösterir.</summary>
        public static string DisplayGroup(ConversionTarget target, IList<string> files)
        {
            if (files == null || files.Count == 0)
            {
                return target.Group;
            }

            List<string> extensions = files.Select(GetExtension).Distinct().ToList();
            string[] wordTargets = { "docx", "doc", "odt", "rtf" };
            string[] sheetTargets = { "xlsx", "xls", "ods", "csv" };
            if (extensions.All(e => In(e, SheetExtensions)) && wordTargets.Contains(target.Id))
            {
                return GroupSheet;
            }

            if (extensions.All(e => In(e, SlideExtensions)) && wordTargets.Contains(target.Id))
            {
                return GroupSlides;
            }

            if (extensions.All(e => In(e, WordExtensions) || In(e, TextExtensions)) && sheetTargets.Contains(target.Id))
            {
                return GroupDocument;
            }

            return target.Group;
        }

        private static ConversionRoute Ffmpeg(string targetExtension, string arguments)
        {
            return Custom(targetExtension.ToUpperInvariant(), OutputBeside(targetExtension), (job, file) => ExtraTools.Ffmpeg(file, job.OutputFilePath, arguments));
        }

        private static ConversionRoute HtmlToPdf(string sourceExtension)
        {
            Func<TargetAvailability> check = () =>
            {
                if (ExtraTools.IsEdgeAvailable)
                {
                    return Yes("Microsoft Edge ile");
                }

                if (sourceExtension != "epub" && OfficeAutomation.CanConvert(ConversionJob_Office.ApplicationName.Word))
                {
                    return Yes("Word/LibreOffice ile");
                }

                return Missing("Microsoft Edge bulunamadı");
            };

            return Custom("PDF", check, OutputBeside("pdf"), (job, file) =>
            {
                if (!ExtraTools.IsEdgeAvailable)
                {
                    string folder2 = ExtraTools.NewTempFolder();
                    try
                    {
                        string input = In(sourceExtension, "html", "htm") ? file : ExtraTools.WriteTempHtmlBeside(file, ExtraTools.LoadAsHtml(file), folder2);
                        OfficeAutomation.ConvertToFormat(ConversionJob_Office.ApplicationName.Word, input, job.OutputFilePath, "pdf", state => job.Report(state, -1));
                    }
                    finally
                    {
                        ExtraTools.TryDeleteFolder(folder2);
                    }

                    return;
                }

                job.Report("Microsoft Edge ile PDF'e yazdırılıyor", -1);
                if (In(sourceExtension, "html", "htm"))
                {
                    ExtraTools.HtmlFileToPdf(file, job.OutputFilePath);
                    return;
                }

                string folder = ExtraTools.NewTempFolder();
                try
                {
                    ExtraTools.HtmlFileToPdf(ExtraTools.WriteTempHtmlBeside(file, ExtraTools.LoadAsHtml(file), folder), job.OutputFilePath);
                }
                finally
                {
                    ExtraTools.TryDeleteFolder(folder);
                }
            });
        }

        private static ConversionRoute WriteText(string targetExtension, Func<string, string> convert)
        {
            return Custom(targetExtension.ToUpperInvariant(), OutputBeside(targetExtension), (job, file) =>
            {
                File.WriteAllText(job.OutputFilePath, convert(file), new UTF8Encoding(targetExtension == "txt"));
            });
        }

        private static ConversionRoute TextDocx(string sourceExtension)
        {
            // Office/LibreOffice varsa biçimli, yoksa yalnızca metin (Office gerektirmez).
            bool office = OfficeAutomation.CanConvert(ConversionJob_Office.ApplicationName.Word);
            if (sourceExtension != "txt" && office)
            {
                return OfficeSave(ConversionJob_Office.ApplicationName.Word, "docx", sourceExtension);
            }

            return Custom("DOCX", () => Yes(sourceExtension == "txt" ? "Office gerekmez" : "Word/LibreOffice yok: yalnızca metin aktarılır"), OutputBeside("docx"), (job, file) =>
            {
                string text = sourceExtension == "txt" ? ExtraTools.ReadText(file) : ExtraTools.HtmlToText(ExtraTools.LoadAsHtml(file));
                ExtraTools.WriteSimpleDocx(job.OutputFilePath, text.Replace("\r\n", "\n").Split('\n'));
            });
        }

        private static ConversionRoute PdfTool(string label, string suffix, Func<TargetAvailability> check, Action<string, string> run)
        {
            return Custom(label, check, OutputBeside("pdf", suffix), (job, file) => run(file, job.OutputFilePath));
        }

        private static TargetAvailability QpdfCheck() => ExtraTools.IsQpdfAvailable ? Yes() : Missing("qpdf bileşeni eksik, yeniden kurun");

        private static TargetAvailability GsCheck() => ExtraTools.IsGhostscriptAvailable ? Yes() : Missing("Ghostscript bileşeni eksik, yeniden kurun");

        /// <summary>PDF'ten sayfa seç için kullanıcının girdiği aralık.</summary>
        public static string PageRange { get; set; }

        /// <summary>Hedef + kaynak uzantısı için özel yol; yoksa null (eski kurallar ya da "çevrilemez").</summary>
        public static ConversionRoute GetRoute(ConversionTarget target, string ext)
        {
            const ConversionJob_Office.ApplicationName Word = ConversionJob_Office.ApplicationName.Word;
            const ConversionJob_Office.ApplicationName Excel = ConversionJob_Office.ApplicationName.Excel;
            const ConversionJob_Office.ApplicationName PowerPoint = ConversionJob_Office.ApplicationName.PowerPoint;

            switch (target.Id)
            {
                case "pdf":
                    if (In(ext, "txt", "md", "markdown", "html", "htm", "epub"))
                    {
                        return HtmlToPdf(ext);
                    }

                    if (In(ext, "tif", "tiff"))
                    {
                        return Custom("PDF", () => Yes("Tüm sayfalar tek PDF'te"), OutputBeside("pdf"), (job, file) =>
                            File.WriteAllBytes(job.OutputFilePath, ConversionJob_PdfMerge.ImagesToPdf(file)));
                    }

                    return null;

                case "docx":
                    if (ext == "pdf")
                    {
                        return new ConversionRoute(
                            () => Yes(OfficeAutomation.IsMicrosoftOfficeAvailable(Word)
                                ? "Word 2013 ve sonrası düzeni korur; eski Word'de yalnızca metin aktarılır"
                                : "Word kurulu değil: yalnızca metin aktarılır"),
                            file => new ConversionJob_PdfToWord(new ConversionPreset("PDF'ten Word'e", OutputType.Pdf, "pdf"), file));
                    }

                    if (In(ext, WordExtensions))
                    {
                        return OfficeSave(Word, "docx", ext);
                    }

                    if (In(ext, "txt", "md", "markdown", "html", "htm", "epub"))
                    {
                        return TextDocx(ext);
                    }

                    if (In(ext, SheetExtensions))
                    {
                        return OfficeViaHtml(Excel, Word, "docx", "Tablo Word belgesine aktarılır");
                    }

                    if (In(ext, SlideExtensions))
                    {
                        return OfficeSlidesToWord("docx");
                    }

                    return null;

                case "doc":
                case "odt":
                case "rtf":
                    if (In(ext, WordExtensions) || In(ext, "txt", "md", "markdown", "html", "htm", "epub"))
                    {
                        return OfficeSave(Word, target.Id, ext);
                    }

                    if (In(ext, SheetExtensions))
                    {
                        return OfficeViaHtml(Excel, Word, target.Id, "Tablo Word belgesine aktarılır");
                    }

                    if (In(ext, SlideExtensions))
                    {
                        return OfficeSlidesToWord(target.Id);
                    }

                    return null;

                case "txt":
                    if (In(ext, WordExtensions))
                    {
                        return OfficeSave(Word, "txt", ext);
                    }

                    switch (ext)
                    {
                        case "pdf": return WriteText("txt", ExtraTools.PdfToText);
                        case "md":
                        case "markdown": return WriteText("txt", file => ExtraTools.MarkdownToText(ExtraTools.ReadText(file)));
                        case "html":
                        case "htm": return WriteText("txt", file => ExtraTools.HtmlToText(ExtraTools.ReadText(file)));
                        case "epub": return WriteText("txt", file => ExtraTools.HtmlToText(ExtraTools.EpubToHtml(file)));
                    }

                    return null;

                case "html":
                    if (In(ext, WordExtensions))
                    {
                        return OfficeSave(Word, "html", ext);
                    }

                    if (In(ext, SheetExtensions))
                    {
                        return OfficeSave(Excel, "html", ext);
                    }

                    return In(ext, "md", "markdown", "txt", "epub") ? WriteText("html", ExtraTools.LoadAsHtml) : null;

                case "epub":
                    return In(ext, WordExtensions) || In(ext, "txt", "md", "markdown", "html", "htm") ? OfficeSave(Word, "epub", ext) : null;

                case "xlsx":
                case "xls":
                case "ods":
                case "csv":
                    if (In(ext, SheetExtensions))
                    {
                        return OfficeSave(Excel, target.Id, ext);
                    }

                    if (In(ext, WordExtensions) || In(ext, "txt", "md", "markdown", "html", "htm"))
                    {
                        return OfficeViaHtml(Word, Excel, target.Id, "Tablolar Excel'e aktarılır");
                    }

                    return null;

                case "pptx":
                case "ppt":
                case "odp":
                    return In(ext, SlideExtensions) ? OfficeSave(PowerPoint, target.Id, ext) : null;

                case "tiff":
                    if (ext == "pdf")
                    {
                        return Custom("TIFF", GsCheck, OutputBeside("tif"), (job, file) => ExtraTools.PdfToMultiPageTiff(file, job.OutputFilePath));
                    }

                    return null;

                case "mov":
                    return IsVideo(ext) || ext == "gif" ? Ffmpeg("mov", "-c:v libx264 -preset medium -crf 20 -pix_fmt yuv420p -vf \"scale=trunc(iw/2)*2:trunc(ih/2)*2\" -c:a aac -b:a 192k") : null;

                case "m4a":
                    return IsVideo(ext) || IsAudio(ext) ? Ffmpeg("m4a", "-vn -map_metadata 0 -c:a aac -b:a 192k") : null;

                case "opus":
                    return IsVideo(ext) || IsAudio(ext) ? Ffmpeg("opus", "-vn -map_metadata 0 -c:a libopus -b:a 128k") : null;

                case "pdf-split":
                    if (ext != "pdf")
                    {
                        return null;
                    }

                    return Custom("Sayfalara ayır", QpdfCheck, input =>
                    {
                        int count = Math.Max(1, ExtraTools.GetPdfPageCount(input));
                        string baseName = Path.GetFileNameWithoutExtension(input);
                        string folder = UniqueFolder(Path.Combine(Path.GetDirectoryName(input), baseName + " - sayfalar"));
                        string[] paths = new string[count];
                        for (int index = 0; index < count; index++)
                        {
                            paths[index] = Path.Combine(folder, $"{baseName} - sayfa {(index + 1).ToString().PadLeft(count.ToString().Length, '0')}.pdf");
                        }

                        return paths;
                    }, (job, file) =>
                    {
                        Directory.CreateDirectory(Path.GetDirectoryName(job.AllOutputPaths[0]));
                        ExtraTools.SplitPdf(file, job.AllOutputPaths);
                    });

                case "pdf-extract":
                    if (ext != "pdf")
                    {
                        return null;
                    }

                    return Custom("Sayfa seç", QpdfCheck, input => OutputBeside("pdf", " - sayfa " + (PageRange ?? string.Empty).Replace(',', '_').Replace('z', 'S'))(input), (job, file) =>
                    {
                        string range = ExtraTools.NormalizePageRange(PageRange);
                        if (range == null)
                        {
                            throw new Exception("Sayfa aralığı geçersiz (ör. 1-3, 5)");
                        }

                        ExtraTools.ExtractPdfPages(file, job.OutputFilePath, range);
                    });

                case "pdf-rotate-right":
                    return ext == "pdf" ? PdfTool("Sağa döndür", " - döndürülmüş", QpdfCheck, (input, output) => ExtraTools.RotatePdf(input, output, 90)) : null;

                case "pdf-rotate-left":
                    return ext == "pdf" ? PdfTool("Sola döndür", " - döndürülmüş", QpdfCheck, (input, output) => ExtraTools.RotatePdf(input, output, -90)) : null;

                case "pdf-compress":
                    return ext == "pdf" ? PdfTool("Sıkıştır", " - küçük", GsCheck, ExtraTools.CompressPdf) : null;

                case "pdf-a":
                    return ext == "pdf" ? PdfTool("PDF/A", " - PDFA", GsCheck, ExtraTools.PdfToPdfA) : null;

                case "zip-extract":
                    if (ext != "zip")
                    {
                        return null;
                    }

                    return Custom("ZIP'i aç", input => new[] { UniqueFolder(Path.Combine(Path.GetDirectoryName(input), Path.GetFileNameWithoutExtension(input))) }, (job, file) =>
                        ExtraTools.ExtractZip(file, job.OutputFilePath));
            }

            return null;
        }

        public static TargetAvailability Evaluate(ConversionTarget target, IList<string> files)
        {
            if (files == null || files.Count == 0)
            {
                return No("Önce dosya seçin");
            }

            List<string> extensions = files.Select(GetExtension).Distinct().ToList();

            switch (target.Kind)
            {
                case TargetKind.MergePdf:
                    if (files.Count < 2)
                    {
                        return No("Birleştirmek için en az 2 PDF veya görsel seçin");
                    }

                    return extensions.All(IsMergeable)
                        ? Yes("Dosya adına göre sıralanıp tek PDF yapılır")
                        : No("Sadece PDF ve görseller birleştirilebilir");

                case TargetKind.Resize:
                    return extensions.All(e => Helpers.GetExtensionCategory(e) == Helpers.InputCategoryNames.Image)
                        ? Yes("JPG olarak, orijinalin yanına kaydedilir")
                        : No("Sadece görseller yeniden boyutlandırılabilir");
            }

            if (target.Id == "zip-create")
            {
                return Yes(files.Count == 1 ? "Dosya ZIP'e sıkıştırılır" : $"{files.Count} dosya tek ZIP'e");
            }

            if (target.Id.StartsWith("pdf-") || target.Id == "zip-extract")
            {
                string needed = target.Id == "zip-extract" ? "zip" : "pdf";
                if (!extensions.All(e => e == needed))
                {
                    return No($"Sadece {needed.ToUpperInvariant()} dosyaları için");
                }
            }

            if (extensions.All(e => target.SameExtensions.Contains(e)))
            {
                return Missing($"Dosya zaten {ShortLabel(target)}");
            }

            TargetAvailability first = null;
            foreach (string extension in extensions)
            {
                TargetAvailability availability = EvaluateSingle(target, extension);
                if (!availability.Available)
                {
                    return availability;
                }

                first = first ?? availability;
            }

            return first != null && !string.IsNullOrEmpty(first.Reason) ? first : Yes("Çevirmek için tıklayın");
        }

        private static TargetAvailability EvaluateSingle(ConversionTarget target, string extension)
        {
            string upper = extension.ToUpperInvariant();
            if (target.SameExtensions.Contains(extension))
            {
                // Karışık seçimde aynı biçimdeki dosyalar da yeniden kaydedilir.
                return Yes();
            }

            ConversionRoute route = GetRoute(target, extension);
            if (route != null)
            {
                return route.Check();
            }

            string label = target.Label;
            if (target.Kind == TargetKind.Custom)
            {
                return No($"{(string.IsNullOrEmpty(upper) ? "Bu dosya" : upper)} → {ShortLabel(target)} çevrilemez");
            }

            string category = Helpers.GetExtensionCategory(extension);
            if (category == Helpers.InputCategoryNames.Misc || !Helpers.CompatibleInputExtensions.Contains(extension))
            {
                return No($"{(string.IsNullOrEmpty(upper) ? "Bu" : upper)} dosya türü bu hedefe uygun değil");
            }

            ConversionJob_Office.ApplicationName office = Helpers.GetOfficeApplicationCompatibleWithExtension(extension);
            if (office != ConversionJob_Office.ApplicationName.None)
            {
                if (target.OutputType != OutputType.Pdf && !PageImageOutputs.Contains(target.OutputType))
                {
                    return No($"{upper} → {ShortLabel(target)} çevrilemez");
                }

                if (!OfficeAutomation.CanConvert(office))
                {
                    return Missing(OfficeAutomation.GetUnavailableReason(office));
                }

                return Yes(target.OutputType == OutputType.Pdf ? null : "Her sayfa ayrı görsel");
            }

            if (extension == "pdf" && ImageOutputs.Contains(target.OutputType) && !PageImageOutputs.Contains(target.OutputType))
            {
                return No($"PDF → {ShortLabel(target)} çevrilemez");
            }

            if (!Helpers.IsOutputTypeCompatibleWithCategory(target.OutputType, category))
            {
                return No($"{upper} → {ShortLabel(target)} çevrilemez");
            }

            return Yes();
        }

        private static string ShortLabel(ConversionTarget target)
        {
            int paren = target.Label.IndexOf('(');
            if (target.Label.EndsWith(")") && paren >= 0)
            {
                string inner = target.Label.Substring(paren + 1, target.Label.Length - paren - 2);
                return inner.Length <= 5 && inner.All(c => char.IsUpper(c) || char.IsDigit(c)) ? inner : target.Label.Substring(0, paren).Trim();
            }

            return target.Label;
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
            }

            if (target.Id == "zip-create")
            {
                List<string> inputs = files.ToList();
                Func<string, string[]> output = first =>
                {
                    string folder = Path.GetDirectoryName(first);
                    string name = inputs.Count == 1 ? Path.GetFileNameWithoutExtension(first) : (Path.GetFileName(folder.TrimEnd(Path.DirectorySeparatorChar)) is string f && f.Length > 0 ? f : "Arşiv");
                    return new[] { PathHelpers.GenerateUniquePath(Path.Combine(folder, name + ".zip")) };
                };
                jobs.Add(new ConversionJob_Custom("ZIP", inputs[0], output, job => ExtraTools.CreateZip(inputs, job.OutputFilePath)) { InputFiles = inputs });
                return jobs;
            }

            foreach (string file in files)
            {
                string extension = GetExtension(file);
                ConversionRoute route = target.SameExtensions.Contains(extension) && target.Kind == TargetKind.Custom ? null : GetRoute(target, extension);
                if (route != null)
                {
                    jobs.Add(route.Create(file));
                    continue;
                }

                if (target.Kind == TargetKind.Custom)
                {
                    // Karışık seçimde zaten hedef biçimdeki dosya: atla.
                    continue;
                }

                ConversionPreset preset = new ConversionPreset(target.Label, target.OutputType, extension);
                int quality = AppOptions.ImageQuality;
                if (target.OutputType == OutputType.Webp || target.OutputType == OutputType.Jpg)
                {
                    preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageQuality, quality.ToString());
                }
                else if (target.OutputType == OutputType.Avif)
                {
                    preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageQuality, Math.Max(40, quality - 20).ToString());
                }

                if (target.Kind == TargetKind.Resize)
                {
                    preset.SetSettingsValue(ConversionPreset.ConversionSettingKeys.ImageQuality, quality.ToString());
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
