// <copyright file="ExtraTools.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.ConversionJobs
{
    using System;
    using System.Collections.Generic;
    using System.Diagnostics;
    using System.IO;
    using System.IO.Compression;
    using System.IO.Packaging;
    using System.Linq;
    using System.Net;
    using System.Text;
    using System.Text.RegularExpressions;
    using System.Xml;

    using Markdig;

    using Microsoft.Win32;

    using UglyToad.PdfPig;
    using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;

    using Debug = FileConverter.Diagnostics.Debug;

    /// <summary>
    /// Şak Çevirici 1.3: kurulumla gelen açık kaynak araçlar (ffmpeg, Ghostscript, qpdf, Markdig, PdfPig)
    /// ve Windows'taki Microsoft Edge ile yapılan ek dönüştürmeler.
    /// </summary>
    public static class ExtraTools
    {
        private static string edgePath;
        private static bool edgeSearched;

        public static string ApplicationDirectory => Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location);

        public static string FfmpegPath => Path.Combine(ApplicationDirectory, "ffmpeg.exe");

        public static string GhostscriptPath => Path.Combine(ApplicationDirectory, "gswin64c.exe");

        public static string QpdfPath => Path.Combine(ApplicationDirectory, "qpdf", "qpdf.exe");

        public static bool IsQpdfAvailable => File.Exists(QpdfPath);

        public static bool IsGhostscriptAvailable => File.Exists(GhostscriptPath);

        public static bool IsFfmpegAvailable => File.Exists(FfmpegPath);

        public static string EdgePath
        {
            get
            {
                if (!edgeSearched)
                {
                    edgePath = FindBrowser();
                    edgeSearched = true;
                }

                return edgePath;
            }
        }

        public static bool IsEdgeAvailable => Environment.GetEnvironmentVariable("SAKCEVIRICI_DISABLE_EDGE") != "1" && !string.IsNullOrEmpty(EdgePath);

        public static string NewTempFolder()
        {
            string folder = Path.Combine(Path.GetTempPath(), "SakCevirici-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            return folder;
        }

        public static void TryDeleteFolder(string folder)
        {
            try
            {
                if (Directory.Exists(folder))
                {
                    Directory.Delete(folder, true);
                }
            }
            catch (Exception exception)
            {
                Debug.Log($"Geçici klasör silinemedi: {exception.Message}");
            }
        }

        public static void MoveReplace(string source, string destination)
        {
            if (File.Exists(destination))
            {
                File.Delete(destination);
            }

            File.Move(source, destination);
        }

        /// <summary>Harici aracı pencere açmadan çalıştırır, çıkış kodunu döndürür.</summary>
        public static int Run(string exe, string arguments, string workingDirectory, int timeoutSeconds, out string output)
        {
            ProcessStartInfo startInfo = new ProcessStartInfo(exe)
            {
                Arguments = arguments,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                WorkingDirectory = workingDirectory ?? ApplicationDirectory,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
            };

            Debug.Log($"Çalıştır: {exe} {arguments}");
            using (Process process = Process.Start(startInfo))
            {
                var stdout = process.StandardOutput.ReadToEndAsync();
                var stderr = process.StandardError.ReadToEndAsync();
                if (!process.WaitForExit(timeoutSeconds * 1000))
                {
                    try { process.Kill(); } catch { }
                    throw new Exception($"{Path.GetFileNameWithoutExtension(exe)} {timeoutSeconds} saniye içinde bitmedi");
                }

                process.WaitForExit();
                output = (stdout.Result + "\n" + stderr.Result).Trim();
                if (output.Length > 4000)
                {
                    output = output.Substring(output.Length - 4000);
                }

                Debug.Log($"Çıkış kodu {process.ExitCode}: {output}");
                return process.ExitCode;
            }
        }

        // ---------------------------------------------------------------- ffmpeg

        public static void Ffmpeg(string inputPath, string outputPath, string codecArguments)
        {
            if (!IsFfmpegAvailable)
            {
                throw new Exception("ffmpeg bulunamadı, Şak Çevirici'yi yeniden kurun");
            }

            string output;
            int exitCode = Run(FfmpegPath, $"-hide_banner -nostdin -y -i \"{inputPath}\" {codecArguments} \"{outputPath}\"", null, 60 * 60, out output);
            if (exitCode != 0 || !File.Exists(outputPath) || new FileInfo(outputPath).Length == 0)
            {
                try { File.Delete(outputPath); } catch { }
                if (output.Contains("does not contain any stream") || output.Contains("Output file is empty") || output.Contains("matches no streams"))
                {
                    throw new Exception("Dosyada uygun ses/görüntü akışı yok");
                }

                throw new Exception("ffmpeg dönüştüremedi: " + LastLine(output));
            }
        }

        private static string LastLine(string text)
        {
            string[] lines = (text ?? string.Empty).Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            return lines.Length == 0 ? "bilinmeyen hata" : lines[lines.Length - 1];
        }

        // ---------------------------------------------------------------- Ghostscript

        /// <summary>Ghostscript'i ASCII adlı geçici dosyalarla çalıştırır (Türkçe karakterli yollardan kaçınmak için).</summary>
        private static void Ghostscript(string inputPdf, string outputPath, string deviceArguments)
        {
            if (!IsGhostscriptAvailable)
            {
                throw new Exception("Ghostscript bulunamadı, Şak Çevirici'yi yeniden kurun");
            }

            string folder = NewTempFolder();
            try
            {
                string tempIn = Path.Combine(folder, "girdi.pdf");
                string tempOut = Path.Combine(folder, "cikti" + Path.GetExtension(outputPath));
                File.Copy(inputPdf, tempIn, true);
                string output;
                int exitCode = Run(GhostscriptPath, $"-dSAFER -dBATCH -dNOPAUSE -dQUIET {deviceArguments} -sOutputFile=\"{tempOut}\" \"{tempIn}\"", folder, 30 * 60, out output);
                if (exitCode != 0 || !File.Exists(tempOut) || new FileInfo(tempOut).Length == 0)
                {
                    throw new Exception("Ghostscript işleyemedi: " + LastLine(output));
                }

                MoveReplace(tempOut, outputPath);
            }
            finally
            {
                TryDeleteFolder(folder);
            }
        }

        public static void CompressPdf(string inputPdf, string outputPdf)
        {
            Ghostscript(inputPdf, outputPdf, "-sDEVICE=pdfwrite -dCompatibilityLevel=1.5 -dPDFSETTINGS=/ebook -dDetectDuplicateImages=true -dCompressFonts=true");
            long before = new FileInfo(inputPdf).Length;
            long after = new FileInfo(outputPdf).Length;
            if (after >= before)
            {
                File.Delete(outputPdf);
                throw new Exception("PDF zaten sıkıştırılmış, daha fazla küçültülemedi");
            }
        }

        public static void PdfToPdfA(string inputPdf, string outputPdf)
        {
            Ghostscript(inputPdf, outputPdf, "-dPDFA=2 -dPDFACompatibilityPolicy=1 -dNOOUTERSAVE -sColorConversionStrategy=RGB -sProcessColorModel=DeviceRGB -sDEVICE=pdfwrite");
        }

        public static void PdfToMultiPageTiff(string inputPdf, string outputTiff)
        {
            Ghostscript(inputPdf, outputTiff, "-sDEVICE=tiff24nc -sCompression=lzw -r200");
        }

        // ---------------------------------------------------------------- qpdf

        private static void Qpdf(string arguments, string workFolder)
        {
            if (!IsQpdfAvailable)
            {
                throw new Exception("qpdf bulunamadı, Şak Çevirici'yi yeniden kurun");
            }

            string output;
            int exitCode = Run(QpdfPath, arguments, workFolder, 10 * 60, out output);

            // 3: uyarılarla başarılı.
            if (exitCode != 0 && exitCode != 3)
            {
                if (output.Contains("password"))
                {
                    throw new Exception("PDF parolalı, önce parolayı kaldırın");
                }

                throw new Exception("qpdf işleyemedi: " + LastLine(output));
            }
        }

        public static void RotatePdf(string inputPdf, string outputPdf, int degrees)
        {
            string folder = NewTempFolder();
            try
            {
                File.Copy(inputPdf, Path.Combine(folder, "girdi.pdf"));
                string angle = degrees >= 0 ? "+" + degrees : degrees.ToString();
                Qpdf($"girdi.pdf cikti.pdf --rotate={angle}", folder);
                MoveReplace(Path.Combine(folder, "cikti.pdf"), outputPdf);
            }
            finally
            {
                TryDeleteFolder(folder);
            }
        }

        public static void ExtractPdfPages(string inputPdf, string outputPdf, string pageRange)
        {
            string folder = NewTempFolder();
            try
            {
                File.Copy(inputPdf, Path.Combine(folder, "girdi.pdf"));
                Qpdf($"--empty --pages girdi.pdf {pageRange} -- cikti.pdf", folder);
                MoveReplace(Path.Combine(folder, "cikti.pdf"), outputPdf);
            }
            finally
            {
                TryDeleteFolder(folder);
            }
        }

        /// <summary>Her sayfayı ayrı PDF yapar; çıktı yolları sayfa sırasıyla verilir.</summary>
        public static void SplitPdf(string inputPdf, IList<string> outputPdfs)
        {
            string folder = NewTempFolder();
            try
            {
                File.Copy(inputPdf, Path.Combine(folder, "girdi.pdf"));
                for (int index = 0; index < outputPdfs.Count; index++)
                {
                    string name = $"s{index + 1}.pdf";
                    Qpdf($"--empty --pages girdi.pdf {index + 1} -- {name}", folder);
                    MoveReplace(Path.Combine(folder, name), outputPdfs[index]);
                }
            }
            finally
            {
                TryDeleteFolder(folder);
            }
        }

        /// <summary>"1-3, 5, 8-z" biçimindeki sayfa aralığını qpdf için düzenler; geçersizse null.</summary>
        public static string NormalizePageRange(string range)
        {
            if (string.IsNullOrWhiteSpace(range))
            {
                return null;
            }

            string normalized = Regex.Replace(range.Trim().ToLowerInvariant(), @"\s+", string.Empty)
                .Replace(';', ',')
                .Replace("son", "z")
                .Replace('–', '-');
            if (!Regex.IsMatch(normalized, @"^(r?\d+|z)(-(r?\d+|z))?(,(r?\d+|z)(-(r?\d+|z))?)*$"))
            {
                return null;
            }

            return normalized;
        }

        public static int GetPdfPageCount(string pdfPath)
        {
            try
            {
                using (PdfDocument pdf = PdfDocument.Open(pdfPath))
                {
                    return pdf.NumberOfPages;
                }
            }
            catch (Exception exception)
            {
                Debug.Log($"PDF sayfa sayısı okunamadı: {exception.Message}");
                return 0;
            }
        }

        public static string PdfToText(string pdfPath)
        {
            StringBuilder builder = new StringBuilder();
            using (PdfDocument pdf = PdfDocument.Open(pdfPath))
            {
                int pageIndex = 0;
                foreach (var page in pdf.GetPages())
                {
                    pageIndex++;
                    if (pageIndex > 1)
                    {
                        builder.Append("\r\n\f\r\n");
                    }

                    builder.Append(ContentOrderTextExtractor.GetText(page).Replace("\r\n", "\n").Replace("\n", "\r\n"));
                }
            }

            return builder.ToString();
        }

        // ---------------------------------------------------------------- Edge (HTML -> PDF)

        private static string FindBrowser()
        {
            List<string> candidates = new List<string>();
            foreach (string exe in new[] { "msedge.exe", "chrome.exe" })
            {
                foreach (RegistryHive hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
                {
                    foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                    {
                        try
                        {
                            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, view))
                            using (RegistryKey key = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\" + exe))
                            {
                                string value = key?.GetValue(string.Empty) as string;
                                if (!string.IsNullOrEmpty(value))
                                {
                                    candidates.Add(value.Trim('"'));
                                }
                            }
                        }
                        catch
                        {
                        }
                    }
                }

                foreach (string root in new[] { Environment.GetEnvironmentVariable("ProgramFiles(x86)"), Environment.GetEnvironmentVariable("ProgramFiles"), Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData) })
                {
                    if (string.IsNullOrEmpty(root))
                    {
                        continue;
                    }

                    candidates.Add(exe == "msedge.exe"
                        ? Path.Combine(root, "Microsoft", "Edge", "Application", exe)
                        : Path.Combine(root, "Google", "Chrome", "Application", exe));
                }
            }

            return candidates.FirstOrDefault(File.Exists);
        }

        /// <summary>HTML dosyasını Microsoft Edge (yoksa Chrome) ile başlıksız PDF'e yazdırır.</summary>
        public static void HtmlFileToPdf(string htmlPath, string outputPdf)
        {
            if (!IsEdgeAvailable)
            {
                throw new Exception("Microsoft Edge bulunamadı");
            }

            string folder = NewTempFolder();
            try
            {
                string tempOut = Path.Combine(folder, "cikti.pdf");
                string profile = Path.Combine(folder, "profil");
                string uri = new Uri(htmlPath).AbsoluteUri;
                string arguments = $"--headless --disable-gpu --no-first-run --no-default-browser-check --disable-extensions --disable-sync --user-data-dir=\"{profile}\" --no-pdf-header-footer --print-to-pdf-no-header --run-all-compositor-stages-before-draw --virtual-time-budget=5000 --print-to-pdf=\"{tempOut}\" \"{uri}\"";
                ProcessStartInfo startInfo = new ProcessStartInfo(EdgePath, arguments) { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = folder };
                Debug.Log($"Edge: {EdgePath} {arguments}");
                using (Process process = Process.Start(startInfo))
                {
                    if (!process.WaitForExit(120 * 1000))
                    {
                        try { process.Kill(); } catch { }
                    }
                }

                // Edge dosyayı kapanıştan hemen sonra bırakabilir: boyut sabitlenene kadar bekle.
                long lastSize = -1;
                for (int wait = 0; wait < 60; wait++)
                {
                    if (File.Exists(tempOut))
                    {
                        long size = new FileInfo(tempOut).Length;
                        if (size > 0 && size == lastSize)
                        {
                            break;
                        }

                        lastSize = size;
                    }

                    System.Threading.Thread.Sleep(500);
                }

                if (!File.Exists(tempOut) || new FileInfo(tempOut).Length == 0)
                {
                    throw new Exception("Microsoft Edge PDF oluşturmadı");
                }

                MoveReplace(tempOut, outputPdf);
            }
            finally
            {
                TryDeleteFolder(folder);
            }
        }

        public static void HtmlStringToPdf(string html, string outputPdf)
        {
            string folder = NewTempFolder();
            try
            {
                string htmlPath = Path.Combine(folder, "belge.html");
                File.WriteAllText(htmlPath, html, new UTF8Encoding(true));
                HtmlFileToPdf(htmlPath, outputPdf);
            }
            finally
            {
                TryDeleteFolder(folder);
            }
        }

        // ---------------------------------------------------------------- Metin / Markdown / HTML

        private const string Css = "body{font-family:'Segoe UI',Calibri,Arial,sans-serif;font-size:11pt;line-height:1.45;max-width:46em;margin:2em auto;padding:0 1em;color:#222}" +
            "h1,h2,h3{line-height:1.2}pre,code{font-family:Consolas,monospace;background:#f4f4f4}pre{padding:.6em;white-space:pre-wrap}" +
            "table{border-collapse:collapse}td,th{border:1px solid #bbb;padding:.25em .5em}img{max-width:100%}blockquote{border-left:4px solid #ddd;margin-left:0;padding-left:1em;color:#555}" +
            "p.l{margin:0;white-space:pre-wrap}@page{margin:18mm}";

        public static string ReadText(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            if (bytes.Length >= 2 && ((bytes[0] == 0xFF && bytes[1] == 0xFE) || (bytes[0] == 0xFE && bytes[1] == 0xFF)))
            {
                using (StreamReader reader = new StreamReader(new MemoryStream(bytes), true))
                {
                    return reader.ReadToEnd();
                }
            }

            try
            {
                string text = new UTF8Encoding(false, true).GetString(bytes);
                return text.TrimStart('\uFEFF');
            }
            catch (DecoderFallbackException)
            {
                // UTF-8 değilse Türkçe Windows kod sayfası.
                return Encoding.GetEncoding(1254).GetString(bytes);
            }
        }

        /// <summary>Yalnızca HTML özel karakterlerini kaçırır (Türkçe harfler olduğu gibi kalır).</summary>
        public static string HtmlEscape(string text)
        {
            return (text ?? string.Empty).Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }

        public static string WrapHtml(string title, string body)
        {
            return "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><title>" + HtmlEscape(title ?? string.Empty) +
                   "</title><style>" + Css + "</style></head><body>" + body + "</body></html>";
        }

        public static string MarkdownToHtml(string markdown, string title)
        {
            Markdig.MarkdownPipeline pipeline = new Markdig.MarkdownPipelineBuilder().UseAdvancedExtensions().Build();
            return WrapHtml(title, Markdig.Markdown.ToHtml(markdown ?? string.Empty, pipeline));
        }

        public static string MarkdownToText(string markdown)
        {
            Markdig.MarkdownPipeline pipeline = new Markdig.MarkdownPipelineBuilder().UseAdvancedExtensions().Build();
            return Markdig.Markdown.ToPlainText(markdown ?? string.Empty, pipeline);
        }

        public static string TextToHtml(string text, string title)
        {
            StringBuilder body = new StringBuilder();
            foreach (string line in (text ?? string.Empty).Replace("\r\n", "\n").Split('\n'))
            {
                body.Append("<p class=\"l\">").Append(line.Length == 0 ? "&nbsp;" : HtmlEscape(line.Replace('\f', ' '))).Append("</p>\n");
            }

            return WrapHtml(title, body.ToString());
        }

        public static string HtmlToText(string html)
        {
            string text = Regex.Replace(html ?? string.Empty, @"<(script|style|head)[^>]*>.*?</\1\s*>", string.Empty, RegexOptions.Singleline | RegexOptions.IgnoreCase);
            text = Regex.Replace(text, @"<br\s*/?>", "\n", RegexOptions.IgnoreCase);
            text = Regex.Replace(text, @"</(p|div|h[1-6]|li|tr|blockquote|pre|section|article)\s*>", "\n", RegexOptions.IgnoreCase);
            text = Regex.Replace(text, @"<li[^>]*>", "• ", RegexOptions.IgnoreCase);
            text = Regex.Replace(text, @"</t[dh]\s*>", "\t", RegexOptions.IgnoreCase);
            text = Regex.Replace(text, @"<[^>]+>", string.Empty);
            text = WebUtility.HtmlDecode(text);
            text = Regex.Replace(text, @"[ \t]+\n", "\n");
            text = Regex.Replace(text, @"\n{3,}", "\n\n");
            return text.Trim().Replace("\n", "\r\n") + "\r\n";
        }

        /// <summary>Metin, Markdown ya da HTML dosyasını tam bir HTML belgesine çevirir.</summary>
        public static string LoadAsHtml(string path)
        {
            string extension = Path.GetExtension(path).TrimStart('.').ToLowerInvariant();
            string title = Path.GetFileNameWithoutExtension(path);
            switch (extension)
            {
                case "md":
                case "markdown":
                    return MarkdownToHtml(ReadText(path), title);
                case "txt":
                    return TextToHtml(ReadText(path), title);
                case "epub":
                    return EpubToHtml(path);
                default:
                    return ReadText(path);
            }
        }

        /// <summary>HTML'i, göreli bağlantıları çalışsın diye kaynak dosyanın klasörüne geçici olarak yazar.</summary>
        public static string WriteTempHtmlBeside(string sourcePath, string html, string tempFolder)
        {
            string htmlPath = Path.Combine(tempFolder, "belge.html");
            if (!html.Contains("<base "))
            {
                string baseUri = new Uri(Path.GetDirectoryName(Path.GetFullPath(sourcePath)) + Path.DirectorySeparatorChar).AbsoluteUri;
                html = Regex.Replace(html, "<head([^>]*)>", "<head$1><base href=\"" + baseUri + "\">", RegexOptions.IgnoreCase);
            }

            File.WriteAllText(htmlPath, html, new UTF8Encoding(true));
            return htmlPath;
        }

        // ---------------------------------------------------------------- EPUB

        /// <summary>EPUB içindeki bölümleri okuma sırasıyla tek HTML'de birleştirir; görseller dosyanın içine gömülür.</summary>
        public static string EpubToHtml(string epubPath)
        {
            using (ZipArchive zip = ZipFile.OpenRead(epubPath))
            {
                ZipArchiveEntry container = zip.GetEntry("META-INF/container.xml");
                if (container == null)
                {
                    throw new Exception("Geçerli bir EPUB dosyası değil");
                }

                XmlDocument containerXml = LoadXml(container);
                XmlNode rootFile = containerXml.SelectSingleNode("//*[local-name()='rootfile']");
                string opfPath = rootFile?.Attributes?["full-path"]?.Value;
                ZipArchiveEntry opfEntry = opfPath == null ? null : zip.GetEntry(opfPath);
                if (opfEntry == null)
                {
                    throw new Exception("EPUB içerik listesi okunamadı");
                }

                XmlDocument opf = LoadXml(opfEntry);
                string opfFolder = opfPath.Contains("/") ? opfPath.Substring(0, opfPath.LastIndexOf('/') + 1) : string.Empty;
                string title = opf.SelectSingleNode("//*[local-name()='title']")?.InnerText ?? Path.GetFileNameWithoutExtension(epubPath);

                Dictionary<string, string> manifest = new Dictionary<string, string>();
                foreach (XmlNode item in opf.SelectNodes("//*[local-name()='manifest']/*[local-name()='item']"))
                {
                    string id = item.Attributes?["id"]?.Value;
                    string href = item.Attributes?["href"]?.Value;
                    if (id != null && href != null)
                    {
                        manifest[id] = href;
                    }
                }

                StringBuilder body = new StringBuilder();
                foreach (XmlNode itemRef in opf.SelectNodes("//*[local-name()='spine']/*[local-name()='itemref']"))
                {
                    string idref = itemRef.Attributes?["idref"]?.Value;
                    string href;
                    if (idref == null || !manifest.TryGetValue(idref, out href))
                    {
                        continue;
                    }

                    string chapterPath = CombineZipPath(opfFolder, Uri.UnescapeDataString(href.Split('#')[0]));
                    ZipArchiveEntry chapter = zip.GetEntry(chapterPath);
                    if (chapter == null)
                    {
                        continue;
                    }

                    string content;
                    using (StreamReader reader = new StreamReader(chapter.Open(), Encoding.UTF8))
                    {
                        content = reader.ReadToEnd();
                    }

                    Match match = Regex.Match(content, @"<body[^>]*>(.*)</body>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                    string chapterBody = match.Success ? match.Groups[1].Value : content;
                    string chapterFolder = chapterPath.Contains("/") ? chapterPath.Substring(0, chapterPath.LastIndexOf('/') + 1) : string.Empty;
                    chapterBody = Regex.Replace(chapterBody, @"(<(?:img|image)\b[^>]*?\b(?:src|xlink:href|href)\s*=\s*"")([^""]+)("")", m =>
                    {
                        string source = m.Groups[2].Value;
                        if (source.StartsWith("data:") || source.Contains("://"))
                        {
                            return m.Value;
                        }

                        ZipArchiveEntry image = zip.GetEntry(CombineZipPath(chapterFolder, Uri.UnescapeDataString(source)));
                        if (image == null)
                        {
                            return m.Value;
                        }

                        using (MemoryStream memory = new MemoryStream())
                        {
                            using (Stream stream = image.Open())
                            {
                                stream.CopyTo(memory);
                            }

                            return m.Groups[1].Value + "data:" + GuessMime(image.Name) + ";base64," + Convert.ToBase64String(memory.ToArray()) + m.Groups[3].Value;
                        }
                    }, RegexOptions.IgnoreCase);

                    // SVG <image> öğelerini HTML <img>'ye çevir (Edge her ikisini de gösterir).
                    body.Append("<section class=\"bolum\" style=\"page-break-before:always\">").Append(chapterBody).Append("</section>\n");
                }

                if (body.Length == 0)
                {
                    throw new Exception("EPUB içinde okunacak bölüm bulunamadı");
                }

                return WrapHtml(title, body.ToString());
            }
        }

        private static XmlDocument LoadXml(ZipArchiveEntry entry)
        {
            XmlDocument document = new XmlDocument { XmlResolver = null };
            using (Stream stream = entry.Open())
            using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, XmlResolver = null }))
            {
                document.Load(reader);
            }

            return document;
        }

        private static string CombineZipPath(string folder, string relative)
        {
            List<string> parts = new List<string>((folder + relative).Split('/'));
            List<string> result = new List<string>();
            foreach (string part in parts)
            {
                if (part == "..")
                {
                    if (result.Count > 0)
                    {
                        result.RemoveAt(result.Count - 1);
                    }
                }
                else if (part != "." && part.Length > 0)
                {
                    result.Add(part);
                }
            }

            return string.Join("/", result);
        }

        private static string GuessMime(string name)
        {
            switch (Path.GetExtension(name).ToLowerInvariant())
            {
                case ".png": return "image/png";
                case ".gif": return "image/gif";
                case ".svg": return "image/svg+xml";
                case ".webp": return "image/webp";
                default: return "image/jpeg";
            }
        }

        // ---------------------------------------------------------------- DOCX (Office gerektirmeyen basit yazıcı)

        public static void WriteSimpleDocx(string outputPath, IEnumerable<string> paragraphs)
        {
            StringBuilder body = new StringBuilder();
            foreach (string paragraph in paragraphs)
            {
                if (paragraph == "\f")
                {
                    body.Append("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>");
                    continue;
                }

                body.Append("<w:p><w:r><w:t xml:space=\"preserve\">").Append(XmlEscape(paragraph)).Append("</w:t></w:r></w:p>");
            }

            string documentXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" +
                body +
                "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"1134\" w:bottom=\"1134\" w:left=\"1134\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr>" +
                "</w:body></w:document>";

            using (Package package = Package.Open(outputPath, FileMode.Create))
            {
                Uri partUri = PackUriHelper.CreatePartUri(new Uri("/word/document.xml", UriKind.Relative));
                PackagePart part = package.CreatePart(partUri, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", CompressionOption.Normal);
                using (Stream stream = part.GetStream(FileMode.Create, FileAccess.Write))
                {
                    byte[] bytes = new UTF8Encoding(false).GetBytes(documentXml);
                    stream.Write(bytes, 0, bytes.Length);
                }

                package.CreateRelationship(partUri, TargetMode.Internal, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "rId1");
            }
        }

        private static string XmlEscape(string text)
        {
            StringBuilder builder = new StringBuilder(text.Length);
            foreach (char c in text)
            {
                if (c == '\t' || c >= 0x20)
                {
                    builder.Append(c);
                }
            }

            return System.Security.SecurityElement.Escape(builder.ToString());
        }

        // ---------------------------------------------------------------- PDF sayfaları ve resimli DOCX

        /// <summary>PDF'in her sayfasını 150 dpi PNG olarak verir (Ghostscript gerekir).</summary>
        public static string[] PdfToPagePngs(string inputPdf, string outputFolder)
        {
            if (!IsGhostscriptAvailable)
            {
                throw new Exception("Ghostscript bulunamadı, Şak Çevirici'yi yeniden kurun");
            }

            Directory.CreateDirectory(outputFolder);
            string work = NewTempFolder();
            try
            {
                string tempIn = Path.Combine(work, "girdi.pdf");
                File.Copy(inputPdf, tempIn, true);
                string pattern = Path.Combine(work, "sayfa-%d.png");
                string output;
                int exitCode = Run(GhostscriptPath, $"-dSAFER -dBATCH -dNOPAUSE -dQUIET -sDEVICE=png16m -r150 -dTextAlphaBits=4 -dGraphicsAlphaBits=4 -sOutputFile=\"{pattern}\" \"{tempIn}\"", work, 30 * 60, out output);
                List<string> produced = Directory.GetFiles(work, "sayfa-*.png").OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToList();
                // doğal sıra: sayfa-1, sayfa-10, sayfa-2 olmasın
                produced = produced.OrderBy(f =>
                {
                    string name = Path.GetFileNameWithoutExtension(f);
                    int number;
                    int.TryParse(name.StartsWith("sayfa-") ? name.Substring(6) : name, out number);
                    return number;
                }).ToList();
                if (exitCode != 0 || produced.Count == 0)
                {
                    throw new Exception("PDF sayfaları görsele çevrilemedi: " + LastLine(output));
                }

                List<string> paths = new List<string>();
                for (int index = 0; index < produced.Count; index++)
                {
                    string dest = Path.Combine(outputFolder, $"sayfa-{index + 1}.png");
                    File.Copy(produced[index], dest, true);
                    paths.Add(dest);
                }

                return paths.ToArray();
            }
            finally
            {
                TryDeleteFolder(work);
            }
        }

        /// <summary>Her resmi A4 sayfaya sığdırarak bir Word (DOCX) belgesi yazar. Office gerektirmez.</summary>
        public static void WriteDocxWithImages(string outputPath, IList<string> imagePaths)
        {
            if (imagePaths == null || imagePaths.Count == 0)
            {
                throw new Exception("Belgeye konulacak görsel yok");
            }

            const long pageWidthEmu = 7772400;  // 21 cm
            const long pageHeightEmu = 10058400; // 29.7 cm
            const long marginEmu = 457200;       // 1.27 cm
            long maxWidth = pageWidthEmu - (2 * marginEmu);
            long maxHeight = pageHeightEmu - (2 * marginEmu);

            StringBuilder body = new StringBuilder();
            StringBuilder rels = new StringBuilder();
            rels.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            rels.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");

            if (File.Exists(outputPath))
            {
                File.Delete(outputPath);
            }

            using (Package package = Package.Open(outputPath, FileMode.Create))
            {
                for (int index = 0; index < imagePaths.Count; index++)
                {
                    string imagePath = imagePaths[index];
                    string ext = Path.GetExtension(imagePath).TrimStart('.').ToLowerInvariant();
                    if (ext == "jpg")
                    {
                        ext = "jpeg";
                    }

                    string partName = $"/word/media/image{index + 1}.{ext}";
                    string contentType = ext == "png" ? "image/png" : "image/jpeg";
                    PackagePart imagePart = package.CreatePart(PackUriHelper.CreatePartUri(new Uri(partName, UriKind.Relative)), contentType, CompressionOption.Normal);
                    using (FileStream input = File.OpenRead(imagePath))
                    using (Stream output = imagePart.GetStream(FileMode.Create, FileAccess.Write))
                    {
                        input.CopyTo(output);
                    }

                    int cx, cy;
                    ReadImageSize(imagePath, out cx, out cy);
                    // 150 dpi PNG → EMU (1 inç = 914400 EMU)
                    long cxEmu = Math.Max(1, (long)cx * 914400 / 150);
                    long cyEmu = Math.Max(1, (long)cy * 914400 / 150);
                    double scale = Math.Min(maxWidth / (double)cxEmu, maxHeight / (double)cyEmu);
                    if (scale > 1)
                    {
                        scale = 1;
                    }

                    long width = Math.Max(1, (long)(cxEmu * scale));
                    long height = Math.Max(1, (long)(cyEmu * scale));
                    string rId = "rId" + (index + 1);
                    rels.Append($"<Relationship Id=\"{rId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/image{index + 1}.{ext}\"/>");

                    if (index > 0)
                    {
                        body.Append("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>");
                    }

                    body.Append("<w:p><w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
                    body.Append($"<wp:extent cx=\"{width}\" cy=\"{height}\"/><wp:docPr id=\"{index + 1}\" name=\"Resim {index + 1}\"/>");
                    body.Append("<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>");
                    body.Append($"<pic:nvPicPr><pic:cNvPr id=\"{index + 1}\" name=\"Resim {index + 1}\"/><pic:cNvPicPr/></pic:nvPicPr>");
                    body.Append($"<pic:blipFill><a:blip r:embed=\"{rId}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>");
                    body.Append($"<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>");
                    body.Append("</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>");
                }

                rels.Append("</Relationships>");

                string documentXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\">" +
                    "<w:body>" + body +
                    "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"0\" w:footer=\"0\" w:gutter=\"0\"/></w:sectPr>" +
                    "</w:body></w:document>";

                Uri documentUri = PackUriHelper.CreatePartUri(new Uri("/word/document.xml", UriKind.Relative));
                PackagePart documentPart = package.CreatePart(documentUri, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", CompressionOption.Normal);
                byte[] bytes = new UTF8Encoding(false).GetBytes(documentXml);
                using (Stream stream = documentPart.GetStream(FileMode.Create, FileAccess.Write))
                {
                    stream.Write(bytes, 0, bytes.Length);
                }

                Uri relUri = PackUriHelper.CreatePartUri(new Uri("/word/_rels/document.xml.rels", UriKind.Relative));
                PackagePart relPart = package.CreatePart(relUri, "application/vnd.openxmlformats-package.relationships+xml", CompressionOption.Normal);
                bytes = new UTF8Encoding(false).GetBytes(rels.ToString());
                using (Stream stream = relPart.GetStream(FileMode.Create, FileAccess.Write))
                {
                    stream.Write(bytes, 0, bytes.Length);
                }

                package.CreateRelationship(documentUri, TargetMode.Internal, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "rId1");
            }
        }

        private static void ReadImageSize(string path, out int width, out int height)
        {
            width = 1240;
            height = 1754;
            try
            {
                using (FileStream stream = File.OpenRead(path))
                {
                    // PNG: IHDR at byte 16; JPEG: SOF marker.
                    byte[] header = new byte[24];
                    int read = stream.Read(header, 0, header.Length);
                    if (read >= 24 && header[0] == 0x89 && header[1] == 0x50)
                    {
                        width = (header[16] << 24) | (header[17] << 16) | (header[18] << 8) | header[19];
                        height = (header[20] << 24) | (header[21] << 16) | (header[22] << 8) | header[23];
                        return;
                    }
                }
            }
            catch
            {
            }

            // EMU cinsinden yaklaşık: 150 dpi varsayımı (piksel * 914400 / 150)
            width = Math.Max(1, width);
            height = Math.Max(1, height);
        }

        // ---------------------------------------------------------------- ZIP

        public static void CreateZip(IList<string> files, string outputZip)
        {
            string temp = outputZip + ".tmp";
            using (FileStream stream = new FileStream(temp, FileMode.Create))
            using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Create, false, Encoding.UTF8))
            {
                HashSet<string> names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (string file in files)
                {
                    string name = Path.GetFileName(file);
                    int counter = 2;
                    while (!names.Add(name))
                    {
                        name = Path.GetFileNameWithoutExtension(file) + " (" + counter++ + ")" + Path.GetExtension(file);
                    }

                    zip.CreateEntryFromFile(file, name, CompressionLevel.Optimal);
                }
            }

            MoveReplace(temp, outputZip);
        }

        public static void ExtractZip(string zipPath, string outputFolder)
        {
            Directory.CreateDirectory(outputFolder);
            string root = Path.GetFullPath(outputFolder).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            using (ZipArchive zip = ZipFile.OpenRead(zipPath))
            {
                foreach (ZipArchiveEntry entry in zip.Entries)
                {
                    string target = Path.GetFullPath(Path.Combine(root, entry.FullName.Replace('/', Path.DirectorySeparatorChar)));
                    if (!target.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                    {
                        continue; // Klasör dışına yazmaya çalışan girdileri atla.
                    }

                    if (entry.FullName.EndsWith("/") || entry.Name.Length == 0)
                    {
                        Directory.CreateDirectory(target);
                        continue;
                    }

                    Directory.CreateDirectory(Path.GetDirectoryName(target));
                    entry.ExtractToFile(target, true);
                }
            }
        }
    }
}
