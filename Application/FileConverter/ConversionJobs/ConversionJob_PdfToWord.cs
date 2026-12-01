// <copyright file="ConversionJob_PdfToWord.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.ConversionJobs
{
    using System;
    using System.IO;
    using System.Linq;
    using System.IO.Packaging;
    using System.Text;
    using System.Xml;

    using FileConverter.Diagnostics;
    using UglyToad.PdfPig;
    using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;

    /// <summary>
    /// Şak Çevirici: PDF'i Word (.docx) belgesine çevirir.
    /// Word kuruluysa Word'ün kendi PDF dönüştürücüsü kullanılır (düzen korunur);
    /// değilse PDF'teki metin sayfa sayfa yeni bir .docx'e aktarılır.
    /// </summary>
    public class ConversionJob_PdfToWord : ConversionJob
    {
        public ConversionJob_PdfToWord() : base()
        {
        }

        public ConversionJob_PdfToWord(ConversionPreset conversionPreset, string inputFilePath) : base(conversionPreset, inputFilePath)
        {
        }

        protected override bool IsCancelable() => false;

        protected override string[] GetPredefinedOutputFilePaths()
        {
            string folder = Path.GetDirectoryName(this.InputFilePath);
            string name = Path.GetFileNameWithoutExtension(this.InputFilePath) + ".docx";
            return new[] { PathHelpers.GenerateUniquePath(Path.Combine(folder, name)) };
        }

        protected override void Convert()
        {
            this.UserState = Properties.Resources.ConversionStateConversion;

            if (OfficeAutomation.IsMicrosoftOfficeAvailable(ConversionJob_Office.ApplicationName.Word))
            {
                try
                {
                    this.ConvertWithWord();
                    if (File.Exists(this.OutputFilePath) && !DocxContainsRawPdf(this.OutputFilePath))
                    {
                        return;
                    }

                    Debug.Log("Word çıktısı geçersiz (ham PDF), metin aktarımına geçiliyor.");
                }
                catch (Exception exception)
                {
                    Debug.Log($"Word ile dönüştürme başarısız, metin aktarımına geçiliyor: {exception}");
                }
            }
            else
            {
                Debug.Log("Microsoft Word bulunamadı, metin aktarımı kullanılıyor.");
            }

            this.ConvertTextOnly();
        }

        private void ConvertWithWord()
        {
            // Late-bound COM. Word 2013 (sürüm 15) ve sonrası PDF'i "PDF Reflow" ile düzenlenebilir belgeye çevirir.
            // Daha eski Word PDF'i düz metin gibi açıp ham PDF kodunu gösterir; o durumda metin aktarımı kullanılır.
            Type wordType = Type.GetTypeFromProgID(OfficeAutomation.WordProgId, true);
            dynamic application = Activator.CreateInstance(wordType);
            bool quit = true;
            object previousPdfWarning = null;
            try
            {
                try { quit = (int)application.Documents.Count == 0; } catch { }
                try { application.Visible = false; } catch { }
                try { application.DisplayAlerts = 0; } catch { }

                double version = 0;
                try
                {
                    string versionText = (string)application.Version;
                    double.TryParse(versionText.Split('.')[0], System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out version);
                }
                catch
                {
                }

                Debug.Log($"Word sürümü: {version}");
                if (version < 15)
                {
                    throw new Exception($"Word sürümü PDF açmayı desteklemiyor ({version})");
                }

                try
                {
                    previousPdfWarning = application.Options.DisableConvertPdfWarning;
                    application.Options.DisableConvertPdfWarning = true;
                }
                catch
                {
                }

                // PDF dönüştürücüsünü açıkça seç; bulunamazsa otomatik (wdOpenFormatAuto = 0). Asla metin biçimi kullanma.
                int openFormat = 0;
                try
                {
                    foreach (dynamic converter in application.FileConverters)
                    {
                        string extensions = string.Empty;
                        try { extensions = ((string)converter.Extensions ?? string.Empty).ToLowerInvariant(); } catch { }
                        bool canOpen = false;
                        try { canOpen = (bool)converter.CanOpen; } catch { }
                        if (canOpen && extensions.Split(' ', ';', ',').Any(e => e.Trim('*', '.', ' ') == "pdf"))
                        {
                            openFormat = (int)converter.OpenFormat;
                            Debug.Log($"Word PDF dönüştürücüsü: {(string)converter.FormatName} ({openFormat})");
                            break;
                        }
                    }
                }
                catch (Exception exception)
                {
                    Debug.Log($"Word dönüştürücü listesi okunamadı: {exception.Message}");
                }

                Debug.Log("Word ile PDF açılıyor.");
                dynamic document = application.Documents.Open(
                    FileName: this.InputFilePath,
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    Format: openFormat,
                    Visible: false);
                this.Progress = 0.6f;
                try
                {
                    string head = string.Empty;
                    try
                    {
                        string text = (string)document.Content.Text ?? string.Empty;
                        head = text.Substring(0, Math.Min(4000, text.Length));
                    }
                    catch
                    {
                    }

                    if (LooksLikeRawPdf(head))
                    {
                        throw new Exception("Word PDF'i metin olarak açtı (ham PDF kodu); metin aktarımına geçiliyor");
                    }

                    document.SaveAs2(FileName: this.OutputFilePath, FileFormat: 16); // wdFormatDocumentDefault (.docx)
                }
                finally
                {
                    try { document.Close(0); } catch { }
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject((object)document); } catch { }
                }
            }
            finally
            {
                if (previousPdfWarning != null)
                {
                    try { application.Options.DisableConvertPdfWarning = previousPdfWarning; } catch { }
                }

                if (quit)
                {
                    try { application.Quit(0); } catch { }
                }

                try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject((object)application); } catch { }
            }
        }

        private static bool LooksLikeRawPdf(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            string trimmed = text.TrimStart();
            return trimmed.StartsWith("%PDF", StringComparison.Ordinal) ||
                   (text.Contains(" obj") && text.Contains("endobj")) ||
                   text.Contains("/FlateDecode") ||
                   text.Contains("/Type/Catalog") || text.Contains("/Type /Catalog");
        }

        private static bool DocxContainsRawPdf(string docxPath)
        {
            try
            {
                using (Package package = Package.Open(docxPath, FileMode.Open, FileAccess.Read))
                {
                    Uri partUri = PackUriHelper.CreatePartUri(new Uri("/word/document.xml", UriKind.Relative));
                    if (!package.PartExists(partUri))
                    {
                        return false;
                    }

                    using (StreamReader reader = new StreamReader(package.GetPart(partUri).GetStream()))
                    {
                        char[] buffer = new char[200000];
                        int read = reader.ReadBlock(buffer, 0, buffer.Length);
                        return LooksLikeRawPdf(new string(buffer, 0, read));
                    }
                }
            }
            catch (Exception exception)
            {
                Debug.Log($"DOCX denetlenemedi: {exception.Message}");
                return false;
            }
        }

        private void ConvertTextOnly()
        {
            StringBuilder body = new StringBuilder();
            using (PdfDocument pdf = PdfDocument.Open(this.InputFilePath))
            {
                int pageIndex = 0;
                foreach (var page in pdf.GetPages())
                {
                    pageIndex++;
                    string text = ContentOrderTextExtractor.GetText(page);
                    foreach (string line in text.Replace("\r\n", "\n").Split('\n'))
                    {
                        body.Append("<w:p><w:r><w:t xml:space=\"preserve\">").Append(XmlEscape(line)).Append("</w:t></w:r></w:p>");
                    }

                    if (pageIndex < pdf.NumberOfPages)
                    {
                        body.Append("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>");
                    }

                    this.Progress = pageIndex / (float)pdf.NumberOfPages;
                }
            }

            string documentXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" +
                body +
                "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"1134\" w:bottom=\"1134\" w:left=\"1134\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr>" +
                "</w:body></w:document>";

            using (Package package = Package.Open(this.OutputFilePath, FileMode.Create))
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
    }
}
