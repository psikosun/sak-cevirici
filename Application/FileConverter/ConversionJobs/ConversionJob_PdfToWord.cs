// <copyright file="ConversionJob_PdfToWord.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.ConversionJobs
{
    using System;
    using System.IO;
    using System.IO.Packaging;
    using System.Text;
    using System.Xml;

    using FileConverter.Diagnostics;
    using UglyToad.PdfPig;
    using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;

    using Word = NetOffice.WordApi;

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

            if (Helpers.IsMicrosoftOfficeApplicationAvailable(ConversionJob_Office.ApplicationName.Word))
            {
                try
                {
                    this.ConvertWithWord();
                    if (File.Exists(this.OutputFilePath))
                    {
                        return;
                    }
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
            Word.Application application = null;
            try
            {
                Debug.Log("Word ile PDF açılıyor.");
                application = new Word.Application { Visible = false };
                application.DisplayAlerts = Word.Enums.WdAlertLevel.wdAlertsNone;
                Word.Document document = application.Documents.Open(this.InputFilePath, false, true);
                this.Progress = 0.6f;
                document.SaveAs2(this.OutputFilePath, Word.Enums.WdSaveFormat.wdFormatXMLDocument);
                document.Close(Word.Enums.WdSaveOptions.wdDoNotSaveChanges);
            }
            finally
            {
                if (application != null)
                {
                    application.Quit();
                    application.Dispose();
                }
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
