// <copyright file="OfficeAutomation.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.ConversionJobs
{
    using System;
    using System.Diagnostics;
    using System.IO;
    using System.Linq;
    using System.Runtime.InteropServices;

    using Microsoft.Win32;

    using Debug = FileConverter.Diagnostics.Debug;

    /// <summary>
    /// Şak Çevirici: Office belgelerini PDF'e çevirir.
    /// Önce kurulu Microsoft Office'i sürümden bağımsız (late-bound COM, ProgID üzerinden, süreç dışı) kullanır;
    /// Office 2007-2021 ve Microsoft 365, 32/64 bit, MSI ve Click-to-Run ile çalışır.
    /// Office yoksa ya da başarısız olursa LibreOffice'e (soffice --headless) geçer.
    /// </summary>
    public static class OfficeAutomation
    {
        private static string libreOfficePath;
        private static bool libreOfficeSearched;

        public static string WordProgId => "Word.Application";

        public static string ExcelProgId => "Excel.Application";

        public static string PowerPointProgId => "PowerPoint.Application";

        public static ConversionJob_Office.ApplicationName GetApplication(string extension)
        {
            return Helpers.GetOfficeApplicationCompatibleWithExtension((extension ?? string.Empty).TrimStart('.').ToLowerInvariant());
        }

        public static string GetProgId(ConversionJob_Office.ApplicationName application)
        {
            switch (application)
            {
                case ConversionJob_Office.ApplicationName.Word: return WordProgId;
                case ConversionJob_Office.ApplicationName.Excel: return ExcelProgId;
                case ConversionJob_Office.ApplicationName.PowerPoint: return PowerPointProgId;
                default: return null;
            }
        }

        public static string GetDisplayName(ConversionJob_Office.ApplicationName application)
        {
            switch (application)
            {
                case ConversionJob_Office.ApplicationName.Word: return "Microsoft Word";
                case ConversionJob_Office.ApplicationName.Excel: return "Microsoft Excel";
                case ConversionJob_Office.ApplicationName.PowerPoint: return "Microsoft PowerPoint";
                default: return "Microsoft Office";
            }
        }

        /// <summary>Microsoft Office uygulaması COM ile kullanılabilir mi (sürüm ve bit sayısından bağımsız).</summary>
        public static bool IsMicrosoftOfficeAvailable(ConversionJob_Office.ApplicationName application)
        {
            if (Environment.GetEnvironmentVariable("SAKCEVIRICI_DISABLE_MSOFFICE") == "1")
            {
                return false;
            }

            string progId = GetProgId(application);
            if (progId == null)
            {
                return false;
            }

            try
            {
                if (Type.GetTypeFromProgID(progId, false) != null)
                {
                    return true;
                }
            }
            catch (Exception exception)
            {
                Debug.Log($"ProgID {progId} sorgulanamadı: {exception.Message}");
            }

            return false;
        }

        public static string LibreOfficePath
        {
            get
            {
                if (!libreOfficeSearched)
                {
                    libreOfficePath = FindLibreOffice();
                    libreOfficeSearched = true;
                }

                return libreOfficePath;
            }
        }

        public static bool IsLibreOfficeAvailable => Environment.GetEnvironmentVariable("SAKCEVIRICI_DISABLE_LIBREOFFICE") != "1" && !string.IsNullOrEmpty(LibreOfficePath);

        public static bool CanConvert(ConversionJob_Office.ApplicationName application)
        {
            return IsMicrosoftOfficeAvailable(application) || IsLibreOfficeAvailable;
        }

        public static string GetUnavailableReason(ConversionJob_Office.ApplicationName application)
        {
            return $"{GetDisplayName(application)} veya LibreOffice kurulu değil";
        }

        /// <summary>Belgeyi PDF'e çevirir. Başarısız olursa açıklayıcı Türkçe mesajla istisna fırlatır.</summary>
        public static void ConvertToPdf(string inputPath, string outputPdfPath, Action<string> reportState = null)
        {
            ConversionJob_Office.ApplicationName application = GetApplication(Path.GetExtension(inputPath));
            string microsoftError = null;

            if (IsMicrosoftOfficeAvailable(application))
            {
                try
                {
                    reportState?.Invoke($"{GetDisplayName(application)} ile PDF'e aktarılıyor");
                    ConvertWithMicrosoftOffice(application, inputPath, outputPdfPath, "pdf");
                    if (File.Exists(outputPdfPath))
                    {
                        return;
                    }

                    microsoftError = "Office PDF dosyası oluşturmadı";
                }
                catch (Exception exception)
                {
                    microsoftError = Unwrap(exception).Message;
                    Debug.Log($"{GetDisplayName(application)} ile dönüştürme başarısız: {exception}");
                }
            }

            if (IsLibreOfficeAvailable)
            {
                reportState?.Invoke("LibreOffice ile PDF'e aktarılıyor");
                ConvertWithLibreOffice(inputPath, outputPdfPath, "pdf", null);
                return;
            }

            if (microsoftError != null)
            {
                throw new Exception($"{GetDisplayName(application)} belgeyi PDF'e aktaramadı: {microsoftError}");
            }

            throw new Exception(GetUnavailableReason(application) + ". Office belgelerini çevirmek için Microsoft Office ya da ücretsiz LibreOffice kurun.");
        }

        /// <summary>Microsoft Office ile bu hedefe kaydedilebilir mi (yoksa yalnız LibreOffice).</summary>
        /// <summary>
        /// Farklı Office uygulamaları arasında HTML ara biçimiyle aktarır (Excel/PowerPoint → Word, Word → Excel).
        /// Önce Microsoft Office, eksik olan taraf için LibreOffice kullanılır.
        /// </summary>
        public static void ConvertViaHtml(ConversionJob_Office.ApplicationName sourceApplication, ConversionJob_Office.ApplicationName destinationApplication, string inputPath, string outputPath, string targetExtension, Action<string> reportState = null)
        {
            string folder = Path.Combine(Path.GetTempPath(), "SakCevirici-html-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try
            {
                string htmlPath = Path.Combine(folder, "belge.html");
                reportState?.Invoke("Ara biçim (HTML) oluşturuluyor");
                ConvertToFormat(sourceApplication, inputPath, htmlPath, "html", reportState);
                htmlPath = FindHtml(folder, htmlPath);
                if (htmlPath == null)
                {
                    throw new Exception("HTML ara dosyası oluşturulamadı");
                }

                reportState?.Invoke($"{GetDisplayName(destinationApplication)} biçimine aktarılıyor");
                ConvertToFormat(destinationApplication, htmlPath, outputPath, targetExtension, reportState);
            }
            finally
            {
                try { Directory.Delete(folder, true); } catch { }
            }
        }

        private static string FindHtml(string folder, string preferred)
        {
            if (File.Exists(preferred) && new FileInfo(preferred).Length > 0)
            {
                return preferred;
            }

            string[] files = Directory.GetFiles(folder, "*.htm*", SearchOption.AllDirectories);
            Array.Sort(files, (a, b) =>
            {
                bool aSide = a.IndexOf("_files", StringComparison.OrdinalIgnoreCase) >= 0 || a.IndexOf(".files", StringComparison.OrdinalIgnoreCase) >= 0;
                bool bSide = b.IndexOf("_files", StringComparison.OrdinalIgnoreCase) >= 0 || b.IndexOf(".files", StringComparison.OrdinalIgnoreCase) >= 0;
                if (aSide != bSide)
                {
                    return aSide ? 1 : -1;
                }

                return new FileInfo(b).Length.CompareTo(new FileInfo(a).Length);
            });

            return files.Length > 0 ? files[0] : null;
        }

        public static bool CanCrossConvert(ConversionJob_Office.ApplicationName sourceApplication, ConversionJob_Office.ApplicationName destinationApplication)
        {
            return IsLibreOfficeAvailable ||
                (IsMicrosoftOfficeAvailable(sourceApplication) && IsMicrosoftOfficeAvailable(destinationApplication));
        }

        public static string GetCrossUnavailableReason(ConversionJob_Office.ApplicationName sourceApplication, ConversionJob_Office.ApplicationName destinationApplication)
        {
            if (IsMicrosoftOfficeAvailable(sourceApplication) && !IsMicrosoftOfficeAvailable(destinationApplication))
            {
                return $"{GetDisplayName(destinationApplication)} veya LibreOffice kurulu değil";
            }

            if (IsMicrosoftOfficeAvailable(destinationApplication) && !IsMicrosoftOfficeAvailable(sourceApplication))
            {
                return $"{GetDisplayName(sourceApplication)} veya LibreOffice kurulu değil";
            }

            return $"{GetDisplayName(sourceApplication)} ve {GetDisplayName(destinationApplication)} veya LibreOffice kurulu değil";
        }

                public static bool MicrosoftOfficeSupports(ConversionJob_Office.ApplicationName application, string targetExtension)
        {
            switch (application)
            {
                case ConversionJob_Office.ApplicationName.Word:
                    return targetExtension != "epub";
                case ConversionJob_Office.ApplicationName.Excel:
                case ConversionJob_Office.ApplicationName.PowerPoint:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>
        /// Belgeyi Office uygulamasıyla açıp başka bir biçimde kaydeder (docx, doc, odt, rtf, txt, html, epub, xlsx, xls, ods, csv, pptx, ppt, odp, pdf).
        /// Önce Microsoft Office, olmazsa LibreOffice. application: belgeyi açacak uygulama (HTML için Word).
        /// </summary>
        public static void ConvertToFormat(ConversionJob_Office.ApplicationName application, string inputPath, string outputPath, string targetExtension, Action<string> reportState = null)
        {
            string microsoftError = null;
            string target = targetExtension.ToUpperInvariant();
            if (MicrosoftOfficeSupports(application, targetExtension) && IsMicrosoftOfficeAvailable(application))
            {
                try
                {
                    reportState?.Invoke($"{GetDisplayName(application)} ile {target} olarak kaydediliyor");
                    ConvertWithMicrosoftOffice(application, inputPath, outputPath, targetExtension);
                    if (File.Exists(outputPath))
                    {
                        return;
                    }

                    microsoftError = $"Office {target} dosyası oluşturmadı";
                }
                catch (Exception exception)
                {
                    microsoftError = Unwrap(exception).Message;
                    Debug.Log($"{GetDisplayName(application)} ile kaydetme başarısız: {exception}");
                }
            }

            if (IsLibreOfficeAvailable)
            {
                reportState?.Invoke($"LibreOffice ile {target} olarak kaydediliyor");
                string inputExtension = Path.GetExtension(inputPath).TrimStart('.').ToLowerInvariant();
                ConvertWithLibreOffice(inputPath, outputPath, GetLibreOfficeFilter(application, targetExtension), GetLibreOfficeInputFilter(application, inputExtension, inputPath));
                return;
            }

            if (microsoftError != null)
            {
                throw new Exception($"{GetDisplayName(application)} belgeyi {target} olarak kaydedemedi: {microsoftError}");
            }

            if (!MicrosoftOfficeSupports(application, targetExtension))
            {
                throw new Exception($"{target} için LibreOffice gerekir (ücretsiz)");
            }

            throw new Exception(GetUnavailableReason(application) + ". Ücretsiz LibreOffice kurabilirsiniz.");
        }

        private static string GetLibreOfficeFilter(ConversionJob_Office.ApplicationName application, string targetExtension)
        {
            switch (targetExtension)
            {
                case "docx": return "docx:MS Word 2007 XML";
                case "doc": return "doc:MS Word 97";
                case "odt": return "odt:writer8";
                case "rtf": return "rtf:Rich Text Format";
                case "txt": return "txt:Text (encoded):UTF8";
                case "epub": return "epub:EPUB";
                case "html":
                    if (application == ConversionJob_Office.ApplicationName.Excel) return "html:HTML (StarCalc)";
                    if (application == ConversionJob_Office.ApplicationName.PowerPoint) return "html:HTML (StarImpress)";
                    return "html:XHTML Writer File:UTF8";
                case "xlsx": return "xlsx:Calc MS Excel 2007 XML";
                case "xls": return "xls:MS Excel 97";
                case "ods": return "ods:calc8";
                case "csv": return "csv:Text - txt - csv (StarCalc):44,34,76,1";
                case "pptx": return "pptx:Impress MS PowerPoint 2007 XML";
                case "ppt": return "ppt:MS PowerPoint 97";
                case "odp": return "odp:impress8";
                default: return targetExtension;
            }
        }

        private static string GetLibreOfficeInputFilter(ConversionJob_Office.ApplicationName application, string inputExtension, string inputPath)
        {
            switch (inputExtension)
            {
                case "htm":
                case "html":
                    if (application == ConversionJob_Office.ApplicationName.Excel) return "HTML (StarCalc)";
                    if (application == ConversionJob_Office.ApplicationName.PowerPoint) return "HTML (StarImpress)";
                    return "HTML (StarWriter)";
                case "txt":
                    return "Text (encoded):UTF8";
                case "csv":
                    return "Text - txt - csv (StarCalc):" + (DetectCsvSeparator(inputPath) == ';' ? "59" : "44") + ",34,76,1";
                default:
                    return null;
            }
        }

        public static char DetectCsvSeparator(string path)
        {
            try
            {
                using (StreamReader reader = new StreamReader(path, true))
                {
                    string line = reader.ReadLine() ?? string.Empty;
                    int semicolons = line.Count(c => c == ';');
                    int commas = line.Count(c => c == ',');
                    int tabs = line.Count(c => c == '\t');
                    if (tabs > semicolons && tabs > commas)
                    {
                        return '\t';
                    }

                    return semicolons > commas ? ';' : ',';
                }
            }
            catch
            {
                return ',';
            }
        }

        private static void SaveWord(dynamic document, string outputPath, string targetExtension)
        {
            switch (targetExtension)
            {
                case "txt":
                    document.SaveAs(FileName: outputPath, FileFormat: 2, Encoding: 65001); // wdFormatText, UTF-8
                    return;
                case "docx": document.SaveAs(outputPath, 16); return;  // wdFormatDocumentDefault
                case "doc": document.SaveAs(outputPath, 0); return;    // wdFormatDocument (97-2003)
                case "rtf": document.SaveAs(outputPath, 6); return;    // wdFormatRTF
                case "odt": document.SaveAs(outputPath, 23); return;   // wdFormatOpenDocumentText (2007 SP2+)
                case "html": document.SaveAs(outputPath, 10); return;  // wdFormatFilteredHTML
                default: throw new Exception($"Word {targetExtension.ToUpperInvariant()} olarak kaydedemez");
            }
        }

        private static dynamic OpenWorkbook(dynamic app, string inputPath)
        {
            if (!string.Equals(Path.GetExtension(inputPath), ".csv", StringComparison.OrdinalIgnoreCase))
            {
                return app.Workbooks.Open(inputPath, 0, true); // UpdateLinks=0, ReadOnly
            }

            // Türkçe Windows'ta Excel CSV'yi ';' ile bekler; ayırıcıyı ve UTF-8'i kendimiz bildiriyoruz.
            // Excel .csv uzantısında OpenText ayarlarını yok saydığı için .txt kopyasıyla açılır.
            string tempText = Path.Combine(Path.GetTempPath(), "SakCevirici-" + Guid.NewGuid().ToString("N") + ".txt");
            File.Copy(inputPath, tempText, true);
            char separator = DetectCsvSeparator(inputPath);
            app.Workbooks.OpenText(
                Filename: tempText,
                Origin: 65001,
                StartRow: 1,
                DataType: 1,              // xlDelimited
                TextQualifier: 1,         // xlTextQualifierDoubleQuote
                ConsecutiveDelimiter: false,
                Tab: separator == '\t',
                Semicolon: separator == ';',
                Comma: separator == ',',
                Space: false,
                Other: false,
                Local: false);
            return app.ActiveWorkbook;
        }

        private static void SaveExcel(dynamic workbook, string outputPath, string targetExtension)
        {
            switch (targetExtension)
            {
                case "xlsx": workbook.SaveAs(outputPath, 51); return; // xlOpenXMLWorkbook
                case "xls": workbook.SaveAs(outputPath, 56); return;  // xlExcel8
                case "ods": workbook.SaveAs(outputPath, 60); return;  // xlOpenDocumentSpreadsheet
                case "html": workbook.SaveAs(outputPath, 44); return; // xlHtml
                case "csv":
                    try
                    {
                        workbook.SaveAs(outputPath, 62); // xlCSVUTF8 (Excel 2016+)
                    }
                    catch (Exception exception)
                    {
                        Debug.Log($"UTF-8 CSV desteklenmiyor, klasik CSV: {exception.Message}");
                        workbook.SaveAs(outputPath, 6); // xlCSV
                    }

                    return;
                default: throw new Exception($"Excel {targetExtension.ToUpperInvariant()} olarak kaydedemez");
            }
        }

        private static int GetPowerPointFormat(string targetExtension)
        {
            switch (targetExtension)
            {
                case "pdf": return 32;  // ppSaveAsPDF
                case "pptx": return 24; // ppSaveAsOpenXMLPresentation
                case "ppt": return 1;   // ppSaveAsPresentation
                case "odp": return 35;  // ppSaveAsOpenDocumentPresentation
                case "html": return 12; // ppSaveAsHTML
                default: throw new Exception($"PowerPoint {targetExtension.ToUpperInvariant()} olarak kaydedemez");
            }
        }

        private static Exception Unwrap(Exception exception)
        {
            while (exception is System.Reflection.TargetInvocationException && exception.InnerException != null)
            {
                exception = exception.InnerException;
            }

            return exception;
        }

        private static void ConvertWithMicrosoftOffice(ConversionJob_Office.ApplicationName application, string inputPath, string outputPdfPath, string targetExtension)
        {
            Type type = Type.GetTypeFromProgID(GetProgId(application), true);
            dynamic app = null;
            bool quit = true;
            try
            {
                // Süreç dışı (LocalServer) COM sunucusu: Office 32 bit de olsa 64 bit de olsa çalışır.
                app = Activator.CreateInstance(type);
                switch (application)
                {
                    case ConversionJob_Office.ApplicationName.Word:
                        quit = ConvertWord(app, inputPath, outputPdfPath, targetExtension);
                        break;

                    case ConversionJob_Office.ApplicationName.Excel:
                        quit = ConvertExcel(app, inputPath, outputPdfPath, targetExtension);
                        break;

                    case ConversionJob_Office.ApplicationName.PowerPoint:
                        quit = ConvertPowerPoint(app, inputPath, outputPdfPath, targetExtension);
                        break;
                }
            }
            finally
            {
                if (app != null)
                {
                    if (quit)
                    {
                        try
                        {
                            app.Quit();
                        }
                        catch (Exception exception)
                        {
                            Debug.Log($"Office kapatılamadı: {exception.Message}");
                        }
                    }

                    try
                    {
                        Marshal.FinalReleaseComObject((object)app);
                    }
                    catch
                    {
                    }
                }

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private static bool ConvertWord(dynamic app, string inputPath, string outputPdfPath, string targetExtension)
        {
            int openedBefore = 0;
            try { openedBefore = (int)app.Documents.Count; } catch { }
            try { app.Visible = false; } catch { }
            try { app.DisplayAlerts = 0; } catch { } // wdAlertsNone
            try { app.AutomationSecurity = 3; } catch { } // msoAutomationSecurityForceDisable (makro çalışmasın)

            object missing = Type.Missing;
            dynamic document = app.Documents.Open(inputPath, false, true, false); // ConfirmConversions, ReadOnly, AddToRecentFiles
            try
            {
                if (targetExtension != "pdf")
                {
                    SaveWord(document, outputPdfPath, targetExtension);
                }
                else try
                {
                    document.ExportAsFixedFormat(outputPdfPath, 17); // wdExportFormatPDF (Office 2007 SP2+ / 2010+)
                }
                catch (Exception exportException)
                {
                    Debug.Log($"Word ExportAsFixedFormat başarısız, SaveAs deneniyor: {exportException.Message}");
                    document.SaveAs(outputPdfPath, 17); // wdFormatPDF (2007 + PDF eklentisi)
                }
            }
            finally
            {
                try { document.Close(0); } catch { } // wdDoNotSaveChanges
                try { Marshal.FinalReleaseComObject((object)document); } catch { }
            }

            return openedBefore == 0;
        }

        private static bool ConvertExcel(dynamic app, string inputPath, string outputPdfPath, string targetExtension)
        {
            int openedBefore = 0;
            try { openedBefore = (int)app.Workbooks.Count; } catch { }
            try { app.Visible = false; } catch { }
            try { app.DisplayAlerts = false; } catch { }
            try { app.AutomationSecurity = 3; } catch { }

            dynamic workbook = OpenWorkbook(app, inputPath);
            try
            {
                if (targetExtension != "pdf")
                {
                    SaveExcel(workbook, outputPdfPath, targetExtension);
                }
                else
                {
                    workbook.ExportAsFixedFormat(0, outputPdfPath); // xlTypePDF
                }
            }
            finally
            {
                try { workbook.Close(false); } catch { }
                try { Marshal.FinalReleaseComObject((object)workbook); } catch { }
            }

            return openedBefore == 0;
        }

        private static bool ConvertPowerPoint(dynamic app, string inputPath, string outputPdfPath, string targetExtension)
        {
            int openedBefore = 0;
            try { openedBefore = (int)app.Presentations.Count; } catch { }
            try { app.DisplayAlerts = 1; } catch { } // ppAlertsNone
            try { app.AutomationSecurity = 3; } catch { }

            // ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoFalse(0): pencere açmadan.
            dynamic presentation = app.Presentations.Open(inputPath, -1, 0, 0);
            try
            {
                presentation.SaveAs(outputPdfPath, GetPowerPointFormat(targetExtension)); // pdf: ppSaveAsPDF (32)
            }
            finally
            {
                try { presentation.Close(); } catch { }
                try { Marshal.FinalReleaseComObject((object)presentation); } catch { }
            }

            // PowerPoint tek örnekli çalışır: kullanıcının açık sunumu varsa uygulamayı kapatma.
            return openedBefore == 0;
        }

        private static void ConvertWithLibreOffice(string inputPath, string outputPdfPath, string filter, string inputFilter)
        {
            string targetExtension = filter.Split(':')[0];
            string soffice = LibreOfficePath;
            string consoleLauncher = Path.Combine(Path.GetDirectoryName(soffice), "soffice.com");
            if (File.Exists(consoleLauncher))
            {
                // soffice.com dönüştürme bitene kadar bekler.
                soffice = consoleLauncher;
            }

            string workFolder = Path.Combine(Path.GetTempPath(), "SakCevirici-lo-" + Guid.NewGuid().ToString("N"));
            string outFolder = Path.Combine(workFolder, "out");
            string profileFolder = Path.Combine(workFolder, "profile");
            Directory.CreateDirectory(outFolder);
            Directory.CreateDirectory(profileFolder);

            try
            {
                // Dosya adındaki Türkçe karakter/boşluk sorunlarından kaçınmak için kopyasıyla çalış.
                string extension = Path.GetExtension(inputPath);
                string tempInput = Path.Combine(workFolder, "belge" + extension);
                File.Copy(inputPath, tempInput, true);

                string profileUri = new Uri(profileFolder + Path.DirectorySeparatorChar).AbsoluteUri;
                ProcessStartInfo startInfo = new ProcessStartInfo(soffice)
                {
                    Arguments = $"-env:UserInstallation={profileUri} --headless --norestore --nologo --nodefault --nolockcheck {(inputFilter != null ? "\"--infilter=" + inputFilter + "\" " : string.Empty)}--convert-to \"{filter}\" --outdir \"{outFolder}\" \"{tempInput}\"",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    WorkingDirectory = workFolder,
                };

                Debug.Log($"LibreOffice: {soffice} {startInfo.Arguments}");
                using (Process process = Process.Start(startInfo))
                {
                    string stdout = process.StandardOutput.ReadToEndAsync().Result;
                    if (!process.WaitForExit(5 * 60 * 1000))
                    {
                        try { process.Kill(); } catch { }
                        throw new Exception("LibreOffice 5 dakika içinde yanıt vermedi");
                    }

                    Debug.Log($"LibreOffice çıkış kodu {process.ExitCode}: {stdout} {process.StandardError.ReadToEnd()}");
                }

                string produced = Path.Combine(outFolder, "belge." + targetExtension);
                for (int wait = 0; wait < 30 && !File.Exists(produced); wait++)
                {
                    System.Threading.Thread.Sleep(1000);
                }

                if (!File.Exists(produced))
                {
                    throw new Exception($"LibreOffice {targetExtension.ToUpperInvariant()} dosyası oluşturmadı");
                }

                if (File.Exists(outputPdfPath))
                {
                    File.Delete(outputPdfPath);
                }

                File.Move(produced, outputPdfPath);
            }
            finally
            {
                try { Directory.Delete(workFolder, true); } catch { }
            }
        }

        private static string FindLibreOffice()
        {
            try
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (RegistryKey key = baseKey.OpenSubKey(@"SOFTWARE\LibreOffice\UNO\InstallPath"))
                    {
                        string folder = key?.GetValue(string.Empty) as string;
                        if (!string.IsNullOrEmpty(folder))
                        {
                            string candidate = Path.Combine(folder, "soffice.exe");
                            if (File.Exists(candidate))
                            {
                                return candidate;
                            }
                        }
                    }
                }
            }
            catch (Exception exception)
            {
                Debug.Log($"LibreOffice kayıt defterinde aranamadı: {exception.Message}");
            }

            foreach (string root in new[] { Environment.GetEnvironmentVariable("ProgramW6432"), Environment.GetEnvironmentVariable("ProgramFiles"), Environment.GetEnvironmentVariable("ProgramFiles(x86)") })
            {
                if (string.IsNullOrEmpty(root))
                {
                    continue;
                }

                foreach (string name in new[] { "LibreOffice", "LibreOffice 7", "LibreOffice 24", "LibreOffice 25", "OpenOffice 4" })
                {
                    string candidate = Path.Combine(root, name, "program", "soffice.exe");
                    if (File.Exists(candidate))
                    {
                        return candidate;
                    }
                }
            }

            return null;
        }
    }
}
