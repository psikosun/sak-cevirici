// <copyright file="OfficeAutomation.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.ConversionJobs
{
    using System;
    using System.Diagnostics;
    using System.IO;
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
                    ConvertWithMicrosoftOffice(application, inputPath, outputPdfPath);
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
                ConvertWithLibreOffice(inputPath, outputPdfPath);
                return;
            }

            if (microsoftError != null)
            {
                throw new Exception($"{GetDisplayName(application)} belgeyi PDF'e aktaramadı: {microsoftError}");
            }

            throw new Exception(GetUnavailableReason(application) + ". Office belgelerini çevirmek için Microsoft Office ya da ücretsiz LibreOffice kurun.");
        }

        private static Exception Unwrap(Exception exception)
        {
            while (exception is System.Reflection.TargetInvocationException && exception.InnerException != null)
            {
                exception = exception.InnerException;
            }

            return exception;
        }

        private static void ConvertWithMicrosoftOffice(ConversionJob_Office.ApplicationName application, string inputPath, string outputPdfPath)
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
                        quit = ConvertWord(app, inputPath, outputPdfPath);
                        break;

                    case ConversionJob_Office.ApplicationName.Excel:
                        quit = ConvertExcel(app, inputPath, outputPdfPath);
                        break;

                    case ConversionJob_Office.ApplicationName.PowerPoint:
                        quit = ConvertPowerPoint(app, inputPath, outputPdfPath);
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

        private static bool ConvertWord(dynamic app, string inputPath, string outputPdfPath)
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
                try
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

        private static bool ConvertExcel(dynamic app, string inputPath, string outputPdfPath)
        {
            int openedBefore = 0;
            try { openedBefore = (int)app.Workbooks.Count; } catch { }
            try { app.Visible = false; } catch { }
            try { app.DisplayAlerts = false; } catch { }
            try { app.AutomationSecurity = 3; } catch { }

            dynamic workbook = app.Workbooks.Open(inputPath, 0, true); // UpdateLinks=0, ReadOnly
            try
            {
                workbook.ExportAsFixedFormat(0, outputPdfPath); // xlTypePDF
            }
            finally
            {
                try { workbook.Close(false); } catch { }
                try { Marshal.FinalReleaseComObject((object)workbook); } catch { }
            }

            return openedBefore == 0;
        }

        private static bool ConvertPowerPoint(dynamic app, string inputPath, string outputPdfPath)
        {
            int openedBefore = 0;
            try { openedBefore = (int)app.Presentations.Count; } catch { }
            try { app.DisplayAlerts = 1; } catch { } // ppAlertsNone
            try { app.AutomationSecurity = 3; } catch { }

            // ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoFalse(0): pencere açmadan.
            dynamic presentation = app.Presentations.Open(inputPath, -1, 0, 0);
            try
            {
                presentation.SaveAs(outputPdfPath, 32); // ppSaveAsPDF
            }
            finally
            {
                try { presentation.Close(); } catch { }
                try { Marshal.FinalReleaseComObject((object)presentation); } catch { }
            }

            // PowerPoint tek örnekli çalışır: kullanıcının açık sunumu varsa uygulamayı kapatma.
            return openedBefore == 0;
        }

        private static void ConvertWithLibreOffice(string inputPath, string outputPdfPath)
        {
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
                    Arguments = $"-env:UserInstallation={profileUri} --headless --norestore --nologo --nodefault --nolockcheck --convert-to pdf --outdir \"{outFolder}\" \"{tempInput}\"",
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

                string produced = Path.Combine(outFolder, "belge.pdf");
                for (int wait = 0; wait < 30 && !File.Exists(produced); wait++)
                {
                    System.Threading.Thread.Sleep(1000);
                }

                if (!File.Exists(produced))
                {
                    throw new Exception("LibreOffice PDF dosyası oluşturmadı");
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
