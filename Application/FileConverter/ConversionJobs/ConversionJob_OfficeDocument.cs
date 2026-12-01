// <copyright file="ConversionJob_OfficeDocument.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.ConversionJobs
{
    using System;
    using System.IO;
    using System.Threading.Tasks;

    using FileConverter.Diagnostics;

    /// <summary>
    /// Şak Çevirici: Word / Excel / PowerPoint (ve OpenDocument) belgelerini PDF'e ya da (PDF üzerinden) görsele çevirir.
    /// Microsoft Office'in tüm sürümleri late-bound COM ile, yoksa LibreOffice kullanılır.
    /// </summary>
    public class ConversionJob_OfficeDocument : ConversionJob
    {
        private string intermediateFilePath;
        private ConversionJob pdf2ImageConversionJob;

        public ConversionJob_OfficeDocument() : base()
        {
        }

        public ConversionJob_OfficeDocument(ConversionPreset conversionPreset, string inputFilePath) : base(conversionPreset, inputFilePath)
        {
        }

        protected override bool IsCancelable() => false;

        protected override void Initialize()
        {
            base.Initialize();

            ConversionJob_Office.ApplicationName application = OfficeAutomation.GetApplication(Path.GetExtension(this.InputFilePath));
            if (!OfficeAutomation.CanConvert(application))
            {
                this.ConversionFailed(OfficeAutomation.GetUnavailableReason(application) + ". Microsoft Office ya da ücretsiz LibreOffice kurun.");
                return;
            }

            if (this.ConversionPreset.OutputType == OutputType.Pdf)
            {
                this.intermediateFilePath = this.OutputFilePath;
            }
            else
            {
                string fileName = Path.GetFileNameWithoutExtension(this.InputFilePath);
                this.intermediateFilePath = PathHelpers.GenerateUniquePath(Path.Combine(Path.GetTempPath(), fileName + ".pdf"));
            }
        }

        protected override void Convert()
        {
            this.UserState = Properties.Resources.ConversionStateReadDocument;
            this.Progress = 0.05f;

            OfficeAutomation.ConvertToPdf(this.InputFilePath, this.intermediateFilePath, state => this.UserState = state);

            if (!File.Exists(this.intermediateFilePath))
            {
                this.ConversionFailed(Properties.Resources.ErrorCantFindOutputFiles);
                return;
            }

            if (this.ConversionPreset.OutputType == OutputType.Pdf)
            {
                this.Progress = 1f;
                return;
            }

            try
            {
                ConversionPreset intermediatePreset = new ConversionPreset("Pdf to image", this.ConversionPreset, "pdf");
                this.pdf2ImageConversionJob = ConversionJobFactory.Create(intermediatePreset, this.intermediateFilePath);
                this.pdf2ImageConversionJob.PrepareConversion(this.GenerateImageOutputPaths());
                if (this.pdf2ImageConversionJob.State == ConversionState.Failed)
                {
                    this.ConversionFailed(this.pdf2ImageConversionJob.ErrorMessage);
                    return;
                }

                Task updateProgress = this.UpdateProgress();
                this.pdf2ImageConversionJob.StartConversion();
                if (this.pdf2ImageConversionJob.State != ConversionState.Done)
                {
                    this.ConversionFailed(this.pdf2ImageConversionJob.ErrorMessage);
                    return;
                }

                updateProgress.Wait();
            }
            finally
            {
                try
                {
                    File.Delete(this.intermediateFilePath);
                }
                catch (Exception exception)
                {
                    Debug.Log($"Ara dosya silinemedi: {exception.Message}");
                }
            }
        }

        private string[] GenerateImageOutputPaths()
        {
            // Her sayfa için ayrı görsel: belge adı + sayfa numarası, orijinal klasöre.
            int pageCount = 1;
            try
            {
                using (UglyToad.PdfPig.PdfDocument pdf = UglyToad.PdfPig.PdfDocument.Open(this.intermediateFilePath))
                {
                    pageCount = Math.Max(1, pdf.NumberOfPages);
                }
            }
            catch (Exception exception)
            {
                Debug.Log($"PDF sayfa sayısı okunamadı: {exception.Message}");
            }

            if (pageCount == 1)
            {
                return new[] { this.OutputFilePath };
            }

            string[] paths = new string[pageCount];
            for (int index = 0; index < pageCount; index++)
            {
                string path = this.ConversionPreset.GenerateOutputFilePath(this.InputFilePath, index + 1, pageCount);
                paths[index] = PathHelpers.GenerateUniquePath(path, paths);
            }

            return paths;
        }

        private async Task UpdateProgress()
        {
            while (this.pdf2ImageConversionJob.State != ConversionState.Done &&
                   this.pdf2ImageConversionJob.State != ConversionState.Failed)
            {
                if (this.pdf2ImageConversionJob.State == ConversionState.InProgress)
                {
                    this.Progress = this.pdf2ImageConversionJob.Progress;
                    this.UserState = this.pdf2ImageConversionJob.UserState;
                }

                await Task.Delay(40);
            }
        }
    }
}
