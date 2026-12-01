// <copyright file="ConversionJob_Custom.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.ConversionJobs
{
    using System;
    using System.Collections.Generic;

    /// <summary>
    /// Şak Çevirici 1.3: çıktı yolu ve dönüştürme adımı dışarıdan verilen genel iş.
    /// Yeni biçimlerin (Office kaydet, PDF araçları, Markdown, EPUB, ZIP, ek ses/video) hepsi bunu kullanır.
    /// </summary>
    public class ConversionJob_Custom : ConversionJob
    {
        private readonly Func<string, string[]> outputPaths;
        private readonly Action<ConversionJob_Custom> work;

        public ConversionJob_Custom() : base()
        {
        }

        public ConversionJob_Custom(string label, string inputFilePath, Func<string, string[]> outputPaths, Action<ConversionJob_Custom> work)
            : base(new ConversionPreset(label, OutputType.Pdf, "pdf"), inputFilePath)
        {
            this.outputPaths = outputPaths;
            this.work = work;
        }

        /// <summary>Birden çok girdiyle çalışan işler için (ör. ZIP oluştur).</summary>
        public IList<string> InputFiles { get; set; }

        public string[] AllOutputPaths => this.OutputFilePaths;

        protected override bool SkipInputCompatibilityCheck => true;

        public void Report(string state, float progress)
        {
            if (state != null)
            {
                this.UserState = state;
            }

            if (progress >= 0)
            {
                this.Progress = progress;
            }
        }

        protected override string[] GetPredefinedOutputFilePaths()
        {
            return this.outputPaths(this.InputFilePath);
        }

        protected override void Convert()
        {
            this.UserState = Properties.Resources.ConversionStateConversion;
            this.work(this);
        }
    }
}
