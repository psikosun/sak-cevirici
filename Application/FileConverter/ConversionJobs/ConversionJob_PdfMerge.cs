// <copyright file="ConversionJob_PdfMerge.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.ConversionJobs
{
    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.Linq;

    using FileConverter.Diagnostics;
    using ImageMagick;
    using UglyToad.PdfPig.Core;
    using UglyToad.PdfPig.Writer;

    /// <summary>
    /// Şak Çevirici: birden çok PDF ve görseli tek bir PDF'te birleştirir.
    /// </summary>
    public class ConversionJob_PdfMerge : ConversionJob
    {
        private readonly List<string> inputFiles;

        public ConversionJob_PdfMerge() : base()
        {
        }

        public ConversionJob_PdfMerge(ConversionPreset conversionPreset, IEnumerable<string> inputFiles)
            : base(conversionPreset, SortFiles(inputFiles).First())
        {
            this.inputFiles = SortFiles(inputFiles);
        }

        public static List<string> SortFiles(IEnumerable<string> files)
        {
            return files.Where(f => !string.IsNullOrEmpty(f))
                        .OrderBy(f => f, new NaturalComparer())
                        .ToList();
        }

        protected override string[] GetPredefinedOutputFilePaths()
        {
            string first = this.inputFiles[0];
            string folder = Path.GetDirectoryName(first);
            string name = Path.GetFileNameWithoutExtension(first) + " - birleştirilmiş.pdf";
            return new[] { PathHelpers.GenerateUniquePath(Path.Combine(folder, name)) };
        }

        protected override void Convert()
        {
            List<string> temporaryFiles = new List<string>();
            try
            {
                List<string> pdfParts = new List<string>();
                for (int index = 0; index < this.inputFiles.Count; index++)
                {
                    string file = this.inputFiles[index];
                    this.UserState = $"{index + 1}/{this.inputFiles.Count}: {Path.GetFileName(file)}";
                    if (string.Equals(Path.GetExtension(file), ".pdf", StringComparison.OrdinalIgnoreCase))
                    {
                        pdfParts.Add(file);
                    }
                    else
                    {
                        string tempPdf = Path.Combine(Path.GetTempPath(), "SakCevirici-" + Guid.NewGuid().ToString("N") + ".pdf");
                        File.WriteAllBytes(tempPdf, ImagesToPdf(file));
                        temporaryFiles.Add(tempPdf);
                        pdfParts.Add(tempPdf);
                    }

                    this.Progress = (index + 1f) / (this.inputFiles.Count + 1f);
                }

                this.UserState = Properties.Resources.ConversionStateConversion;
                Debug.Log($"Merge {pdfParts.Count} pdf parts into {this.OutputFilePath}.");
                byte[] merged = PdfMerger.Merge(pdfParts.ToArray());
                File.WriteAllBytes(this.OutputFilePath, merged);
            }
            finally
            {
                foreach (string temp in temporaryFiles)
                {
                    try
                    {
                        File.Delete(temp);
                    }
                    catch
                    {
                    }
                }
            }
        }

        public static byte[] ImagesToPdf(string imagePath)
        {
            PdfDocumentBuilder builder = new PdfDocumentBuilder();
            using (MagickImageCollection frames = new MagickImageCollection(imagePath))
            {
                foreach (MagickImage frame in frames.Cast<MagickImage>())
                {
                    frame.AutoOrient();
                    frame.BackgroundColor = MagickColors.White;
                    frame.Alpha(AlphaOption.Remove);
                    if (frame.ColorSpace == ColorSpace.CMYK)
                    {
                        frame.TransformColorSpace(ColorProfiles.SRGB);
                    }

                    frame.Format = MagickFormat.Jpeg;
                    frame.Quality = 92;
                    byte[] jpeg = frame.ToByteArray();

                    // A4 sayfaya en-boy oranını koruyarak sığdır.
                    bool landscape = frame.Width > frame.Height;
                    double pageWidth = landscape ? 842 : 595;
                    double pageHeight = landscape ? 595 : 842;
                    double margin = 18;
                    double scale = Math.Min((pageWidth - 2 * margin) / frame.Width, (pageHeight - 2 * margin) / frame.Height);
                    double width = frame.Width * scale;
                    double height = frame.Height * scale;
                    double x = (pageWidth - width) / 2;
                    double y = (pageHeight - height) / 2;

                    PdfPageBuilder page = builder.AddPage(pageWidth, pageHeight);
                    page.AddJpeg(jpeg, new PdfRectangle(x, y, x + width, y + height));
                }
            }

            return builder.Build();
        }

        private class NaturalComparer : IComparer<string>
        {
            public int Compare(string a, string b)
            {
                return StrCmpLogicalW(a ?? string.Empty, b ?? string.Empty);
            }

            [System.Runtime.InteropServices.DllImport("shlwapi.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
            private static extern int StrCmpLogicalW(string x, string y);
        }
    }
}
