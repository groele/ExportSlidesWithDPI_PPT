using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using ExportSlidesWithDPIDoing.Models;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace ExportSlidesWithDPIDoing.Services
{
    public sealed class PdfExportResult
    {
        public List<int> CropSkippedSlides { get; private set; }
        public Dictionary<int, string> PageOutputPaths { get; private set; }
        public List<int> SkippedSlides { get; private set; }
        public List<int> FailedSlides { get; private set; }
        public string FirstFailureMessage { get; set; }
        public string UnmergedNote { get; set; }
        public string LastOutputPath { get; internal set; }
        public Dictionary<int, string> FailureMessages { get; private set; }

        public PdfExportResult()
        {
            CropSkippedSlides = new List<int>();
            PageOutputPaths = new Dictionary<int, string>();
            SkippedSlides = new List<int>();
            FailedSlides = new List<int>();
            FailureMessages = new Dictionary<int, string>();
        }
    }

    public static class VectorPdfService
    {
        private sealed class PdfPageCountException : IOException
        {
            public PdfPageCountException(string message) : base(message) { }
        }

        internal sealed class PrintRestoreException : InvalidOperationException
        {
            public PrintRestoreException(Exception error)
                : base("未能恢复 PowerPoint 打印设置。请检查原文稿的打印范围及隐藏页选项。", error) { }
        }

        public static void VerifyPdfPageCount(string path, int expected)
        {
            OutputFileService.VerifyOutputFile(path);
            using (var doc = PdfReader.Open(path, PdfDocumentOpenMode.Import))
            {
                if (expected <= 0 || doc.PageCount != expected)
                    throw new PdfPageCountException(string.Format(
                        "PDF 页数不符，预期 {0} 页，实际 {1} 页。请检查隐藏页，未覆盖目标文件。", expected, doc.PageCount));
            }
        }

        public static PdfRectangle ComputeCroppedPdfBox(PdfRectangle originalBox, NormalizedRect normalizedBounds, double marginPoints)
        {
            if (originalBox == null)
                throw new ArgumentNullException("originalBox");

            if (normalizedBounds.IsEmpty)
                return originalBox;

            double baseX = originalBox.X1;
            double baseY = originalBox.Y1;
            double pageW = originalBox.Width;
            double pageH = originalBox.Height;

            if (pageW <= 0.0 || pageH <= 0.0)
                return originalBox;

            double safeMargin = Math.Max(0.0, marginPoints);

            double x0 = baseX + normalizedBounds.Left * pageW - safeMargin;
            double x1 = baseX + normalizedBounds.Right * pageW + safeMargin;
            double y0 = baseY + (1.0 - normalizedBounds.Bottom) * pageH - safeMargin;
            double y1 = baseY + (1.0 - normalizedBounds.Top) * pageH + safeMargin;

            x0 = Clamp(x0, originalBox.X1, originalBox.X2);
            x1 = Clamp(x1, originalBox.X1, originalBox.X2);
            y0 = Clamp(y0, originalBox.Y1, originalBox.Y2);
            y1 = Clamp(y1, originalBox.Y1, originalBox.Y2);

            if (x1 > x0 + 1.0 && y1 > y0 + 1.0)
                return new PdfRectangle(new XPoint(x0, y0), new XPoint(x1, y1));

            return originalBox;
        }

        public static void ApplyVectorCropToPdfFile(string inputPdfPath, string outputPdfPath, IList<NormalizedRect> perPageBounds, double marginPoints)
        {
            if (string.IsNullOrWhiteSpace(inputPdfPath))
                throw new ArgumentException("输入 PDF 路径不能为空。", "inputPdfPath");
            if (string.IsNullOrWhiteSpace(outputPdfPath))
                throw new ArgumentException("输出 PDF 路径不能为空。", "outputPdfPath");

            using (PdfDocument inputDocument = PdfReader.Open(inputPdfPath, PdfDocumentOpenMode.Import))
            using (var outputDocument = new PdfDocument())
            {
                for (int i = 0; i < inputDocument.PageCount; i++)
                {
                    PdfPage page = outputDocument.AddPage(inputDocument.Pages[i]);
                    if (perPageBounds != null && i < perPageBounds.Count && !perPageBounds[i].IsEmpty)
                    {
                        ApplyCropBoxToPage(page, perPageBounds[i], marginPoints);
                    }
                }

                outputDocument.Save(outputPdfPath);
            }
        }

        /// <summary>
        /// Exports a single slide strictly as a native vector PDF (never rasterizing) so downstream
        /// SVG/EPS transcoders (Poppler/Inkscape/Ghostscript) never receive a bitmap-backed PDF.
        /// If PdfSharp fails to rewrite the page box on a complex PDF 1.7 stream, leaves the raw
        /// vector PDF intact and returns uncroppedVectorFallback=true so the CLI transcoder can crop directly.
        /// </summary>
        public static void ExportSingleSlideStrictVectorPdf(
            PowerPoint.Presentation pres,
            int slideNumber,
            ExportOptions options,
            string outputPdfPath,
            out NormalizedRect detectedBounds,
            out bool needsExternalCrop)
        {
            detectedBounds = NormalizedRect.Empty;
            needsExternalCrop = false;

            if (!options.CropWhiteSpace)
            {
                ExportRangeAsVectorPdf(pres, Tuple.Create(slideNumber, slideNumber), outputPdfPath);
                VerifyPdfPageCount(outputPdfPath, 1);
                return;
            }

            detectedBounds = ProbeSlideNormalizedBounds(pres, slideNumber);
            if (detectedBounds.IsEmpty)
            {
                ExportRangeAsVectorPdf(pres, Tuple.Create(slideNumber, slideNumber), outputPdfPath);
                VerifyPdfPageCount(outputPdfPath, 1);
                return;
            }

            using (var rawPdfTemp = new OutputFileService.TempFile("pdf"))
            {
                ExportRangeAsVectorPdf(pres, Tuple.Create(slideNumber, slideNumber), rawPdfTemp.Path);
                VerifyPdfPageCount(rawPdfTemp.Path, 1);
                try
                {
                    ApplyVectorCropToPdfFile(
                        rawPdfTemp.Path,
                        outputPdfPath,
                        new List<NormalizedRect> { detectedBounds },
                        options.MarginPoints);
                    VerifyPdfPageCount(outputPdfPath, 1);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PdfSharp 矢量框改写失败，保留原生未裁切矢量 PDF 交由转码器处理：" + ex);
                    OutputFileService.SafeDelete(outputPdfPath);
                    File.Copy(rawPdfTemp.Path, outputPdfPath, true);
                    needsExternalCrop = true;
                }
            }
        }

        public static PdfExportResult ExportSlidesAsPdf(
            PowerPoint.Presentation pres,
            IList<int> pages,
            ExportOptions options,
            Func<int, string> getSinglePageOutputPath,
            string mergedOutputPath,
            Action onSlideProgress,
            Action onProgressReset = null,
            ISet<string> claimedPaths = null)
        {
            if (pres == null)
                throw new ArgumentNullException("pres");
            if (pages == null || pages.Count == 0)
                throw new ArgumentException("没有可导出的页码。", "pages");
            if (options == null)
                throw new ArgumentNullException("options");

            var result = new PdfExportResult();

            if (options.PdfSplitPerSlide)
            {
                if (getSinglePageOutputPath == null)
                    throw new ArgumentNullException("getSinglePageOutputPath");

                ExportSplitPerSlide(pres, pages, options, getSinglePageOutputPath, onSlideProgress, claimedPaths, result);
            }
            else
            {
                if (string.IsNullOrWhiteSpace(mergedOutputPath))
                    throw new ArgumentException("合并 PDF 输出路径不能为空。", "mergedOutputPath");

                ExportMergedPdf(pres, pages, options, mergedOutputPath, onSlideProgress, onProgressReset, claimedPaths, result);
            }

            return result;
        }

        private static void ExportSplitPerSlide(
            PowerPoint.Presentation pres,
            IList<int> pages,
            ExportOptions options,
            Func<int, string> getSinglePageOutputPath,
            Action onSlideProgress,
            ISet<string> claimedPaths,
            PdfExportResult result)
        {
            for (int i = 0; i < pages.Count; i++)
            {
                int slideNumber = pages[i];
                string outputPath = null;
                string stagingPath = null;

                try
                {
                    string desiredPath = getSinglePageOutputPath(slideNumber);
                    if (string.IsNullOrWhiteSpace(desiredPath))
                        throw new InvalidOperationException("PDF 输出路径不能为空。");

                    bool shouldSkip;
                    outputPath = FileNameTemplateService.ResolveTargetPath(desiredPath, options.OverwritePolicy, claimedPaths, out shouldSkip);
                    if (shouldSkip)
                    {
                        result.SkippedSlides.Add(slideNumber);
                        continue;
                    }

                    stagingPath = OutputFileService.CreateStagingPath(outputPath);

                    try
                    {
                        if (options.CropWhiteSpace)
                        {
                            using (var rawPdfTemp = new OutputFileService.TempFile("pdf"))
                            {
                                ExportRangeAsVectorPdf(pres, Tuple.Create(slideNumber, slideNumber), rawPdfTemp.Path);
                                NormalizedRect bounds = ProbeSlideNormalizedBounds(pres, slideNumber);
                                if (bounds.IsEmpty)
                                {
                                    File.Copy(rawPdfTemp.Path, stagingPath, true);
                                }
                                else
                                {
                                    ApplyVectorCropToPdfFile(
                                        rawPdfTemp.Path,
                                        stagingPath,
                                        new List<NormalizedRect> { bounds },
                                        options.MarginPoints);
                                }
                            }
                        }
                        else
                        {
                            ExportRangeAsVectorPdf(pres, Tuple.Create(slideNumber, slideNumber), stagingPath);
                        }
                    }
                    catch (Exception ex)
                    {
                        if (ex is ExportCancelledException || ex is System.Runtime.InteropServices.COMException || ex is PdfPageCountException || ex is PrintRestoreException)
                            throw;
                        if (!options.CropWhiteSpace)
                            throw;

                        Debug.WriteLine("矢量裁切失败，改为保留未裁切的原生矢量 PDF：" + ex);
                        OutputFileService.SafeDelete(stagingPath);
                        ExportRangeAsVectorPdf(pres, Tuple.Create(slideNumber, slideNumber), stagingPath);
                        result.CropSkippedSlides.Add(slideNumber);
                    }

                    VerifyPdfPageCount(stagingPath, 1);
                    outputPath = OutputFileService.CommitWithPolicy(stagingPath, outputPath, options.OverwritePolicy, claimedPaths);
                    if (outputPath == null)
                    {
                        result.SkippedSlides.Add(slideNumber);
                        continue;
                    }
                    result.PageOutputPaths[slideNumber] = outputPath;
                    result.LastOutputPath = outputPath;
                }
                catch (Exception ex) when (OutputFileService.ShouldAbortBatch(ex)) { throw; }
                catch (ExportCancelledException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    result.FailedSlides.Add(slideNumber);
                    result.FailureMessages[slideNumber] = ex.Message;
                    if (string.IsNullOrEmpty(result.FirstFailureMessage))
                        result.FirstFailureMessage = ex.Message;
                    Debug.WriteLine(string.Format("幻灯片 {0} PDF 导出失败：{1}", slideNumber, ex));
                }
                finally
                {
                    OutputFileService.SafeDelete(stagingPath);
                    if (onSlideProgress != null)
                        onSlideProgress();
                }
            }
        }

        private static void ExportMergedPdf(
            PowerPoint.Presentation pres,
            IList<int> pages,
            ExportOptions options,
            string mergedOutputPath,
            Action onSlideProgress,
            Action onProgressReset,
            ISet<string> claimedPaths,
            PdfExportResult result)
        {
            bool shouldSkip;
            string resolvedOutputPath = FileNameTemplateService.ResolveTargetPath(mergedOutputPath, options.OverwritePolicy, claimedPaths, out shouldSkip);

            if (shouldSkip)
            {
                result.SkippedSlides.AddRange(pages);
                for (int i = 0; i < pages.Count; i++)
                {
                    if (onSlideProgress != null)
                        onSlideProgress();
                }
                return;
            }

            string stagingPath = OutputFileService.CreateStagingPath(resolvedOutputPath);
            int reportedProgress = 0;

            Action reportOne = delegate
            {
                if (reportedProgress < pages.Count)
                {
                    reportedProgress++;
                    if (onSlideProgress != null)
                        onSlideProgress();
                }
            };

            try
            {
                List<Tuple<int, int>> contiguousRanges = PageRangeParser.ToContiguousRanges(pages);
                bool keepNativeVector = !options.CropWhiteSpace;
                bool committedParts = false;
                try
                {
                    if (keepNativeVector && contiguousRanges.Count == 1)
                    {
                        ExportRangeAsVectorPdf(pres, contiguousRanges[0], stagingPath);
                        for (int i = 0; i < pages.Count; i++)
                            reportOne();
                    }
                    else
                    {
                        ExportMergedVectorPdfWithPdfSharp(pres, contiguousRanges, options, stagingPath, reportOne);
                    }
                }
                catch (Exception ex)
                {
                    if (ex is ExportCancelledException || ex is System.Runtime.InteropServices.COMException || ex is PdfPageCountException || ex is PrintRestoreException)
                        throw;

                    if (keepNativeVector)
                    {
                        if (contiguousRanges.Count > 1 &&
                            TryCommitSeparateRanges(pres, contiguousRanges, options, resolvedOutputPath, claimedPaths, result, onSlideProgress))
                        {
                            committedParts = true;
                        }
                        else
                        {
                            throw;
                        }
                    }
                    else
                    {
                        Debug.WriteLine("合并矢量裁切失败，改为保留未裁切的原生矢量 PDF：" + ex);
                        OutputFileService.SafeDelete(stagingPath);
                        if (onProgressReset != null)
                            onProgressReset();
                        reportedProgress = 0;
                        ExportOptions uncropped = options.Clone();
                        uncropped.CropWhiteSpace = false;
                        if (contiguousRanges.Count == 1)
                        {
                            ExportRangeAsVectorPdf(pres, contiguousRanges[0], stagingPath);
                            while (reportedProgress < pages.Count)
                                reportOne();
                        }
                        else
                        {
                            ExportMergedVectorPdfWithPdfSharp(pres, contiguousRanges, uncropped, stagingPath, reportOne);
                        }
                        result.CropSkippedSlides.AddRange(pages);
                    }
                }

                if (!committedParts)
                {
                    VerifyPdfPageCount(stagingPath, pages.Count);
                    resolvedOutputPath = OutputFileService.CommitWithPolicy(stagingPath, resolvedOutputPath, options.OverwritePolicy, claimedPaths);
                    if (resolvedOutputPath == null)
                    {
                        result.SkippedSlides.AddRange(pages);
                        return;
                    }
                    foreach (int p in pages)
                    {
                        if (!result.FailedSlides.Contains(p) && !result.SkippedSlides.Contains(p))
                            result.PageOutputPaths[p] = resolvedOutputPath;
                    }
                    result.LastOutputPath = resolvedOutputPath;
                }
            }
            finally
            {
                OutputFileService.SafeDelete(stagingPath);
            }
        }

        private static bool TryCommitSeparateRanges(
            PowerPoint.Presentation pres,
            IList<Tuple<int, int>> ranges,
            ExportOptions options,
            string mergedOutputPath,
            ISet<string> claimedPaths,
            PdfExportResult result,
            Action onSlideProgress)
        {
            string dir = Path.GetDirectoryName(mergedOutputPath) ?? string.Empty;
            string stem = Path.GetFileNameWithoutExtension(mergedOutputPath);
            string ext = Path.GetExtension(mergedOutputPath);
            var written = new List<string>();

            for (int i = 0; i < ranges.Count; i++)
            {
                Tuple<int, int> range = ranges[i];
                string partDesired = Path.Combine(
                    dir,
                    string.Format(System.Globalization.CultureInfo.InvariantCulture, "{0}_p{1}-{2}{3}", stem, range.Item1, range.Item2, ext));
                bool shouldSkip;
                string partPath = FileNameTemplateService.ResolveTargetPath(partDesired, options.OverwritePolicy, claimedPaths, out shouldSkip);
                if (shouldSkip)
                {
                    for (int s = range.Item1; s <= range.Item2; s++)
                        result.SkippedSlides.Add(s);
                    continue;
                }

                string partStaging = OutputFileService.CreateStagingPath(partPath);
                try
                {
                    ExportRangeAsVectorPdf(pres, range, partStaging);
                    VerifyPdfPageCount(partStaging, range.Item2 - range.Item1 + 1);
                    partPath = OutputFileService.CommitWithPolicy(partStaging, partPath, options.OverwritePolicy, claimedPaths);
                    if (partPath == null)
                    {
                        for (int n = range.Item1; n <= range.Item2; n++)
                            result.SkippedSlides.Add(n);
                        continue;
                    }
                }
                catch (Exception ex)
                {
                    if (ex is ExportCancelledException || OutputFileService.ShouldAbortBatch(ex))
                        throw;
                    for (int s = range.Item1; s <= range.Item2; s++)
                    {
                        result.FailedSlides.Add(s);
                        result.FailureMessages[s] = ex.Message;
                        if (string.IsNullOrEmpty(result.FirstFailureMessage))
                            result.FirstFailureMessage = ex.Message;
                    }
                    continue;
                }
                finally
                {
                    OutputFileService.SafeDelete(partStaging);
                }

                written.Add(partPath);
                for (int s = range.Item1; s <= range.Item2; s++)
                {
                    result.PageOutputPaths[s] = partPath;
                    if (onSlideProgress != null)
                        onSlideProgress();
                }
            }

            if (written.Count == 0)
                return result.SkippedSlides.Count > 0 || result.FailedSlides.Count > 0;

            result.LastOutputPath = written[written.Count - 1];
            result.UnmergedNote = "非连续页无法合并为一个 PDF，已分别保存：" + string.Join("；", written.ConvertAll(Path.GetFileName).ToArray());
            return true;
        }

        private static void ExportMergedVectorPdfWithPdfSharp(
            PowerPoint.Presentation pres,
            IList<Tuple<int, int>> contiguousRanges,
            ExportOptions options,
            string outputPath,
            Action reportOne)
        {
            using (var mergedDocument = new PdfDocument())
            {
                for (int r = 0; r < contiguousRanges.Count; r++)
                {
                    Tuple<int, int> range = contiguousRanges[r];
                    using (var chunkPdfTemp = new OutputFileService.TempFile("pdf"))
                    {
                        ExportRangeAsVectorPdf(pres, range, chunkPdfTemp.Path);

                        using (PdfDocument chunkDocument = PdfReader.Open(chunkPdfTemp.Path, PdfDocumentOpenMode.Import))
                        {
                            int expectedSlides = range.Item2 - range.Item1 + 1;
                            if (chunkDocument.PageCount != expectedSlides)
                            {
                                throw new PdfPageCountException(string.Format(
                                    "矢量 PDF 页数与预期不符（预期 {0} 页，实际 {1} 页）。",
                                    expectedSlides,
                                    chunkDocument.PageCount));
                            }

                            for (int p = 0; p < chunkDocument.PageCount; p++)
                            {
                                int slideNumber = range.Item1 + p;
                                PdfPage addedPage = mergedDocument.AddPage(chunkDocument.Pages[p]);
                                if (options.CropWhiteSpace)
                                {
                                    NormalizedRect bounds = ProbeSlideNormalizedBounds(pres, slideNumber);
                                    if (!bounds.IsEmpty)
                                        ApplyCropBoxToPage(addedPage, bounds, options.MarginPoints);
                                }

                                if (reportOne != null)
                                    reportOne();
                            }
                        }
                    }
                }

                mergedDocument.Save(outputPath);
            }
        }

        private static void ApplyCropBoxToPage(PdfPage page, NormalizedRect bounds, double marginPoints)
        {
            PdfRectangle baseBox = (page.CropBox.Width > 0.0 && page.CropBox.Height > 0.0)
                ? page.CropBox
                : page.MediaBox;

            PdfRectangle croppedBox = ComputeCroppedPdfBox(baseBox, bounds, marginPoints);
            page.MediaBox = croppedBox;
            page.CropBox = croppedBox;
            page.TrimBox = croppedBox;
        }

        public static NormalizedRect ProbeSlideNormalizedBounds(PowerPoint.Presentation pres, int slideNumber)
        {
            int probeWidth;
            int probeHeight;
            PowerPoint.PageSetup pageSetup = null;
            try
            {
                pageSetup = pres.PageSetup;
                ImageExportService.CalculatePixelDimensions(
                    pageSetup.SlideWidth,
                    pageSetup.SlideHeight,
                    ExportOptions.VectorCropProbeDpi,
                    out probeWidth,
                    out probeHeight);
            }
            finally
            {
                OutputFileService.ReleaseComObject(pageSetup);
            }

            int maxDim = Math.Max(probeWidth, probeHeight);
            if (maxDim > ExportOptions.MaxSafePixelDimension && maxDim > 0)
            {
                double scale = (double)ExportOptions.MaxSafePixelDimension / maxDim;
                probeWidth = Math.Max(1, (int)Math.Round(probeWidth * scale));
                probeHeight = Math.Max(1, (int)Math.Round(probeHeight * scale));
            }

            if (probeWidth <= 0 || probeHeight <= 0)
                return NormalizedRect.Empty;

            using (var tempFile = new OutputFileService.TempFile("png"))
            {
                PowerPoint.Slides slides = null;
                PowerPoint.Slide slide = null;
                try
                {
                    slides = pres.Slides;
                    slide = slides[slideNumber];
                    slide.Export(tempFile.Path, "PNG", probeWidth, probeHeight);
                }
                finally
                {
                    OutputFileService.ReleaseComObject(slide);
                    OutputFileService.ReleaseComObject(slides);
                }

                using (Image probeImage = Image.FromFile(tempFile.Path))
                {
                    return BoundingBoxDetector.DetectNormalizedBounds(probeImage);
                }
            }
        }

        /// <summary>
        /// Exports a continuous slide range as native vector PDF via PowerPoint COM.
        /// PrintHiddenSlides is set to msoTrue so hidden slides explicitly included in the range
        /// are exported 1:1 as true vectors rather than skipped or forced into raster fallback.
        /// </summary>
        private static void ExportRangeAsVectorPdf(PowerPoint.Presentation pres, Tuple<int, int> pageRange, string outputPath)
        {
            PowerPoint.PrintOptions printOptions = null;
            PowerPoint.PrintRanges ranges = null;
            PowerPoint.PrintRange activeRange = null;
            var savedRanges = new List<Tuple<int, int>>();
            bool rangesModified = false;
            bool hiddenChanged = false;
            Office.MsoTriState originalHidden = Office.MsoTriState.msoFalse;
            bool wasSaved = false;

            try
            {
                try
                {
                    wasSaved = pres.Saved == Office.MsoTriState.msoTrue;
                }
                catch
                {
                    wasSaved = false;
                }

                printOptions = pres.PrintOptions;
                ranges = printOptions.Ranges;

                int existingCount = ranges.Count;
                for (int i = 1; i <= existingCount; i++)
                {
                    PowerPoint.PrintRange saved = null;
                    try
                    {
                        saved = ranges[i];
                        savedRanges.Add(Tuple.Create(saved.Start, saved.End));
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(saved);
                    }
                }

                originalHidden = printOptions.PrintHiddenSlides;
                if (originalHidden != Office.MsoTriState.msoTrue)
                {
                    printOptions.PrintHiddenSlides = Office.MsoTriState.msoTrue;
                    hiddenChanged = true;
                }
                rangesModified = true;
                ranges.ClearAll();
                activeRange = ranges.Add(pageRange.Item1, pageRange.Item2);

                pres.ExportAsFixedFormat(
                    outputPath,
                    PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF,
                    PowerPoint.PpFixedFormatIntent.ppFixedFormatIntentPrint,
                    Office.MsoTriState.msoFalse,
                    PowerPoint.PpPrintHandoutOrder.ppPrintHandoutVerticalFirst,
                    PowerPoint.PpPrintOutputType.ppPrintOutputSlides,
                    Office.MsoTriState.msoTrue, // Crucial: include hidden slides so explicit ranges never lose pages!
                    activeRange,
                    PowerPoint.PpPrintRangeType.ppPrintSlideRange,
                    string.Empty,
                    true,
                    true,
                    true,
                    false,
                    false,
                    Type.Missing);
            }
            finally
            {
                Exception restoreError = null;
                if (hiddenChanged)
                {
                    try { printOptions.PrintHiddenSlides = originalHidden; }
                    catch (Exception ex) { restoreError = ex; }
                }
                if (ranges != null && rangesModified)
                {
                    try
                    {
                        ranges.ClearAll();
                        for (int i = 0; i < savedRanges.Count; i++)
                        {
                            PowerPoint.PrintRange restored = null;
                            try
                            {
                                restored = ranges.Add(savedRanges[i].Item1, savedRanges[i].Item2);
                            }
                            finally
                            {
                                OutputFileService.ReleaseComObject(restored);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        restoreError = ex;
                    }

                    if (wasSaved && restoreError == null)
                    {
                        try
                        {
                            pres.Saved = Office.MsoTriState.msoTrue;
                        }
                        catch (Exception ex)
                        {
                            restoreError = ex;
                        }
                    }
                }

                OutputFileService.ReleaseComObject(activeRange);
                OutputFileService.ReleaseComObject(ranges);
                OutputFileService.ReleaseComObject(printOptions);
                if (restoreError != null) throw new PrintRestoreException(restoreError);
            }
        }

        private static double Clamp(double value, double min, double max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }
    }
}
