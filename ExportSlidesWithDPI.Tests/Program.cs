using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using ExportSlidesWithDPIDoing;
using ExportSlidesWithDPIDoing.Models;
using ExportSlidesWithDPIDoing.Services;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace ExportSlidesWithDPI.Tests
{
    internal static class Program
    {
        private static int _passed;
        private static int _failed;

        private static int Main(string[] args)
        {
            Console.WriteLine("=== ExportSlidesWithDPI Unit & Verification Tests ===");
            Console.WriteLine();

            // 1. PageRangeParser tests
            RunTest("PageRangeParser_All", TestPageRangeParserAll);
            RunTest("PageRangeParser_CurrentSlideZero", TestPageRangeParserZero);
            RunTest("PageRangeParser_CommaAndRange", TestPageRangeParserCommaAndRange);
            RunTest("PageRangeParser_ReversedRange", TestPageRangeParserReversedRange);
            RunTest("PageRangeParser_OutOfBounds", TestPageRangeParserOutOfBounds);
            RunTest("PageRangeParser_InvalidInput", TestPageRangeParserInvalid);
            RunTest("PageRangeParser_ToContiguousRanges", TestPageRangeParserToContiguousRanges);

            // 2. BoundingBoxDetector tests
            RunTest("BoundingBoxDetector_DetectBoundsAccuracy", TestBoundingBoxDetectAccuracy);
            RunTest("BoundingBoxDetector_CropWhiteSpaceAndDpi", TestBoundingBoxCropAndDpi);
            RunTest("BoundingBoxDetector_BlankWhiteImage", TestBoundingBoxBlankWhiteImage);

            // 3. OutputFileService tests
            RunTest("OutputFileService_UncPathSafe", TestOutputFileServiceUncPath);
            RunTest("OutputFileService_StagingVerifyCommitAtomicOverwrite", TestOutputFileServiceStagingAndCommit);

            // 4. PdfSharp vector crop MediaBox/CropBox math verification
            RunTest("PdfSharp_VectorCropMediaBoxAndCropBox", TestPdfSharpVectorCropMath);

            // 5. ExportOptions sanity check
            RunTest("ExportOptions_MarginConversions", TestExportOptionsMarginConversions);
            RunTest("RibbonMargin_PixelMillimetreLinking", TestRibbonMarginPixelMillimetreLinking);

            // 7. New P0/P1 audit fixes verification
            RunTest("ImageExportService_PngExact300DpiNoTruncation", TestPngExact300DpiAndTiffLzw);
            RunTest("VectorTranscodeService_BuiltInPureCSharpSvgAndCrop", TestBuiltInSvgConversionAndViewBoxCrop);
            RunTest("VectorTranscodeService_EpsArgsAndCodeBaseDirs", TestEpsArgumentsAndCodeBaseResolution);

            // 8. v7.1 8-bit grayscale & clean local-font SVG verification
            RunTest("ImageExportService_8BitGrayscaleDpiAndSizeReduction", Test8BitGrayscaleDpiAndSizeReduction);
            RunTest("VectorTranscodeService_SvgUsesCleanLocalFontsNoWoffBloat", TestSvgUsesCleanLocalFontsNoWoffBloat);
            RunTest("FluentIconRenderer_GeneratesAll7CrispArgbIcons", TestFluentIconRendererAllIcons);

            // 9. v7.2.2 naming templates, overwrite policies, and per-page export report
            RunTest("FileNameTemplateService_PresetsPaddingAndTokens", TestFileNameTemplatePresetsAndPadding);
            RunTest("FileNameTemplateService_OverwritePolicies", TestFileNameOverwritePolicies);
            RunTest("ExportReport_PerPageVectorAndUncroppedLogging", TestExportReportPerPageLogging);
            RunTest("Ribbon_ScopeCropModesAndBareNumericMargin", TestRibbonScopeCropModesAndBareMargin);
            RunTest("PageRangeParser_ZeroInsideList", TestPageRangeZeroInsideList);
            RunTest("FileNameTemplateService_DollarAndTimestampAndClaim", TestFileNameDollarTimestampAndClaim);
            RunTest("ExportOptions_RetargetPhysicalMargin", TestRetargetPhysicalMargin);
            RunTest("ImageExportService_GrayscaleJpegAndDpiCap", TestGrayscaleJpegAndDpiCap);

            // 10. v8.2+ audit fixes: transparent PNG white preservation, inward scan, version-independent settings
            RunTest("BoundingBoxDetector_TransparentPngPreservesOpaqueWhite", TestTransparentPngPreservesOpaqueWhite);
            RunTest("BoundingBoxDetector_InwardScanMatchesScatteredPixels", TestInwardScanScatteredPixels);
            RunTest("SettingsService_VersionIndependentXmlRoundTrip", TestSettingsServiceXmlRoundTrip);

            RunTest("Bounds_NegativeStride", TestBottomUpBitmap);
            RunTest("Bounds_PaleLinesAndRandomReference", TestBoundsReference);
            RunTest("Transparent_WholeSlideAndMargin", TestTransparentCanvas);
            RunTest("Output_SkipLateCollision", () => TestLateCollision(FileOverwritePolicy.Skip));
            RunTest("Output_AutoRenameLateCollision", () => TestLateCollision(FileOverwritePolicy.AutoRename));
            RunTest("Output_OverwriteLateCollision", () => TestLateCollision(FileOverwritePolicy.Overwrite));
            RunTest("Output_RenderFailureCleanup", TestFailedRender);
            RunTest("Settings_LockedPreviousFile", TestLockedSettings);
            RunTest("Pdf_RejectMissingPages", TestMissingPdfPages);
            RunTest("Names_ReservedDevices", TestDeviceNames);
            RunTest("Preflight_RotationAndColumnLineWidth", TestMetrics);

            RunTest("A4_FullWidthOrdersAndDuplicates", TestA4PageSyntax);
            RunTest("A4_IncompleteAndInvalidDraft", TestA4InvalidDraft);
            RunTest("A4_ShiftInvertRemoveRestore", TestA4Selection);
            RunTest("A4_MergedAndSplitFileCounts", TestA4FileCount);
            RunTest("A4_TiffLzwToggle", TestA4Compression);
            RunTest("A4_JpegQualityToggle", TestA4Quality);
            RunTest("A4_SettingsAndLegacyDefaults", TestA4Settings);
            RunTest("A4_EngineChoice", TestA4Engine);
            RunTest("A4_ReportCountsDistinctFiles", TestA4Report);
            RunTest("Selection_MergeOverlapAndBounds", TestPageIntervals);
            RunTest("Selection_RandomizedToggles", TestRandomToggles);
            RunTest("Image_PaddedBgrAndAlpha", TestPixelKernels);
            RunTest("Image_NegativeStride", TestBottomUp);
            RunTest("Image_CroppedGrayscale", TestCroppedGrayscale);
            RunTest("Preview_LargeAndPortrait", TestPreviewSize);
            RunTest("Batch_AbortAndContinue", TestAbortPolicy);

            Console.WriteLine();
            Console.WriteLine("Summary: {0} passed, {1} failed, {2} total.", _passed, _failed, _passed + _failed);
            return _failed == 0 ? 0 : 1;
        }

        private static void TestPageIntervals()
        {
            var draft = new PageSelection(5000, new[] { 1 });
            string input = string.Join(",", Enumerable.Repeat("1-5000", 100));
            draft.Edit(input);
            AssertEqual("1-5000", draft.Text, "union");
            AssertTrue(draft.CanApply && draft.Feedback.Contains("重复"), "retain overlap notice");
            AssertSequenceEqual(draft.Pages, PageRangeParser.Parse(input, 5000, null), "draft versus export");
            draft.Edit("  1  -  3 ，  5  ");
            AssertEqual("1-3,5", draft.Text, "spaces around separators");
            draft.Edit("1" + new string(' ', 32000) + "2");
            AssertTrue(!draft.CanApply && draft.Text == "1-3,5", "do not join separate numbers");
            draft.Edit("3-4,1-2,5-7");
            AssertTrue(!draft.Feedback.Contains("重复"), "adjacency is not duplication");
            draft.Edit("1-2,4-7,5-6,2-4");
            AssertEqual("1-7", draft.Text, "nested and bridging ranges");
            List<string> omitted;
            var parsed = PageRangeParser.Parse("6-4,1,0,7-12,99", 8, () => 2, out omitted);
            AssertSequenceEqual(new[] { 1, 2, 4, 5, 6, 7, 8 }, parsed, "legacy descending, clamped and current");
            AssertSequenceEqual(new[] { "7-12（超出部分）", "99" }, omitted, "omission order");
            AssertSequenceEqual(new[] { int.MaxValue - 1, int.MaxValue },
                PageRangeParser.Parse("2147483646-2147483647", int.MaxValue, null), "last integer");
        }

        private static void TestRandomToggles()
        {
            var rng = new Random(832);
            var draft = new PageSelection(120, new int[0]);
            var expected = new SortedSet<int>();
            int previous = 0;
            for (int i = 0; i < 1000; i++)
            {
                int n = rng.Next(1, 121);
                bool extend = rng.Next(3) == 0;
                if (extend && previous != 0)
                    for (int k = Math.Min(n, previous); k <= Math.Max(n, previous); k++) expected.Add(k);
                else if (!expected.Add(n)) expected.Remove(n);
                draft.Toggle(n, extend);
                AssertSequenceEqual(expected.ToArray(), draft.Pages, "toggle " + i);
                previous = n;
            }
        }

        private static void TestPixelKernels()
        {
            var random = new Random(832);
            foreach (var format in new[] { PixelFormat.Format24bppRgb, PixelFormat.Format32bppArgb })
            foreach (int w in new[] { 1, 2, 3, 4, 7, 13, 23, 101 })
            using (var b = new Bitmap(w, 17, format))
            {
                using (var g = Graphics.FromImage(b)) g.Clear(Color.White);
                AssertEqual(Rectangle.Empty, BoundingBoxDetector.DetectPixelBounds(b), "blank");
                b.SetPixel(w - 1, 16, Color.FromArgb(255, 254, 255, 255));
                AssertEqual(new Rectangle(w - 1, 16, 1, 1), BoundingBoxDetector.DetectPixelBounds(b), "pale last pixel");
                for (int y = 3; y < 10; y++)
                for (int x = w / 3; x < w; x++)
                    b.SetPixel(x, y, Color.FromArgb(format == PixelFormat.Format24bppRgb ? 255 : random.Next(256),
                        random.Next(256), random.Next(256), random.Next(256)));
                if (format == PixelFormat.Format32bppArgb) b.SetPixel(0, 0, Color.FromArgb(0, 12, 34, 56));
                CheckGrayPixels(b);
                var bounds = BoundingBoxDetector.DetectPixelBounds(b);
                AssertEqual(Rectangle.FromLTRB(w / 3, 3, w, 17), bounds, "foreground only");
                // At width one the transparent corner covers the entire first row.
                int firstOpaqueRow = format == PixelFormat.Format32bppArgb && w == 1 ? 1 : 0;
                AssertEqual(Rectangle.FromLTRB(0, firstOpaqueRow, w, 17),
                    BoundingBoxDetector.DetectPixelBounds(b, true), "opaque white retained");
                using (var cropped = BoundingBoxDetector.CropWhiteSpace(b, 0, 300))
                {
                    AssertEqual(bounds.Size, cropped.Size, "tight crop");
                    AssertClose(300, cropped.HorizontalResolution, 0.1, "crop DPI");
                    for (int y = 0; y < cropped.Height; y++)
                    for (int x = 0; x < cropped.Width; x++)
                        AssertEqual(b.GetPixel(bounds.Left + x, bounds.Top + y).ToArgb(),
                            cropped.GetPixel(x, y).ToArgb(), "exact crop pixel");
                }
            }
        }

        private static void TestCroppedGrayscale()
        {
            foreach (var format in new[] { PixelFormat.Format24bppRgb, PixelFormat.Format32bppArgb,
                PixelFormat.Format32bppPArgb, PixelFormat.Format32bppRgb })
            using (var b = new Bitmap(47, 19, format))
            {
                using (var g = Graphics.FromImage(b)) g.Clear(Color.White);
                using (var blank = ImageExportService.CropTo8BppGrayscale(b, 3, 300))
                    AssertEqual(b.Size, blank.Size, "blank page kept");
                b.SetPixel(5, 3, Color.FromArgb(129, 4, 37, 225));
                b.SetPixel(41, 13, Color.FromArgb(255, 254, 255, 255));
                foreach (int margin in new[] { -1, 0, 1, 3, 4, int.MaxValue })
                using (var cropped = BoundingBoxDetector.CropWhiteSpace(b, margin, 300))
                using (var reference = ImageExportService.ConvertTo8BppGrayscale(cropped, 300))
                using (var actual = ImageExportService.CropTo8BppGrayscale(b, margin, 300))
                {
                    AssertEqual(reference.Size, actual.Size, "gray region dimensions");
                    AssertClose(300, actual.HorizontalResolution, 0.1, "gray region DPI");
                    AssertEqual(PixelFormat.Format8bppIndexed, actual.PixelFormat, "indexed gray");
                    if (margin == int.MaxValue) AssertEqual(b.Size, actual.Size, "margin saturates");
                    for (int y = 0; y < actual.Height; y++)
                    for (int x = 0; x < actual.Width; x++)
                        AssertEqual(reference.GetPixel(x, y).ToArgb(), actual.GetPixel(x, y).ToArgb(), "gray region pixel");
                }
            }
        }

        private static void CheckGrayPixels(Bitmap b)
        {
            using (var gray = ImageExportService.ConvertTo8BppGrayscale(b, 600))
            {
                AssertEqual(PixelFormat.Format8bppIndexed, gray.PixelFormat, "indexed gray");
                AssertClose(600, gray.HorizontalResolution, 0.1, "gray DPI");
                for (int y = 0; y < b.Height; y++)
                for (int x = 0; x < b.Width; x++)
                {
                    var c = b.GetPixel(x, y);
                    int r = 255 - ((255 - c.R) * c.A + 127) / 255;
                    int g = 255 - ((255 - c.G) * c.A + 127) / 255;
                    int blue = 255 - ((255 - c.B) * c.A + 127) / 255;
                    int luma = (77 * r + 150 * g + 29 * blue + 128) >> 8;
                    AssertEqual(Color.FromArgb(luma, luma, luma).ToArgb(), gray.GetPixel(x, y).ToArgb(), "gray pixel");
                }
            }
        }

        private static void TestBottomUp()
        {
            const int stride = 16, height = 3;
            var ptr = Marshal.AllocHGlobal(stride * height);
            try
            {
                foreach (var format in new[] { PixelFormat.Format32bppArgb, PixelFormat.Format24bppRgb })
                {
                    byte[] bytes = Enumerable.Repeat((byte)255, stride * height).ToArray();
                    bytes[0] = 0;
                    Marshal.Copy(bytes, 0, ptr, bytes.Length);
                    using (var b = new Bitmap(4, height, -stride, format, IntPtr.Add(ptr, stride * (height - 1))))
                    {
                        AssertEqual(new Rectangle(0, 2, 1, 1), BoundingBoxDetector.DetectPixelBounds(b), "bottom-up bounds");
                        CheckGrayPixels(b);
                        using (var gray = ImageExportService.CropTo8BppGrayscale(b, 0, 300))
                        {
                            AssertEqual(new Size(1, 1), gray.Size, "negative stride crop size");
                            AssertEqual(226, (int)gray.GetPixel(0, 0).R, "negative stride crop pixel");
                        }
                    }
                }
            }
            finally { Marshal.FreeHGlobal(ptr); }
        }

        private static void TestPreviewSize()
        {
            AssertEqual(new Size(2000, 1125), ImageExportService.CalculatePreviewSize(960, 540), "normal preview");
            AssertEqual(new Size(3072, 3072), ImageExportService.CalculatePreviewSize(4032, 4032), "large poster");
            AssertEqual(new Size(1536, 3072), ImageExportService.CalculatePreviewSize(2016, 4032), "portrait");
            bool rejected = false;
            try { ImageExportService.CalculatePreviewSize(0, 540); }
            catch (ArgumentOutOfRangeException) { rejected = true; }
            AssertTrue(rejected, "invalid canvas");
            int width, height;
            ImageExportService.CalculatePixelDimensions(960, 540, 600, out width, out height);
            AssertEqual(8000, width, "export still full resolution");
        }

        private static void TestAbortPolicy()
        {
            foreach (uint hr in new uint[] { 0x80070070, 0x80070027, 0x80030070 })
                AssertTrue(OutputFileService.ShouldAbortBatch(new IOException("drive full", unchecked((int)hr))), "disk full");
            AssertTrue(OutputFileService.ShouldAbortBatch(new Exception("wrapped", new COMException("disconnected", unchecked((int)0x80010108)))), "dead host");
            AssertTrue(OutputFileService.ShouldAbortBatch(new InvalidComObjectException()), "detached");
            AssertTrue(OutputFileService.ShouldAbortBatch(new OutOfMemoryException()), "memory");
            AssertTrue(OutputFileService.ShouldAbortBatch(new ExportCancelledException()), "cancel");
            AssertTrue(!OutputFileService.ShouldAbortBatch(new IOException("one locked target", unchecked((int)0x80070020))), "file-local failure");
            AssertTrue(!OutputFileService.ShouldAbortBatch(new InvalidDataException("one bad slide")), "page-local failure");
        }

        private static void TestA4PageSyntax()
        {
            var draft = new PageSelection(8, new int[0]);
            draft.Edit("５，３ 至 ４、1；3");
            AssertTrue(draft.CanApply && draft.Feedback.Contains("重复"), "duplicate notice");
            AssertEqual("1,3-5", draft.Text, "normalized range");
            AssertSequenceEqual(new[] { 1, 3, 4, 5 }, draft.Pages, "explicit pages");
            AssertSequenceEqual(draft.Pages, PageRangeParser.Parse(draft.Text, 8, () => 8), "matches exporter");
            draft.Edit("１～３，６—７");
            AssertEqual("1-3,6-7", draft.Text, "dash alternatives");
        }

        private static void TestA4InvalidDraft()
        {
            var draft = new PageSelection(8, new[] { 1, 3, 4, 5 });
            foreach (var text in new[] { "1,3-5,", "1,3-5,7-", "1,3-9", "1,,3", "8-5", "0", "2.5", "9999999999999" })
            {
                draft.Edit(text);
                AssertTrue(!draft.CanApply && draft.Feedback.Length > 0, "reject " + text);
                AssertEqual("1,3-5", draft.Text, "preserve selection");
            }
            draft.Edit("1,3-5,7-8");
            AssertTrue(draft.CanApply && draft.Pages.Length == 6, "resume after edit");
            draft.Edit("");
            AssertTrue(!draft.CanApply && draft.Pages.Length == 0, "empty");
        }

        private static void TestA4Selection()
        {
            var draft = new PageSelection(120, new[] { 1, 3, 4, 5 });
            draft.Toggle(27, false);
            draft.Toggle(35, true);
            AssertEqual("1,3-5,27-35", draft.Text, "shift adds");
            draft.Remove(31);
            AssertEqual("1,3-5,27-30,32-35", draft.Text, "chip removal");
            draft.Invert();
            AssertEqual(108, draft.Pages.Length, "invert all");
            draft.All();
            AssertEqual("1-120", draft.Text, "all");
            draft.Clear(); draft.Restore();
            AssertEqual("1,3-5", draft.Text, "original");
        }

        private static void TestA4FileCount()
        {
            var o = new ExportOptions { Format = "pdf", PdfSplitPerSlide = false };
            AssertEqual(1, PageSelection.FileCount(o, 4), "merge");
            o.PdfSplitPerSlide = true;
            AssertEqual(4, PageSelection.FileCount(o, 4), "split");
            o.Format = "png"; o.PdfSplitPerSlide = false;
            AssertEqual(4, PageSelection.FileCount(o, 4), "image");
            o.ExportSelectionOnly = true;
            AssertEqual(1, PageSelection.FileCount(o, 4), "shapes");
            AssertEqual(0, PageSelection.FileCount(o, 0), "unavailable");
        }

        private static void TestA4Compression()
        {
            InTempDir(path =>
            {
                using (var bmp = new Bitmap(256, 160))
                foreach (bool lzw in new[] { true, false })
                {
                    ImageExportService.SaveBitmapWithDpi(bmp, path, "tif", 300, false, lzw);
                    string measured = ImageExportService.DescribeSavedImage(path);
                    AssertTrue(measured.Contains("256 × 160 px") && measured.Contains(lzw ? "LZW" : "不压缩"), measured);
                    using (var file = Image.FromFile(path))
                        AssertEqual(lzw ? 5 : 1, (int)BitConverter.ToUInt16(file.GetPropertyItem(259).Value, 0), "TIFF compression tag");
                }
            });
        }

        private static void TestA4Quality()
        {
            InTempDir(path =>
            {
                using (var bmp = new Bitmap(180, 180))
                {
                    for (int x = 0; x < bmp.Width; x++)
                    for (int y = 0; y < bmp.Height; y++)
                        bmp.SetPixel(x, y, Color.FromArgb((x * y) % 255, (x * 47) % 255, (y * 7) % 255));
                    long size = long.MaxValue;
                    foreach (int quality in new[] { 100, 95, 90, 80 })
                    {
                        ImageExportService.SaveBitmapWithDpi(bmp, path, "jpg", 300, false, true, quality);
                        long next = new FileInfo(path).Length;
                        AssertTrue(next < size && next > 0, "quality " + quality);
                        size = next;
                    }
                }
            });
        }

        private static void TestA4Settings()
        {
            InTempDir(path =>
            {
                File.WriteAllText(path, "<ExportSlidesSettings><LastPageRange>0</LastPageRange></ExportSlidesSettings>");
                var o = SettingsService.LoadFromFile(path);
                AssertTrue(o.TiffLzw && o.JpegQuality == 100 && !o.SvgOutline && o.EpsEngine == "自动选择", "legacy defaults");
                o.SvgOutline = true; o.TiffLzw = false; o.JpegQuality = 90; o.EpsEngine = "Poppler";
                o.PageRangeText = "1,3-5"; o.Grayscale = o.TransparentBackground = true;
                SettingsService.SaveToFile(o, path);
                o = SettingsService.LoadFromFile(path);
                AssertTrue(!o.TiffLzw && o.JpegQuality == 90 && o.SvgOutline && o.EpsEngine == "Poppler", "A4 choices");
                AssertTrue(o.Grayscale && !o.TransparentBackground && o.PageRangeText == "1,3-5", "PNG exclusivity and range");
            });
        }

        private static void TestA4Engine()
        {
            InTempDir(path =>
            {
                string tool = Path.Combine(Path.GetDirectoryName(path), "inkscape.exe");
                File.WriteAllText(tool, "discovery fixture only");
                AssertEqual(tool, VectorTranscodeService.DiscoverEpsTranscoderPath(tool, "Inkscape"), "explicit choice");
                AssertTrue(tool != VectorTranscodeService.DiscoverEpsTranscoderPath(tool, "Poppler"), "never use the wrong engine");
            });
        }

        private static void TestA4Report()
        {
            var report = new ExportReport();
            report.Records.Add(new ExportPageRecord { OutputPath = "deck.pdf", Status = ExportPageStatus.SuccessVector });
            report.Records.Add(new ExportPageRecord { OutputPath = "DECK.pdf", Status = ExportPageStatus.SuccessVector });
            report.Records.Add(new ExportPageRecord { OutputPath = "bad.pdf", Status = ExportPageStatus.Failed });
            report.Records.Add(new ExportPageRecord { OutputPath = "skip.pdf", Status = ExportPageStatus.Skipped });
            AssertEqual(1, report.WrittenFileCount, "one file, four records");
        }

        private static void TestBottomUpBitmap()
        {
            const int stride = 36, height = 7;
            var buffer = System.Runtime.InteropServices.Marshal.AllocHGlobal(stride * height);
            try
            {
                using (var bitmap = new Bitmap(9, height, -stride, PixelFormat.Format32bppArgb, buffer + (height - 1) * stride))
                {
                    for (int y = 0; y < height; y++)
                    for (int x = 0; x < 9; x++)
                        bitmap.SetPixel(x, y, Color.White);
                    bitmap.SetPixel(3, 1, Color.Black);
                    bitmap.SetPixel(6, 4, Color.Black);
                    AssertEqual(new Rectangle(3, 1, 4, 4), BoundingBoxDetector.DetectPixelBounds(bitmap), "signed stride");
                }
            }
            finally { System.Runtime.InteropServices.Marshal.FreeHGlobal(buffer); }
        }

        private static void TestBoundsReference()
        {
            var rng = new Random(20261223);
            foreach (bool alpha in new[] { false, true })
            for (int i = 0; i < 150; i++)
            using (var b = new Bitmap(rng.Next(1, 60), rng.Next(1, 50)))
            {
                using (var g = Graphics.FromImage(b)) g.Clear(alpha ? Color.Transparent : Color.White);
                for (int k = 0; k < i % 17; k++)
                    b.SetPixel(rng.Next(b.Width), rng.Next(b.Height),
                        new[] { Color.FromArgb(250, 250, 250), Color.White, Color.Transparent, Color.FromArgb(1, 20, 40, 60) }[k % 4]);
                Rectangle expected = Rectangle.Empty;
                for (int y = 0; y < b.Height; y++)
                for (int x = 0; x < b.Width; x++)
                {
                    Color c = b.GetPixel(x, y);
                    if (c.A == 0 || (!alpha && c.R == 255 && c.G == 255 && c.B == 255)) continue;
                    var pixel = new Rectangle(x, y, 1, 1);
                    expected = expected.IsEmpty ? pixel : Rectangle.Union(expected, pixel);
                }
                AssertEqual(expected, BoundingBoxDetector.DetectPixelBounds(b, alpha), "bounds " + i);
            }
        }

        private static void TestTransparentCanvas()
        {
            using (var tight = new Bitmap(800, 400))
            {
                using (var g = Graphics.FromImage(tight)) g.Clear(Color.Black);
                using (var full = ImageExportService.ComposeTransparentCanvas(tight, new RectangleF(288, 144, 144, 72), 720, 405, 3000, 1688))
                using (var crop = BoundingBoxDetector.CropWhiteSpace(full, 30, 300, true))
                {
                    AssertEqual(new Size(3000, 1688), full.Size, "canvas");
                    AssertEqual(new Rectangle(1200, 600, 600, 300), BoundingBoxDetector.DetectPixelBounds(full, true), "content");
                    AssertEqual(new Size(660, 360), crop.Size, "margin");
                    AssertEqual(0, (int)crop.GetPixel(0, 0).A, "alpha");
                }
            }
        }

        private static void InTempDir(Action<string> test)
        {
            string dir = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
            try { test(Path.Combine(dir, "result.png")); }
            finally { Directory.Delete(dir, true); }
        }

        private static void TestLateCollision(FileOverwritePolicy policy)
        {
            InTempDir(path =>
            {
                var claims = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                bool skip;
                string target = FileNameTemplateService.ResolveTargetPath(path, policy, claims, out skip);
                string actual = OutputFileService.WriteWithPolicy(target, policy, claims, stage =>
                {
                    File.WriteAllText(path, "other");
                    File.WriteAllText(stage, "ours");
                });
                AssertEqual(policy == FileOverwritePolicy.Overwrite ? "ours" : "other", File.ReadAllText(path), "late file");
                if (policy == FileOverwritePolicy.Skip) AssertTrue(actual == null, "must skip");
                else AssertEqual("ours", File.ReadAllText(actual), "actual file");
                AssertEqual(policy == FileOverwritePolicy.AutoRename ? 2 : 1, Directory.GetFiles(Path.GetDirectoryName(path)).Length, "staging cleanup");
            });
        }

        private static void TestFailedRender()
        {
            InTempDir(path =>
            {
                try
                {
                    OutputFileService.WriteWithPolicy(path, FileOverwritePolicy.Skip, null, stage =>
                    {
                        File.WriteAllText(stage, "partial");
                        throw new IOException("fixture");
                    });
                    throw new Exception("Expected exception");
                }
                catch (IOException) { }
                AssertEqual(0, Directory.GetFiles(Path.GetDirectoryName(path)).Length, "no partial files");
            });
        }

        private static void TestLockedSettings()
        {
            InTempDir(path =>
            {
                File.WriteAllText(path, "previous");
                using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None))
                    SettingsService.SaveToFile(new ExportOptions(), path);
                AssertEqual("previous", File.ReadAllText(path), "previous settings");
                AssertEqual(1, Directory.GetFiles(Path.GetDirectoryName(path)).Length, "temporary settings");
            });
        }

        private static void TestMissingPdfPages()
        {
            InTempDir(path =>
            {
                using (var doc = new PdfDocument()) { doc.AddPage(); doc.Save(path); }
                VectorPdfService.VerifyPdfPageCount(path, 1);
                try { VectorPdfService.VerifyPdfPageCount(path, 2); }
                catch (IOException e) { AssertTrue(e.Message.Contains("实际 1"), "actual count"); return; }
                throw new Exception("incomplete PDF accepted");
            });
        }

        private static void TestDeviceNames()
        {
            foreach (string name in new[] { "CON.figure", "com1", "LPT9", "nul" })
                AssertEqual("_" + name + ".png", FileNameTemplateService.BuildFileName(
                    new ExportOptions { FileNameTemplate = name, AppendTimestamp = false }, "Test", 1, 1, ".png", null), "reserved");
        }

        private static void TestMetrics()
        {
            var box = SlideSelectionScope.GetRotatedBounds(0, 0, 144, 72, 90);
            AssertEqual(new RectangleF(36, -36, 72, 144), box, "90 degrees");
            var metrics = new SlideFigureMetrics { ObjectCount = 1, WidthMm = 240, MinLineWeightPt = 0.5f };
            AssertClose(0.1854, metrics.GetScaledLineWeightPt(89).Value, 0.0001, "scaled line");
            AssertTrue(metrics.HasIssue && metrics.GetIssueSummary().Contains("线宽"), "warn on thin line");
        }

        private static void RunTest(string name, Action test)
        {
            try
            {
                test();
                _passed++;
                Console.WriteLine("[PASS] " + name);
            }
            catch (Exception ex)
            {
                _failed++;
                Console.WriteLine("[FAIL] " + name + " -> " + ex.Message);
            }
        }

        private static void AssertTrue(bool condition, string message)
        {
            if (!condition)
                throw new Exception(message);
        }

        private static void AssertEqual<T>(T expected, T actual, string label)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
                throw new Exception(string.Format("{0}: expected <{1}>, actual <{2}>", label, expected, actual));
        }

        private static void AssertClose(double expected, double actual, double tolerance, string label)
        {
            if (Math.Abs(expected - actual) > tolerance)
                throw new Exception(string.Format("{0}: expected <{1:F4}> +/- {2}, actual <{3:F4}>", label, expected, tolerance, actual));
        }

        private static void AssertSequenceEqual<T>(IList<T> expected, IList<T> actual, string label)
        {
            if (expected.Count != actual.Count || !expected.SequenceEqual(actual))
            {
                throw new Exception(string.Format(
                    "{0}: expected [{1}], actual [{2}]",
                    label,
                    string.Join(", ", expected),
                    string.Join(", ", actual)));
            }
        }

        // ---------------------------------------------------------------------
        // 1. PageRangeParser Tests
        // ---------------------------------------------------------------------

        private static void TestPageRangeParserAll()
        {
            AssertTrue(PageRangeParser.Validate("all"), "Validate('all') should be true");
            AssertTrue(PageRangeParser.Validate("  ALL  "), "Validate('  ALL  ') should be true");

            List<int> parsed = PageRangeParser.Parse("all", 5, null);
            AssertSequenceEqual(new[] { 1, 2, 3, 4, 5 }, parsed, "Parse('all', 5)");
        }

        private static void TestPageRangeParserZero()
        {
            AssertTrue(PageRangeParser.Validate("0"), "Validate('0') should be true");

            List<int> parsed = PageRangeParser.Parse("0", 10, () => 4);
            AssertSequenceEqual(new[] { 4 }, parsed, "Parse('0') with current slide 4");

            List<int> nullCallback = PageRangeParser.Parse("0", 10, null);
            AssertEqual(0, nullCallback.Count, "Parse('0') with null callback");

            List<int> outOfRangeCurrent = PageRangeParser.Parse("0", 10, () => 42);
            AssertEqual(0, outOfRangeCurrent.Count, "Parse('0') with out-of-range current slide");

            List<int> throwingCallback = PageRangeParser.Parse("0", 10, () => { throw new InvalidOperationException("No view"); });
            AssertEqual(0, throwingCallback.Count, "Parse('0') when callback throws");
        }

        private static void TestPageRangeParserCommaAndRange()
        {
            AssertTrue(PageRangeParser.Validate("1,3-5"), "Validate('1,3-5') should be true");
            List<int> parsed = PageRangeParser.Parse("1,3-5", 10, null);
            AssertSequenceEqual(new[] { 1, 3, 4, 5 }, parsed, "Parse('1,3-5', 10)");
        }

        private static void TestPageRangeParserReversedRange()
        {
            AssertTrue(PageRangeParser.Validate("5-3"), "Validate('5-3') should be true");
            List<int> parsed = PageRangeParser.Parse("5-3", 10, null);
            AssertSequenceEqual(new[] { 3, 4, 5 }, parsed, "Parse('5-3', 10)");
        }

        private static void TestPageRangeParserOutOfBounds()
        {
            AssertTrue(PageRangeParser.Validate("0,99"), "Validate('0,99') matches syntax");
            List<int> parsed = PageRangeParser.Parse("0,99", 10, null);
            AssertEqual(0, parsed.Count, "Parse('0,99', 10) should yield empty list");
        }

        private static void TestPageRangeParserInvalid()
        {
            AssertTrue(!PageRangeParser.Validate("abc"), "Validate('abc') should be false");
            AssertTrue(!PageRangeParser.Validate(""), "Validate('') should be false");
            AssertTrue(!PageRangeParser.Validate("1-2-3"), "Validate('1-2-3') should be false");

            List<int> parsed = PageRangeParser.Parse("abc", 10, null);
            AssertEqual(0, parsed.Count, "Parse('abc', 10) should yield empty list");
        }

        private static void TestPageRangeParserToContiguousRanges()
        {
            List<Tuple<int, int>> ranges = PageRangeParser.ToContiguousRanges(new List<int> { 1, 2, 3, 5, 7, 8 });
            AssertEqual(3, ranges.Count, "Contiguous range count");
            AssertEqual(Tuple.Create(1, 3), ranges[0], "Range[0]");
            AssertEqual(Tuple.Create(5, 5), ranges[1], "Range[1]");
            AssertEqual(Tuple.Create(7, 8), ranges[2], "Range[2]");
        }

        // ---------------------------------------------------------------------
        // 2. BoundingBoxDetector Tests
        // ---------------------------------------------------------------------

        private static Bitmap CreateSyntheticBitmap(int width, int height, Rectangle? contentRect)
        {
            var bmp = new Bitmap(width, height, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                if (contentRect.HasValue)
                {
                    using (var brush = new SolidBrush(Color.FromArgb(255, 20, 90, 200)))
                    {
                        g.FillRectangle(brush, contentRect.Value);
                    }
                }
            }
            return bmp;
        }

        private static void TestBoundingBoxDetectAccuracy()
        {
            using (Bitmap bmp = CreateSyntheticBitmap(400, 300, new Rectangle(120, 60, 100, 80)))
            {
                Rectangle pixelBounds = BoundingBoxDetector.DetectPixelBounds(bmp);
                AssertEqual(120, pixelBounds.Left, "PixelBounds.Left");
                AssertEqual(60, pixelBounds.Top, "PixelBounds.Top");
                AssertEqual(100, pixelBounds.Width, "PixelBounds.Width");
                AssertEqual(80, pixelBounds.Height, "PixelBounds.Height");
                AssertEqual(220, pixelBounds.Right, "PixelBounds.Right");
                AssertEqual(140, pixelBounds.Bottom, "PixelBounds.Bottom");

                NormalizedRect norm = BoundingBoxDetector.DetectNormalizedBounds(bmp);
                AssertTrue(!norm.IsEmpty, "NormalizedRect should not be empty");
                AssertClose(120.0 / 400.0, norm.Left, 1e-6, "NormalizedRect.Left");
                AssertClose(60.0 / 300.0, norm.Top, 1e-6, "NormalizedRect.Top");
                AssertClose(220.0 / 400.0, norm.Right, 1e-6, "NormalizedRect.Right");
                AssertClose(140.0 / 300.0, norm.Bottom, 1e-6, "NormalizedRect.Bottom");
            }
        }

        private static void TestBoundingBoxCropAndDpi()
        {
            using (Bitmap bmp = CreateSyntheticBitmap(400, 300, new Rectangle(120, 60, 100, 80)))
            using (Bitmap cropped = BoundingBoxDetector.CropWhiteSpace(bmp, 10, 600))
            {
                AssertEqual(120, cropped.Width, "Cropped width (100 + 2*10)");
                AssertEqual(100, cropped.Height, "Cropped height (80 + 2*10)");
                AssertClose(600.0, cropped.HorizontalResolution, 0.01, "Cropped HorizontalResolution");
                AssertClose(600.0, cropped.VerticalResolution, 0.01, "Cropped VerticalResolution");
            }
        }

        private static void TestBoundingBoxBlankWhiteImage()
        {
            using (Bitmap blank = CreateSyntheticBitmap(200, 150, null))
            {
                Rectangle pixelBounds = BoundingBoxDetector.DetectPixelBounds(blank);
                AssertTrue(pixelBounds.IsEmpty, "Blank image DetectPixelBounds should be empty");

                NormalizedRect norm = BoundingBoxDetector.DetectNormalizedBounds(blank);
                AssertTrue(norm.IsEmpty, "Blank image DetectNormalizedBounds should be empty");

                using (Bitmap result = BoundingBoxDetector.CropWhiteSpace(blank, 10, 450))
                {
                    AssertEqual(200, result.Width, "Blank image width preserved");
                    AssertEqual(150, result.Height, "Blank image height preserved");
                    AssertClose(450.0, result.HorizontalResolution, 0.01, "Blank image HorizontalResolution");
                    AssertClose(450.0, result.VerticalResolution, 0.01, "Blank image VerticalResolution");
                }
            }
        }

        // ---------------------------------------------------------------------
        // 3. OutputFileService Tests
        // ---------------------------------------------------------------------

        private static void TestOutputFileServiceUncPath()
        {
            // Must not throw ArgumentException (or any exception) on UNC paths
            OutputFileService.CheckLocalDriveFreeSpace(@"\\nonexistent-nas\share\figs");
        }

        private static void TestOutputFileServiceStagingAndCommit()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesTests_" + Guid.NewGuid().ToString("N"));
            try
            {
                OutputFileService.EnsureOutputFolderIsWritable(tempDir);

                string relativeStagingPath = OutputFileService.CreateStagingPath("relative.pdf");
                AssertEqual(Path.GetFullPath("."), Path.GetDirectoryName(relativeStagingPath),
                    "Relative output staging should resolve to the current directory");
                bool threwOnEmptyPath = false;
                try
                {
                    OutputFileService.CreateStagingPath(" ");
                }
                catch (ArgumentException)
                {
                    threwOnEmptyPath = true;
                }
                AssertTrue(threwOnEmptyPath, "CreateStagingPath should reject an empty output path");

                string targetPath = Path.Combine(tempDir, "figure1.pdf");
                File.WriteAllText(targetPath, "original-v1-content");

                string stagingPath = OutputFileService.CreateStagingPath(targetPath);
                AssertTrue(stagingPath != targetPath, "Staging path should differ from target path");
                AssertEqual(tempDir, Path.GetDirectoryName(stagingPath), "Staging directory should match target directory");

                // Empty/missing file must fail VerifyOutputFile
                bool threwOnMissing = false;
                try
                {
                    OutputFileService.VerifyOutputFile(stagingPath);
                }
                catch (IOException)
                {
                    threwOnMissing = true;
                }
                AssertTrue(threwOnMissing, "VerifyOutputFile should throw IOException when staging file does not exist");

                File.WriteAllText(stagingPath, "updated-v2-atomic-content");
                OutputFileService.VerifyOutputFile(stagingPath);

                OutputFileService.CommitOutput(stagingPath, targetPath);

                AssertTrue(File.Exists(targetPath), "Target file must exist after CommitOutput");
                AssertTrue(!File.Exists(stagingPath), "Staging file must not remain after CommitOutput");
                AssertEqual("updated-v2-atomic-content", File.ReadAllText(targetPath), "Committed file content");
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        // ---------------------------------------------------------------------
        // 4. PdfSharp Vector Crop /MediaBox & /CropBox Math Tests
        // ---------------------------------------------------------------------

        private static void TestPdfSharpVectorCropMath()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesPdfTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string sourcePdfPath = Path.Combine(tempDir, "vector_slide.pdf");
            string croppedPdfPath = Path.Combine(tempDir, "vector_slide_cropped.pdf");

            try
            {
                const double slideWidthPt = 720.0;
                const double slideHeightPt = 540.0;

                // 1) Generate a real vector PDF (720x540 pt) with a vector rectangle drawn via XGraphics
                using (var doc = new PdfDocument())
                {
                    PdfPage page = doc.AddPage();
                    page.Width = XUnit.FromPoint(slideWidthPt);
                    page.Height = XUnit.FromPoint(slideHeightPt);

                    using (XGraphics gfx = XGraphics.FromPdfPage(page))
                    {
                        var pen = new XPen(XColors.DarkBlue, 1.5);
                        var brush = new XSolidBrush(XColors.LightSteelBlue);
                        // Normalized rect [Left=0.2, Top=0.2, Right=0.7, Bottom=0.7] -> (144, 108, 360, 270)
                        gfx.DrawRectangle(pen, brush, 144.0, 108.0, 360.0, 270.0);
                    }

                    doc.Save(sourcePdfPath);
                }

                // 2) Reopen with PdfReader.Open(..., Import), rewrite MediaBox/CropBox using bottom-left PDF coordinates
                var norm = new NormalizedRect
                {
                    Left = 0.2,
                    Top = 0.2,
                    Right = 0.7,
                    Bottom = 0.7,
                    IsEmpty = false
                };
                const double marginPt = 10.0;

                double expectedWidthPt = (norm.Right - norm.Left) * slideWidthPt + 2.0 * marginPt;   // 360 + 20 = 380
                double expectedHeightPt = (norm.Bottom - norm.Top) * slideHeightPt + 2.0 * marginPt; // 270 + 20 = 290

                using (PdfDocument srcDoc = PdfReader.Open(sourcePdfPath, PdfDocumentOpenMode.Import))
                using (var outDoc = new PdfDocument())
                {
                    PdfPage imported = outDoc.AddPage(srcDoc.Pages[0]);
                    double pageW = imported.Width.Point;
                    double pageH = imported.Height.Point;

                    // Top-left normalized coordinates -> bottom-left PDF user-space coordinates
                    double llx = Math.Max(0.0, norm.Left * pageW - marginPt);
                    double urx = Math.Min(pageW, norm.Right * pageW + marginPt);
                    double lly = Math.Max(0.0, (1.0 - norm.Bottom) * pageH - marginPt);
                    double ury = Math.Min(pageH, (1.0 - norm.Top) * pageH + marginPt);

                    var cropRect = new PdfRectangle(new XPoint(llx, lly), new XPoint(urx, ury));
                    imported.MediaBox = cropRect;
                    imported.CropBox = cropRect;

                    outDoc.Save(croppedPdfPath);
                }

                // 3) Reopen cropped PDF and verify Width/Height and MediaBox/CropBox within 0.5 pt
                using (PdfDocument reopened = PdfReader.Open(croppedPdfPath, PdfDocumentOpenMode.Import))
                {
                    AssertEqual(1, reopened.PageCount, "Cropped PDF page count");
                    PdfPage page = reopened.Pages[0];

                    AssertClose(expectedWidthPt, page.Width.Point, 0.5, "Cropped page.Width.Point");
                    AssertClose(expectedHeightPt, page.Height.Point, 0.5, "Cropped page.Height.Point");
                    AssertClose(expectedWidthPt, page.MediaBox.Width, 0.5, "Cropped MediaBox.Width");
                    AssertClose(expectedHeightPt, page.MediaBox.Height, 0.5, "Cropped MediaBox.Height");
                    AssertClose(expectedWidthPt, page.CropBox.Width, 0.5, "Cropped CropBox.Width");
                    AssertClose(expectedHeightPt, page.CropBox.Height, 0.5, "Cropped CropBox.Height");
                    AssertClose(134.0, page.CropBox.X1, 0.5, "Cropped CropBox.X1 (llx)");
                    AssertClose(152.0, page.CropBox.Y1, 0.5, "Cropped CropBox.Y1 (lly)");
                    AssertClose(514.0, page.CropBox.X2, 0.5, "Cropped CropBox.X2 (urx)");
                    AssertClose(442.0, page.CropBox.Y2, 0.5, "Cropped CropBox.Y2 (ury)");
                }
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        // ---------------------------------------------------------------------
        // 5. ExportOptions Sanity Check
        // ---------------------------------------------------------------------

        private static void TestExportOptionsMarginConversions()
        {
            var opts = new ExportOptions
            {
                MarginPixels = 12,
                Format = "pdf"
            };

            AssertClose(9.0, opts.MarginPoints, 1e-4, "Vector margin at 96 px/in");
            AssertEqual(38, opts.GetMarginPixels(300), "Vector margin scaled to 300 DPI");
            AssertEqual(75, opts.GetMarginPixels(600), "Vector margin scaled to 600 DPI");
            AssertTrue(opts.IsVectorFormat, "pdf should be vector format");
            AssertTrue(!opts.IsImageFormat, "pdf should not be image format");

            opts.Format = "emf";
            AssertTrue(opts.IsVectorFormat, "emf should be vector format");

            opts.Format = "png";
            opts.Dpi = 300;
            AssertEqual(12, opts.GetMarginPixels(300), "PNG margin at 300 DPI");
            AssertClose(1.016, opts.MarginMm, 1e-4, "Physical PNG margin at 300 DPI");
            opts.Dpi = 600;
            AssertEqual(12, opts.GetMarginPixels(600), "PNG margin at 600 DPI");
            AssertClose(0.508, opts.MarginMm, 1e-4, "Physical PNG margin at 600 DPI");
        }

        private static void TestRibbonMarginPixelMillimetreLinking()
        {
            int pixels;
            AssertTrue(Ribbon1.TryParseMarginValue("1 mm", 300, out pixels), "Parse 1 mm at 300 DPI");
            AssertEqual(12, pixels, "1 mm converted to pixels at 300 DPI");

            int unitPixels;
            AssertTrue(Ribbon1.TryParseMarginValue("1.02", 300, MarginUnit.Millimetre, out unitPixels), "Bare millimetres use the selected unit");
            AssertEqual(12, unitPixels, "1.02 mm at 300 DPI is 12 px");
            AssertTrue(Ribbon1.TryParseMarginValue("0.04", 300, MarginUnit.Inch, out unitPixels), "Bare inches use the selected unit");
            AssertEqual(12, unitPixels, "0.04 in at 300 DPI is 12 px");
            AssertEqual("1.02", Ribbon1.FormatMarginEntry(12, 300, MarginUnit.Millimetre), "Entry shows only the selected unit");
        }

        // ---------------------------------------------------------------------
        // 7. Audit Fixes Verification (PNG pHYs >= 300 DPI, Pure C# SVG, EPS CLI)
        // ---------------------------------------------------------------------

        private static void TestPngExact300DpiAndTiffLzw()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesDpiTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string pngPath = Path.Combine(tempDir, "fig_300.png");
            string tifPath = Path.Combine(tempDir, "fig_600.tif");

            try
            {
                using (Bitmap bmp = CreateSyntheticBitmap(600, 400, new Rectangle(50, 50, 200, 100)))
                {
                    ImageExportService.SaveBitmapWithDpi(bmp, pngPath, "png", 300);
                    ImageExportService.SaveBitmapWithDpi(bmp, tifPath, "tif", 600);
                }

                using (Image png = Image.FromFile(pngPath))
                {
                    // Naive integer truncation (int)dpi must be >= 300 (never 299!)
                    AssertTrue((int)png.HorizontalResolution >= 300, "PNG integer-truncated HorizontalResolution must be >= 300, got " + png.HorizontalResolution);
                    AssertTrue((int)png.VerticalResolution >= 300, "PNG integer-truncated VerticalResolution must be >= 300, got " + png.VerticalResolution);
                    AssertClose(300.0, png.HorizontalResolution, 0.2, "PNG HorizontalResolution ~300");
                }

                using (Image tif = Image.FromFile(tifPath))
                {
                    AssertEqual(PixelFormat.Format24bppRgb, tif.PixelFormat, "Color TIFF must be 24bpp RGB without extra alpha channel");
                    AssertClose(600.0, tif.HorizontalResolution, 0.1, "TIFF HorizontalResolution");
                    AssertClose(600.0, tif.VerticalResolution, 0.1, "TIFF VerticalResolution");
                }

                // Uncompressed 600x400x4 = 960,000 bytes; LZW synthetic solid rect must be well under 50 KB
                long tifSize = new FileInfo(tifPath).Length;
                AssertTrue(tifSize > 0 && tifSize < 50000, "TIFF LZW size should be < 50 KB, got " + tifSize);
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        private static void TestBuiltInSvgConversionAndViewBoxCrop()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesSvgTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string pdfPath = Path.Combine(tempDir, "source.pdf");
            string svgUncroppedPath = Path.Combine(tempDir, "out_uncropped.svg");
            string svgCroppedPath = Path.Combine(tempDir, "out_cropped.svg");

            try
            {
                using (var doc = new PdfDocument())
                {
                    PdfPage page = doc.AddPage();
                    page.Width = XUnit.FromPoint(720.0);
                    page.Height = XUnit.FromPoint(540.0);
                    using (XGraphics gfx = XGraphics.FromPdfPage(page))
                    {
                        gfx.DrawRectangle(new XPen(XColors.Crimson, 2.0), new XSolidBrush(XColors.Gold), 144.0, 108.0, 360.0, 270.0);
                    }
                    doc.Save(pdfPath);
                }

                VectorTranscodeService.ConvertPdfToSvgBuiltIn(pdfPath, svgUncroppedPath, NormalizedRect.Empty, 0.0, false);
                string uncroppedSvg = File.ReadAllText(svgUncroppedPath);
                AssertTrue(uncroppedSvg.Contains("<svg"), "Uncropped SVG must contain <svg");
                AssertTrue(uncroppedSvg.Contains("720"), "Uncropped SVG must preserve 720pt width");

                var bounds = new NormalizedRect { Left = 0.2, Top = 0.2, Right = 0.7, Bottom = 0.7, IsEmpty = false };
                VectorTranscodeService.ConvertPdfToSvgBuiltIn(pdfPath, svgCroppedPath, bounds, 10.0, true);
                string croppedSvg = File.ReadAllText(svgCroppedPath);
                AssertTrue(croppedSvg.Contains("viewBox=\"134 98 380 290\""), "Cropped SVG viewBox mismatch: " + croppedSvg.Substring(0, Math.Min(250, croppedSvg.Length)));
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        private static void TestEpsArgumentsAndCodeBaseResolution()
        {
            string popplerArgs = VectorTranscodeService.BuildEpsArguments(@"C:\tools\pdftocairo.exe", "in.pdf", "out.eps", false, false);
            AssertTrue(popplerArgs.Contains("-eps -f 1 -l 1"), "Poppler EPS args must include -eps -f 1 -l 1: " + popplerArgs);

            string gsArgs = VectorTranscodeService.BuildEpsArguments(@"C:\Program Files\gs\gs10.04.0\bin\gswin64c.exe", "in.pdf", "out.eps", true, true);
            AssertTrue(gsArgs.Contains("-sDEVICE=eps2write") && gsArgs.Contains("-dNoOutputFonts"), "Ghostscript EPS args mismatch: " + gsArgs);

            string inkscapeArgs = VectorTranscodeService.BuildEpsArguments(@"C:\Program Files\Inkscape\bin\inkscape.exe", "in.pdf", "out.eps", true, true);
            AssertTrue(inkscapeArgs.Contains("--pdf-page=1") && inkscapeArgs.Contains("--export-text-to-path"), "Inkscape EPS args mismatch: " + inkscapeArgs);
            AssertTrue(!inkscapeArgs.Contains("--export-area-drawing"), "Inkscape must not substitute a different crop rectangle");

            var cropBounds = new NormalizedRect { Left = 0.25, Top = 0.25, Right = 0.75, Bottom = 0.75, IsEmpty = false };
            string croppedPoppler = VectorTranscodeService.BuildEpsArguments(
                @"C:\tools\pdftocairo.exe",
                "in.pdf",
                "out.eps",
                false,
                true,
                cropBounds,
                0,
                720,
                540);
            AssertTrue(croppedPoppler.Contains("-r 72"), "pdftocairo crop must use 72 DPI: " + croppedPoppler);
            AssertTrue(croppedPoppler.Contains("-x 180") && croppedPoppler.Contains("-y 135"), "pdftocairo crop origin mismatch: " + croppedPoppler);
            AssertTrue(croppedPoppler.Contains("-W 360") && croppedPoppler.Contains("-H 270"), "pdftocairo crop size mismatch: " + croppedPoppler);

            IList<string> dirs = VectorTranscodeService.GetCandidateAddInDirectories();
            AssertTrue(dirs != null && dirs.Count >= 1, "GetCandidateAddInDirectories must return at least 1 directory");
        }

        // ---------------------------------------------------------------------
        // 8. v7.1 8-Bit Grayscale & Clean Local-Font SVG Verification
        // ---------------------------------------------------------------------

        private static Bitmap CreateRichColorBitmap(int width, int height)
        {
            var bmp = new Bitmap(width, height, PixelFormat.Format32bppArgb);
            var rect = new Rectangle(0, 0, width, height);
            BitmapData data = bmp.LockBits(rect, ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
            try
            {
                int stride = Math.Abs(data.Stride);
                byte[] row = new byte[stride];
                for (int y = 0; y < height; y++)
                {
                    for (int x = 0; x < width; x++)
                    {
                        int o = x * 4;
                        row[o] = (byte)((x * 73 + y * 29 + 160) & 0xFF);     // B
                        row[o + 1] = (byte)((x * 17 + y * 53 + 80) & 0xFF);  // G
                        row[o + 2] = (byte)((x * 37 + y * 13) & 0xFF);       // R
                        row[o + 3] = 255;                                    // A
                    }
                    IntPtr rowPtr = new IntPtr(data.Scan0.ToInt64() + (long)y * data.Stride);
                    System.Runtime.InteropServices.Marshal.Copy(row, 0, rowPtr, stride);
                }
            }
            finally
            {
                bmp.UnlockBits(data);
            }
            return bmp;
        }

        private static void Test8BitGrayscaleDpiAndSizeReduction()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesGrayTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);

            string colorTifPath = Path.Combine(tempDir, "color_600.tif");
            string grayTifPath = Path.Combine(tempDir, "gray_600.tif");
            string colorPngPath = Path.Combine(tempDir, "color_300.png");
            string grayPngPath = Path.Combine(tempDir, "gray_300.png");

            try
            {
                using (Bitmap colorBmp = CreateRichColorBitmap(600, 400))
                {
                    ImageExportService.SaveBitmapWithDpi(colorBmp, colorTifPath, "tif", 600, false);
                    ImageExportService.SaveBitmapWithDpi(colorBmp, grayTifPath, "tif", 600, true);
                    ImageExportService.SaveBitmapWithDpi(colorBmp, colorPngPath, "png", 300, false);
                    ImageExportService.SaveBitmapWithDpi(colorBmp, grayPngPath, "png", 300, true);
                }

                using (Image grayTif = Image.FromFile(grayTifPath))
                {
                    AssertEqual(PixelFormat.Format8bppIndexed, grayTif.PixelFormat, "Grayscale TIFF PixelFormat");
                    AssertClose(600.0, grayTif.HorizontalResolution, 0.1, "Grayscale TIFF HorizontalResolution");
                    AssertClose(600.0, grayTif.VerticalResolution, 0.1, "Grayscale TIFF VerticalResolution");
                }

                using (Image grayPng = Image.FromFile(grayPngPath))
                {
                    AssertTrue((int)grayPng.HorizontalResolution >= 300,
                        "Grayscale PNG integer-truncated HorizontalResolution must be >= 300, got " + grayPng.HorizontalResolution);
                    AssertTrue((int)grayPng.VerticalResolution >= 300,
                        "Grayscale PNG integer-truncated VerticalResolution must be >= 300, got " + grayPng.VerticalResolution);
                    AssertClose(300.0, grayPng.HorizontalResolution, 0.2, "Grayscale PNG HorizontalResolution ~300");
                }

                long colorTifSize = new FileInfo(colorTifPath).Length;
                long grayTifSize = new FileInfo(grayTifPath).Length;
                AssertTrue(grayTifSize > 0 && grayTifSize < colorTifSize,
                    string.Format("8-bit grayscale TIFF ({0} B) should be smaller than color TIFF ({1} B)", grayTifSize, colorTifSize));

                long colorPngSize = new FileInfo(colorPngPath).Length;
                long grayPngSize = new FileInfo(grayPngPath).Length;
                AssertTrue(grayPngSize > 0 && grayPngSize < colorPngSize,
                    string.Format("8-bit grayscale PNG ({0} B) should be smaller than color PNG ({1} B)", grayPngSize, colorPngSize));

                // Verify ITU-R BT.601 integer luminance conversion on pure Red (255,0,0) and pure White (255,255,255)
                using (var redBmp = new Bitmap(8, 8, PixelFormat.Format32bppArgb))
                {
                    using (Graphics g = Graphics.FromImage(redBmp))
                    {
                        g.Clear(Color.FromArgb(255, 255, 0, 0));
                    }
                    using (Bitmap grayRed = ImageExportService.ConvertTo8BppGrayscale(redBmp, 300))
                    {
                        AssertEqual(PixelFormat.Format8bppIndexed, grayRed.PixelFormat, "ConvertTo8BppGrayscale(Red) PixelFormat");
                        Color redLum = grayRed.GetPixel(4, 4);
                        AssertClose(76.0, redLum.R, 1.5, "Pure Red (255,0,0) BT.601 luminance (~76)");
                        AssertEqual(redLum.R, redLum.G, "Pure Red grayscale R==G");
                        AssertEqual(redLum.R, redLum.B, "Pure Red grayscale R==B");
                    }
                }

                using (var whiteBmp = new Bitmap(8, 8, PixelFormat.Format32bppArgb))
                {
                    using (Graphics g = Graphics.FromImage(whiteBmp))
                    {
                        g.Clear(Color.FromArgb(255, 255, 255, 255));
                    }
                    using (Bitmap grayWhite = ImageExportService.ConvertTo8BppGrayscale(whiteBmp, 300))
                    {
                        Color whiteLum = grayWhite.GetPixel(4, 4);
                        AssertEqual((byte)255, whiteLum.R, "Pure White (255,255,255) BT.601 luminance");
                        AssertEqual((byte)255, whiteLum.G, "Pure White grayscale G");
                        AssertEqual((byte)255, whiteLum.B, "Pure White grayscale B");
                    }
                }

                using (var alphaBmp = new Bitmap(8, 8, PixelFormat.Format32bppArgb))
                {
                    alphaBmp.SetPixel(1, 1, Color.FromArgb(0, 255, 0, 0));
                    alphaBmp.SetPixel(2, 2, Color.FromArgb(128, 0, 0, 0));
                    using (Bitmap grayAlpha = ImageExportService.ConvertTo8BppGrayscale(alphaBmp, 300))
                    {
                        AssertEqual((byte)255, grayAlpha.GetPixel(1, 1).R,
                            "Transparent pixels must flatten over white");
                        AssertClose(127.0, grayAlpha.GetPixel(2, 2).R, 1.0,
                            "Half-transparent black must flatten over white");
                    }
                }
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        private static void TestSvgUsesCleanLocalFontsNoWoffBloat()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesSvgFontTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string pdfPath = Path.Combine(tempDir, "text_slide.pdf");
            string svgPath = Path.Combine(tempDir, "text_slide.svg");

            try
            {
                using (var doc = new PdfDocument())
                {
                    PdfPage page = doc.AddPage();
                    page.Width = XUnit.FromPoint(720.0);
                    page.Height = XUnit.FromPoint(540.0);
                    using (XGraphics gfx = XGraphics.FromPdfPage(page))
                    {
                        var font = new XFont("Arial", 12);
                        gfx.DrawString("Figure 1a: Scale bar 10 um", font, XBrushes.Black, new XPoint(100.0, 120.0));
                    }
                    doc.Save(pdfPath);
                }

                VectorTranscodeService.ConvertPdfToSvgBuiltIn(pdfPath, svgPath, NormalizedRect.Empty, 0.0, false);
                AssertTrue(File.Exists(svgPath), "Generated SVG file must exist");

                string svgContent = File.ReadAllText(svgPath);
                AssertTrue(svgContent.Contains("<svg"), "SVG output must contain <svg root element");
                AssertTrue(svgContent.Contains("Arial"), "SVG output must contain clean local font 'Arial'");
                AssertTrue(svgContent.IndexOf("data:font/woff", StringComparison.OrdinalIgnoreCase) < 0 &&
                           svgContent.IndexOf("data:application/font-woff", StringComparison.OrdinalIgnoreCase) < 0,
                    "SVG output must NOT embed data:font/woff base64 bloat");
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        private static void TestFluentIconRendererAllIcons()
        {
            using (Bitmap b1 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateExportIcon())
            using (Bitmap b2 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateSaveAsIcon())
            using (Bitmap b3 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateFolderIcon())
            using (Bitmap b4 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateInspectRulerIcon())
            using (Bitmap b5 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateOpenFolderIcon())
            using (Bitmap b6 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateGuideIcon())
            using (Bitmap b7 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateAboutIcon())
            using (Bitmap b8 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateHelpLargeIcon())
            using (Bitmap b9 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreatePreviewIcon())
            using (Bitmap b10 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateLocateIcon())
            using (Bitmap b11 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateNamingIcon())
            using (Bitmap b12 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateMarginUnitIcon())
            using (Bitmap b13 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateFormatFieldIcon())
            using (Bitmap b14 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateDpiFieldIcon())
            using (Bitmap b15 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateScopeFieldIcon())
            using (Bitmap b16 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreatePageFieldIcon())
            using (Bitmap b17 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateCropFieldIcon())
            using (Bitmap b18 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateMarginFieldIcon())
            using (Bitmap b19 = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreateReportIcon())
            using (Bitmap presets = ExportSlidesWithDPIDoing.UI.FluentIconRenderer.CreatePresetIcon())
            {
                AssertEqual(64, b1.Width, "ExportIcon width");
                AssertEqual(64, b1.Height, "ExportIcon height");
                AssertEqual(new Size(64, 64), b2.Size, "Large save-as icon");
                AssertEqual(64, b3.Width, "FolderIcon width");
                AssertEqual(64, b4.Width, "InspectRulerIcon width");
                AssertEqual(64, b8.Width, "HelpLargeIcon width");
                AssertEqual(32, b5.Width, "OpenFolderIcon width");
                AssertEqual(32, b6.Width, "GuideIcon width");
                AssertEqual(32, b7.Width, "AboutIcon width");
                AssertEqual(new Size(32, 32), b9.Size, "Small preview icon");
                AssertEqual(new Size(64, 64), presets.Size, "Large presets icon");
                foreach (Bitmap icon in new[] { b2, b9, b19, presets })
                {
                    Rectangle bounds = BoundingBoxDetector.DetectPixelBounds(icon, true);
                    AssertTrue(bounds.Width > icon.Width / 2 && bounds.Height > icon.Height / 2,
                        "Ribbon icon should fill the canvas");
                    AssertTrue(bounds.Left > 0 && bounds.Top > 0 && bounds.Right < icon.Width && bounds.Bottom < icon.Height,
                        "Ribbon icon should not touch the edge");
                }
                AssertEqual(32, b10.Width, "LocateIcon width");
                AssertEqual(32, b11.Width, "NamingIcon width");
                AssertEqual(32, b12.Width, "MarginUnitIcon width");
                AssertEqual(32, b13.Width, "FormatFieldIcon width");
                AssertEqual(32, b14.Width, "DpiFieldIcon width");
                AssertEqual(32, b15.Width, "ScopeFieldIcon width");
                AssertEqual(32, b16.Width, "PageFieldIcon width");
                AssertEqual(32, b17.Width, "CropFieldIcon width");
                AssertEqual(32, b18.Width, "MarginFieldIcon width");
                AssertEqual(32, b19.Width, "ReportIcon width");
                AssertEqual(PixelFormat.Format32bppArgb, b1.PixelFormat, "ExportIcon pixel format");
                AssertEqual(PixelFormat.Format32bppArgb, b8.PixelFormat, "HelpLargeIcon pixel format");
                AssertEqual(PixelFormat.Format32bppArgb, b13.PixelFormat, "FormatFieldIcon pixel format");
                AssertEqual(PixelFormat.Format32bppArgb, b19.PixelFormat, "ReportIcon pixel format");
            }
        }

        private static void TestFileNameTemplatePresetsAndPadding()
        {
            var opts = new ExportOptions
            {
                Format = "png",
                Dpi = 600,
                FileNameTemplate = "{文稿名}_{页码}_{格式}",
                PageNumberPadding = 3,
                ExportSelectionOnly = false,
                AppendTimestamp = false
            };

            string name1 = FileNameTemplateService.BuildFileName(opts, "My Paper.pptx", 2, 1, ".png", "20261130120000000");
            AssertEqual("My_Paper_002_png.png", name1, "Zero-padded deck_page_format template");

            opts.FileNameTemplate = "Figure_{页码}";
            opts.PageNumberPadding = 2;
            opts.ExportSelectionOnly = true;
            string name2 = FileNameTemplateService.BuildFileName(opts, "Deck.pptx", 5, 1, ".pdf", "20261130120000000");
            AssertEqual("Figure_05_Selection.pdf", name2, "Figure template with selection suffix");

            opts.FileNameTemplate = "Graphical_Abstract";
            opts.ExportSelectionOnly = false;
            string name3 = FileNameTemplateService.BuildFileName(opts, "Deck.pptx", 1, 1, ".tif", "20261130120000000");
            AssertEqual("Graphical_Abstract.tif", name3, "Graphical_Abstract preset");

            opts.FileNameTemplate = ExportOptions.DefaultFileNameTemplate;
            opts.PageNumberPadding = 1;
            opts.Format = "pdf";
            string mergedName = FileNameTemplateService.BuildFileName(opts, "Demo.pptx", null, 1, ".pdf", "20261130120000000");
            AssertEqual("Demo.pdf", mergedName, "Default template merged PDF name");
        }

        private static void TestFileNameOverwritePolicies()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesNamingTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string target = Path.Combine(tempDir, "Figure_01.pdf");
                File.WriteAllText(target, "existing");

                bool skip;
                string overwritePath = FileNameTemplateService.ResolveTargetPath(target, FileOverwritePolicy.Overwrite, out skip);
                AssertTrue(!skip, "Overwrite policy must not skip");
                AssertEqual(target, overwritePath, "Overwrite policy keeps target path");

                string skipPath = FileNameTemplateService.ResolveTargetPath(target, FileOverwritePolicy.Skip, out skip);
                AssertTrue(skip, "Skip policy must skip existing file");
                AssertEqual(target, skipPath, "Skip policy returns original path");

                string rename1 = FileNameTemplateService.ResolveTargetPath(target, FileOverwritePolicy.AutoRename, out skip);
                AssertTrue(!skip, "AutoRename policy must not skip");
                AssertEqual(Path.Combine(tempDir, "Figure_01_1.pdf"), rename1, "AutoRename first suffix");

                File.WriteAllText(rename1, "existing_1");
                string rename2 = FileNameTemplateService.ResolveTargetPath(target, FileOverwritePolicy.AutoRename, out skip);
                AssertEqual(Path.Combine(tempDir, "Figure_01_2.pdf"), rename2, "AutoRename second suffix");
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        private static void TestExportReportPerPageLogging()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesReportTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                var report = new ExportReport
                {
                    OutputFolder = tempDir,
                    Format = "pdf"
                };
                report.Records.Add(new ExportPageRecord
                {
                    SlideNumber = 1,
                    OutputPath = Path.Combine(tempDir, "Fig_1.pdf"),
                    Format = "pdf",
                    Status = ExportPageStatus.SuccessVector,
                    ModeDescription = "真矢量 PDF"
                });
                report.Records.Add(new ExportPageRecord
                {
                    SlideNumber = 2,
                    OutputPath = Path.Combine(tempDir, "Fig_2.pdf"),
                    Format = "pdf",
                    Status = ExportPageStatus.SuccessVectorUncropped,
                    ModeDescription = "真矢量 PDF（未裁切）",
                    Detail = "裁切失败，已保留 PowerPoint 原生矢量，没有改成位图。"
                });

                AssertTrue(report.HasUncroppedVector, "Report must flag uncropped vector pages");
                AssertTrue(!report.HasFailures, "Report must not flag failures");

                string reportPath = report.SaveToFolder(tempDir);
                AssertTrue(File.Exists(reportPath), "Saved report file must exist");
                string content = File.ReadAllText(reportPath);
                AssertTrue(content.Contains("[第 1 页] 真矢量 PDF"), "Report must record page 1 vector status");
                AssertTrue(content.Contains("[第 2 页] 真矢量 PDF（未裁切）"), "Report must record page 2 uncropped vector");
                AssertTrue(content.Contains("没有改成位图"), "Report must record why cropping was skipped");
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        private static void TestRibbonScopeCropModesAndBareMargin()
        {
            bool selOnly;
            AssertTrue(Ribbon1.TryParseScopeMode("按页码范围", out selOnly) && !selOnly, "Scope mode page range");
            AssertTrue(Ribbon1.TryParseScopeMode("仅选中图形", out selOnly) && selOnly, "Scope mode selection only");
            AssertTrue(!Ribbon1.TryParseScopeMode("invalid", out selOnly), "Reject invalid scope mode");
            AssertEqual("按页码范围", Ribbon1.FormatScopeMode(false), "FormatScopeMode(false)");
            AssertEqual("仅选中图形", Ribbon1.FormatScopeMode(true), "FormatScopeMode(true)");

            bool crop;
            AssertTrue(Ribbon1.TryParseCropMode("自动裁白边", out crop) && crop, "Crop mode auto");
            AssertTrue(Ribbon1.TryParseCropMode("保留原白边", out crop) && !crop, "Crop mode keep");
            AssertTrue(!Ribbon1.TryParseCropMode("invalid", out crop), "Reject invalid crop mode");
            AssertEqual("自动裁白边", Ribbon1.FormatCropMode(true), "FormatCropMode(true)");
            AssertEqual("保留原白边", Ribbon1.FormatCropMode(false), "FormatCropMode(false)");

            int px;
            AssertTrue(Ribbon1.TryParseMarginValue("12", 300, MarginUnit.Pixel, out px) && px == 12, "Bare number '12' parses cleanly as 12 px");
            AssertEqual("12", Ribbon1.FormatMarginEntry(12, 300, MarginUnit.Pixel), "Displayed margin entry hides unit suffix");
        }

        private static void TestPageRangeZeroInsideList()
        {
            List<string> omitted;
            List<int> parsed = PageRangeParser.Parse("0,2", 10, () => 4, out omitted);
            AssertSequenceEqual(new[] { 2, 4 }, parsed, "Parse('0,2') includes the current slide");
            AssertEqual(0, omitted.Count, "In-range current slide is not omitted");

            List<int> dropped = PageRangeParser.Parse("1,99", 10, () => 1, out omitted);
            AssertSequenceEqual(new[] { 1 }, dropped, "Out-of-range page is dropped");
            AssertEqual(1, omitted.Count, "Out-of-range token is reported");
            AssertEqual("99", omitted[0], "Omitted token is 99");
        }

        private static void TestFileNameDollarTimestampAndClaim()
        {
            var opts = new ExportOptions
            {
                Format = "png",
                Dpi = 300,
                FileNameTemplate = "{文稿名}",
                AppendTimestamp = false,
                PageNumberPadding = 1
            };
            string dollarName = FileNameTemplateService.BuildFileName(opts, "Fig$&Final.pptx", 1, 1, ".png", "20260101120000123");
            AssertEqual("Fig$&Final.png", dollarName, "Dollar signs in the deck name stay literal");

            opts.FileNameTemplate = "{文稿名}_{时间}";
            opts.AppendTimestamp = true;
            string stamped = FileNameTemplateService.BuildFileName(opts, "Deck.pptx", 1, 1, ".png", "20260101120000123");
            AssertTrue(stamped.Contains("120000"), "Time token is still expanded");
            AssertTrue(stamped.Contains("20260101120000123"), "Timestamp checkbox still appends when only {时间} is present");

            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesClaim_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string desired = Path.Combine(tempDir, "Graphical_Abstract.tif");
                var claimed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                bool skip;
                string first = FileNameTemplateService.ResolveTargetPath(desired, FileOverwritePolicy.Overwrite, claimed, out skip);
                string second = FileNameTemplateService.ResolveTargetPath(desired, FileOverwritePolicy.Overwrite, claimed, out skip);
                AssertEqual(desired, first, "First same-run path keeps the requested name");
                AssertTrue(!skip, "Claimed collision is renamed, not skipped");
                AssertTrue(!string.Equals(first, second, StringComparison.OrdinalIgnoreCase), "Second slide must not reuse the claimed path");
                AssertTrue(second.IndexOf("_1", StringComparison.OrdinalIgnoreCase) >= 0, "Collision uses a numeric suffix");
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        private static void TestRetargetPhysicalMargin()
        {
            var opts = new ExportOptions
            {
                Format = "png",
                Dpi = 300,
                MarginUnit = MarginUnit.Millimetre,
                MarginPixels = 12
            };
            opts.Dpi = 600;
            opts.RetargetMarginPixels(300);
            AssertEqual(24, opts.MarginPixels, "Millimetre margin keeps its physical size when DPI doubles");

            opts.Format = "pdf";
            opts.RetargetMarginPixels(600);
            AssertEqual(4, opts.MarginPixels, "Same physical margin retargets to the 96 DPI vector reference");
        }

        private static void TestGrayscaleJpegAndDpiCap()
        {
            AssertEqual(614, ImageExportService.MaxDpiForSlide(960f, 540f), "16:9 slide max DPI under the 8192 px cap");

            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesJpeg_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string jpegPath = Path.Combine(tempDir, "gray.jpg");
                using (Bitmap source = new Bitmap(32, 24, PixelFormat.Format32bppArgb))
                {
                    for (int y = 0; y < source.Height; y++)
                    {
                        for (int x = 0; x < source.Width; x++)
                            source.SetPixel(x, y, Color.FromArgb(255, 40, 80, 160));
                    }
                    ImageExportService.SaveBitmapWithDpi(source, jpegPath, "jpg", 300, true);
                }

                AssertTrue(new FileInfo(jpegPath).Length > 0, "Grayscale JPEG must be written");
                using (Image saved = Image.FromFile(jpegPath))
                {
                    AssertEqual(32, saved.Width, "JPEG width");
                    AssertEqual(24, saved.Height, "JPEG height");
                }
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }

        private static void TestTransparentPngPreservesOpaqueWhite()
        {
            using (var bmp = new Bitmap(200, 120, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.Transparent);
                    // Pure white opaque label on the left, colored bar on the right
                    using (var whiteBrush = new SolidBrush(Color.FromArgb(255, 255, 255, 255)))
                    using (var blueBrush = new SolidBrush(Color.FromArgb(255, 30, 100, 200)))
                    {
                        g.FillRectangle(whiteBrush, 20, 30, 30, 40);
                        g.FillRectangle(blueBrush, 100, 40, 40, 50);
                    }
                }

                // Legacy white-background mode ignores opaque white
                Rectangle whiteBgBounds = BoundingBoxDetector.DetectPixelBounds(bmp, alphaOnlyBackground: false);
                AssertEqual(100, whiteBgBounds.Left, "White-background mode ignores white foreground");

                // Transparent mode MUST preserve opaque white elements
                Rectangle alphaBounds = BoundingBoxDetector.DetectPixelBounds(bmp, alphaOnlyBackground: true);
                AssertEqual(20, alphaBounds.Left, "Alpha-only mode preserves white foreground Left");
                AssertEqual(30, alphaBounds.Top, "Alpha-only mode preserves white foreground Top");
                AssertEqual(140, alphaBounds.Right, "Alpha-only mode Right");
                AssertEqual(90, alphaBounds.Bottom, "Alpha-only mode Bottom");

                using (Bitmap cropped = BoundingBoxDetector.CropWhiteSpace(bmp, 4, 300, alphaOnlyBackground: true))
                {
                    AssertEqual(128, cropped.Width, "Transparent crop width (120 + 2*4)");
                    AssertEqual(68, cropped.Height, "Transparent crop height (60 + 2*4)");
                }
            }
        }

        private static void TestInwardScanScatteredPixels()
        {
            using (var bmp = new Bitmap(160, 100, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.White);
                }
                // Place 4 extreme pixels on different rows/columns
                bmp.SetPixel(80, 12, Color.Black);   // top
                bmp.SetPixel(15, 55, Color.Black);   // left
                bmp.SetPixel(142, 40, Color.Black);  // right
                bmp.SetPixel(70, 88, Color.Black);   // bottom

                Rectangle bounds = BoundingBoxDetector.DetectPixelBounds(bmp);
                AssertEqual(15, bounds.Left, "Inward scan Left");
                AssertEqual(12, bounds.Top, "Inward scan Top");
                AssertEqual(143, bounds.Right, "Inward scan Right");
                AssertEqual(89, bounds.Bottom, "Inward scan Bottom");
            }
        }

        private static void TestSettingsServiceXmlRoundTrip()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "ExportSlidesSettingsTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string settingsPath = Path.Combine(tempDir, "settings.xml");
            try
            {
                var input = new ExportOptions
                {
                    OutputFolder = @"D:\Figures\Paper1",
                    Format = "tif",
                    Dpi = 600,
                    CropWhiteSpace = true,
                    MarginPixels = 16,
                    MarginUnit = MarginUnit.Millimetre,
                    PdfSplitPerSlide = false,
                    Grayscale = true,
                    AppendTimestamp = true,
                    TransparentBackground = false,
                    PageRangeText = "1-3,5",
                    ExportSelectionOnly = true,
                    FileNameTemplate = "Figure_{页码}",
                    PageNumberPadding = 2,
                    OverwritePolicy = FileOverwritePolicy.AutoRename
                };

                SettingsService.SaveToFile(input, settingsPath);
                AssertTrue(File.Exists(settingsPath), "settings.xml must be created");

                ExportOptions loaded = SettingsService.LoadFromFile(settingsPath);
                AssertTrue(loaded != null, "LoadFromFile must return options");
                AssertEqual(input.OutputFolder, loaded.OutputFolder, "OutputFolder");
                AssertEqual(input.Format, loaded.Format, "Format");
                AssertEqual(input.Dpi, loaded.Dpi, "Dpi");
                AssertEqual(input.MarginPixels, loaded.MarginPixels, "MarginPixels");
                AssertEqual(input.MarginUnit, loaded.MarginUnit, "MarginUnit");
                AssertEqual(input.PdfSplitPerSlide, loaded.PdfSplitPerSlide, "PdfSplitPerSlide");
                AssertEqual(input.Grayscale, loaded.Grayscale, "Grayscale");
                AssertEqual(input.AppendTimestamp, loaded.AppendTimestamp, "AppendTimestamp");
                AssertEqual(input.PageRangeText, loaded.PageRangeText, "PageRangeText");
                AssertEqual(input.ExportSelectionOnly, loaded.ExportSelectionOnly, "ExportSelectionOnly");
                AssertEqual(input.FileNameTemplate, loaded.FileNameTemplate, "FileNameTemplate");
                AssertEqual(input.PageNumberPadding, loaded.PageNumberPadding, "PageNumberPadding");
                AssertEqual(input.OverwritePolicy, loaded.OverwritePolicy, "OverwritePolicy");
            }
            finally
            {
                if (Directory.Exists(tempDir))
                    Directory.Delete(tempDir, true);
            }
        }
    }
}
