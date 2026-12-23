using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using ExportSlidesWithDPIDoing.Models;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace ExportSlidesWithDPIDoing.Services
{
    public sealed class ExportPreviewResult : IDisposable
    {
        public int SlideNumber { get; set; }
        public bool IsSelectionOnly { get; set; }
        public string OutputFileName { get; set; }
        public string Format { get; set; }
        public int TargetDpi { get; set; }
        public bool IsVectorFormat { get; set; }
        public bool CropWhiteSpace { get; set; }
        public int MarginPixels { get; set; }
        public MarginUnit MarginUnit { get; set; }
        public double MarginMm { get; set; }
        public bool TransparentBackground { get; set; }
        public bool Grayscale { get; set; }
        public int ExpectedPixelWidth { get; set; }
        public int ExpectedPixelHeight { get; set; }
        public double ExpectedWidthMm { get; set; }
        public double ExpectedHeightMm { get; set; }
        public Rectangle ContentRectInPreview { get; set; }
        public Bitmap PreviewBitmap { get; set; }

        public void Dispose()
        {
            if (PreviewBitmap != null)
            {
                PreviewBitmap.Dispose();
                PreviewBitmap = null;
            }
        }
    }

    public static class ImageExportService
    {
        private static readonly uint[] Crc32Table = BuildCrc32Table();

        public static void CalculatePixelDimensions(float slideWidthPt, float slideHeightPt, int dpi, out int width, out int height)
        {
            width = (int)Math.Round((double)slideWidthPt * dpi / 72.0);
            height = (int)Math.Round((double)slideHeightPt * dpi / 72.0);
        }

        public static int MaxDpiForSlide(float slideWidthPt, float slideHeightPt)
        {
            double widthLimit = slideWidthPt > 0.01f
                ? ExportOptions.MaxSafePixelDimension * 72.0 / slideWidthPt
                : ExportOptions.DefaultDpi;
            double heightLimit = slideHeightPt > 0.01f
                ? ExportOptions.MaxSafePixelDimension * 72.0 / slideHeightPt
                : ExportOptions.DefaultDpi;
            int maxDpi = (int)Math.Floor(Math.Min(widthLimit, heightLimit));
            return Math.Max(1, maxDpi);
        }

        public static void ValidatePixelDimensions(int width, int height)
        {
            if (width <= 0 || height <= 0)
            {
                throw new InvalidOperationException(string.Format(
                    "计算得到的导出图像尺寸无效（{0} x {1} 像素）。请检查幻灯片尺寸与 DPI 设置。",
                    width,
                    height));
            }

            if (width > ExportOptions.MaxSafePixelDimension || height > ExportOptions.MaxSafePixelDimension)
            {
                throw new InvalidOperationException(string.Format(
                    "导出图像尺寸（{0} x {1} 像素）超过安全上限（{2} 像素），可能导致 PowerPoint 导出失败或内存不足。请适当降低 DPI，或改用矢量 PDF 格式导出。",
                    width,
                    height,
                    ExportOptions.MaxSafePixelDimension));
            }
        }

        public static void ExportSlideAsImage(PowerPoint.Presentation pres, int slideNumber, ExportOptions options, string outputPath)
        {
            if (pres == null)
                throw new ArgumentNullException("pres");
            if (options == null)
                throw new ArgumentNullException("options");
            if (string.IsNullOrWhiteSpace(outputPath))
                throw new ArgumentException("输出文件路径不能为空。", "outputPath");

            int outputWidth;
            int outputHeight;
            float slideWidthPt;
            float slideHeightPt;
            PowerPoint.PageSetup pageSetup = null;
            try
            {
                pageSetup = pres.PageSetup;
                slideWidthPt = pageSetup.SlideWidth;
                slideHeightPt = pageSetup.SlideHeight;
                CalculatePixelDimensions(slideWidthPt, slideHeightPt, options.Dpi, out outputWidth, out outputHeight);
            }
            finally
            {
                OutputFileService.ReleaseComObject(pageSetup);
            }

            if (outputWidth > ExportOptions.MaxSafePixelDimension || outputHeight > ExportOptions.MaxSafePixelDimension)
            {
                int maxDpi = MaxDpiForSlide(slideWidthPt, slideHeightPt);
                throw new InvalidOperationException(string.Format(
                    "当前幻灯片在 {0} DPI 下为 {1}×{2} 像素，超过 {3} 像素上限。请将位图精度降到 {4} DPI 以内，或改用矢量 PDF。",
                    options.Dpi,
                    outputWidth,
                    outputHeight,
                    ExportOptions.MaxSafePixelDimension,
                    maxDpi));
            }

            ValidatePixelDimensions(outputWidth, outputHeight);

            string stagingPath = OutputFileService.CreateStagingPath(outputPath);
            try
            {
                using (var tempFile = new OutputFileService.TempFile("png"))
                {
                    bool transparentPng = options.TransparentBackground &&
                                          !options.Grayscale &&
                                          string.Equals(options.Format, "png", StringComparison.OrdinalIgnoreCase);
                    int safeDpi = Math.Max(1, options.Dpi);
                    using (Image sourceImage = ExportSlideRawPng(pres, slideNumber, slideWidthPt, slideHeightPt,
                        outputWidth, outputHeight, transparentPng, tempFile.Path))
                    {
                        // Avoid duplicating the full slide when no crop is needed.
                        Bitmap source = sourceImage as Bitmap;
                        if (!options.CropWhiteSpace && source != null)
                        {
                            source.SetResolution(safeDpi, safeDpi);
                            SaveBitmapWithDpi(source, stagingPath, options.Format, safeDpi, options.Grayscale, options.TiffLzw, options.JpegQuality);
                        }
                        else
                        {
                            using (Bitmap output = options.CropWhiteSpace
                                ? BoundingBoxDetector.CropWhiteSpace(sourceImage, options.GetMarginPixels(safeDpi), safeDpi, transparentPng)
                                : CloneWithDpi(sourceImage, safeDpi))
                                SaveBitmapWithDpi(output, stagingPath, options.Format, safeDpi, options.Grayscale, options.TiffLzw, options.JpegQuality);
                        }
                    }
                }

                OutputFileService.VerifyOutputFile(stagingPath);
                OutputFileService.CommitOutput(stagingPath, outputPath);
            }
            finally
            {
                OutputFileService.SafeDelete(stagingPath);
            }
        }

        public static ExportPreviewResult CaptureExportPreview(
            PowerPoint.Presentation pres,
            int slideNumber,
            ExportOptions options,
            string outputFileName)
        {
            if (pres == null)
                throw new ArgumentNullException("pres");
            if (options == null)
                throw new ArgumentNullException("options");

            int targetDpi = options.IsImageFormat
                ? Math.Max(1, options.Dpi)
                : Math.Max(ExportOptions.DefaultDpi, options.Dpi);
            const int previewDpi = 150;

            float slideWidthPt;
            float slideHeightPt;
            PowerPoint.PageSetup pageSetup = null;
            try
            {
                pageSetup = pres.PageSetup;
                slideWidthPt = pageSetup.SlideWidth;
                slideHeightPt = pageSetup.SlideHeight;
            }
            finally
            {
                OutputFileService.ReleaseComObject(pageSetup);
            }

            int fullTargetW;
            int fullTargetH;
            CalculatePixelDimensions(slideWidthPt, slideHeightPt, targetDpi, out fullTargetW, out fullTargetH);

            int previewRawW;
            int previewRawH;
            CalculatePixelDimensions(slideWidthPt, slideHeightPt, previewDpi, out previewRawW, out previewRawH);
            previewRawW = Math.Max(16, previewRawW);
            previewRawH = Math.Max(16, previewRawH);

            bool transparentPng = options.TransparentBackground &&
                                  !options.Grayscale &&
                                  string.Equals(options.Format, "png", StringComparison.OrdinalIgnoreCase);

            using (var tempFile = new OutputFileService.TempFile("png"))
            {
                using (Image rawImage = ExportSlideRawPng(pres, slideNumber, slideWidthPt, slideHeightPt,
                    previewRawW, previewRawH, transparentPng, tempFile.Path))
                {
                    Rectangle rawPreviewBounds = BoundingBoxDetector.DetectPixelBounds(rawImage, transparentPng);
                    bool emfIgnoresMargin = string.Equals(options.Format, "emf", StringComparison.OrdinalIgnoreCase);
                    int targetMarginPx = options.CropWhiteSpace && !emfIgnoresMargin
                        ? options.GetMarginPixels(targetDpi)
                        : 0;

                    int expectedW = fullTargetW;
                    int expectedH = fullTargetH;
                    if (options.CropWhiteSpace && !rawPreviewBounds.IsEmpty)
                    {
                        double scaleX = (double)fullTargetW / Math.Max(1, rawImage.Width);
                        double scaleY = (double)fullTargetH / Math.Max(1, rawImage.Height);
                        int tLeft = Math.Max(0, (int)Math.Floor(rawPreviewBounds.Left * scaleX) - targetMarginPx);
                        int tTop = Math.Max(0, (int)Math.Floor(rawPreviewBounds.Top * scaleY) - targetMarginPx);
                        int tRight = Math.Min(fullTargetW - 1, (int)Math.Ceiling(rawPreviewBounds.Right * scaleX) - 1 + targetMarginPx);
                        int tBottom = Math.Min(fullTargetH - 1, (int)Math.Ceiling(rawPreviewBounds.Bottom * scaleY) - 1 + targetMarginPx);
                        expectedW = Math.Max(1, tRight - tLeft + 1);
                        expectedH = Math.Max(1, tBottom - tTop + 1);
                    }

                    int previewMarginPx = options.CropWhiteSpace
                        ? (int)Math.Round(targetMarginPx * ((double)previewDpi / targetDpi), MidpointRounding.AwayFromZero)
                        : 0;

                    Bitmap croppedOrFull = options.CropWhiteSpace
                        ? BoundingBoxDetector.CropWhiteSpace(rawImage, previewMarginPx, previewDpi, transparentPng, rawPreviewBounds)
                        : CloneWithDpi(rawImage, previewDpi);

                    Rectangle contentRectInPreview = Rectangle.Empty;
                    if (options.CropWhiteSpace && !rawPreviewBounds.IsEmpty)
                    {
                        int cropLeft = Math.Max(0, rawPreviewBounds.Left - previewMarginPx);
                        int cropTop = Math.Max(0, rawPreviewBounds.Top - previewMarginPx);
                        contentRectInPreview = new Rectangle(
                            rawPreviewBounds.Left - cropLeft,
                            rawPreviewBounds.Top - cropTop,
                            rawPreviewBounds.Width,
                            rawPreviewBounds.Height);
                    }

                    if (options.Grayscale && options.IsImageFormat)
                    {
                        using (Bitmap gray8 = ConvertTo8BppGrayscale(croppedOrFull, previewDpi))
                        {
                            croppedOrFull.Dispose();
                            croppedOrFull = new Bitmap(gray8.Width, gray8.Height, PixelFormat.Format32bppArgb);
                            using (Graphics g = Graphics.FromImage(croppedOrFull))
                            {
                                g.DrawImage(gray8, 0, 0, gray8.Width, gray8.Height);
                            }
                        }
                    }

                    return new ExportPreviewResult
                    {
                        SlideNumber = slideNumber,
                        IsSelectionOnly = options.ExportSelectionOnly,
                        OutputFileName = outputFileName ?? string.Empty,
                        Format = (options.Format ?? "pdf").ToUpperInvariant(),
                        TargetDpi = targetDpi,
                        IsVectorFormat = options.IsVectorFormat,
                        CropWhiteSpace = options.CropWhiteSpace,
                        MarginPixels = options.MarginPixels,
                        MarginUnit = options.MarginUnit,
                        MarginMm = options.MarginMm,
                        TransparentBackground = transparentPng,
                        Grayscale = options.Grayscale && options.IsImageFormat,
                        ExpectedPixelWidth = expectedW,
                        ExpectedPixelHeight = expectedH,
                        ExpectedWidthMm = expectedW * 25.4 / targetDpi,
                        ExpectedHeightMm = expectedH * 25.4 / targetDpi,
                        ContentRectInPreview = contentRectInPreview,
                        PreviewBitmap = croppedOrFull
                    };
                }
            }
        }

        private static Image ExportSlideRawPng(
            PowerPoint.Presentation pres,
            int slideNumber,
            float slideWidthPt,
            float slideHeightPt,
            int outputWidth,
            int outputHeight,
            bool transparentPng,
            string tempPngPath)
        {
            PowerPoint.Slides slides = null;
            PowerPoint.Slide slide = null;
            PowerPoint.Shapes shapes = null;
            PowerPoint.ShapeRange shapeRange = null;
            try
            {
                slides = pres.Slides;
                slide = slides[slideNumber];

                if (transparentPng)
                {
                    shapes = slide.Shapes;
                    RectangleF box;
                    int[] visibleIndexes = VisibleShapeIndexes(shapes, out box);
                    if (visibleIndexes.Length == 0)
                        return new Bitmap(outputWidth, outputHeight, PixelFormat.Format32bppArgb);
                    shapeRange = shapes.Range(visibleIndexes);
                    // ppRelativeToSlide takes points at 96 px/in and emits the tight shape image.
                    shapeRange.Export(tempPngPath, PowerPoint.PpShapeFormat.ppShapeFormatPNG,
                        Math.Max(1, (int)Math.Round(outputWidth * 0.75)),
                        Math.Max(1, (int)Math.Round(outputHeight * 0.75)), PowerPoint.PpExportMode.ppRelativeToSlide);
                    OutputFileService.VerifyOutputFile(tempPngPath);
                    using (var tight = Image.FromFile(tempPngPath))
                        return ComposeTransparentCanvas(tight, box, slideWidthPt, slideHeightPt, outputWidth, outputHeight);
                }

                slide.Export(tempPngPath, "PNG", outputWidth, outputHeight);
                return Image.FromFile(tempPngPath);
            }
            finally
            {
                OutputFileService.ReleaseComObject(shapeRange);
                OutputFileService.ReleaseComObject(shapes);
                OutputFileService.ReleaseComObject(slide);
                OutputFileService.ReleaseComObject(slides);
            }
        }

        public static Bitmap ComposeTransparentCanvas(Image tight, RectangleF box, float slideW, float slideH, int width, int height)
        {
            if (slideW <= 0 || slideH <= 0 || width <= 0 || height <= 0)
                throw new ArgumentOutOfRangeException("width");
            double sx = width / (double)slideW, sy = height / (double)slideH;
            int w = box.Width > 0 ? Math.Max(1, checked((int)Math.Round(box.Width * sx))) : tight.Width;
            int h = box.Height > 0 ? Math.Max(1, checked((int)Math.Round(box.Height * sy))) : tight.Height;
            int x = checked((int)Math.Round(box.Left * sx)), y = checked((int)Math.Round(box.Top * sy));
            var canvas = new Bitmap(width, height, PixelFormat.Format32bppArgb);
            try
            {
                using (var g = Graphics.FromImage(canvas))
                using (var attributes = new ImageAttributes())
                {
                    g.CompositingMode = CompositingMode.SourceCopy;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    attributes.SetWrapMode(WrapMode.TileFlipXY);
                    g.DrawImage(tight, new Rectangle(x, y, w, h), 0, 0, tight.Width, tight.Height, GraphicsUnit.Pixel, attributes);
                }
                return canvas;
            }
            catch { canvas.Dispose(); throw; }
        }

        private static int[] VisibleShapeIndexes(PowerPoint.Shapes shapes, out RectangleF box)
        {
            box = RectangleF.Empty;
            var indexes = new List<int>();
            if (shapes == null)
                return indexes.ToArray();

            int count = shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                PowerPoint.Shape shape = null;
                try
                {
                    shape = shapes[i];
                    if (shape.Visible != Office.MsoTriState.msoFalse)
                    {
                        var bounds = SlideSelectionScope.GetRotatedBounds(shape.Left, shape.Top, shape.Width, shape.Height, shape.Rotation);
                        box = indexes.Count == 0 ? bounds : RectangleF.Union(box, bounds);
                        indexes.Add(i);
                    }
                }
                finally
                {
                    OutputFileService.ReleaseComObject(shape);
                }
            }

            return indexes.ToArray();
        }

        public static string DescribeSavedImage(string path)
        {
            // Read the encoded header without scanning the image a second time.
            try
            {
                using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var image = Image.FromStream(stream, false, false))
                {
                    string mode = Image.GetPixelFormatSize(image.PixelFormat) + " 位";
                    if (Image.IsAlphaPixelFormat(image.PixelFormat)) mode += "，含 Alpha 通道";
                    if (image.RawFormat.Guid == ImageFormat.Tiff.Guid && Array.IndexOf(image.PropertyIdList, 259) >= 0)
                    {
                        int tag = BitConverter.ToUInt16(image.GetPropertyItem(259).Value, 0);
                        if (tag == 5 || tag == 1) mode += tag == 5 ? "，LZW" : "，不压缩";
                    }
                    return string.Format(System.Globalization.CultureInfo.InvariantCulture,
                        "{0} × {1} px，{2:0.##} DPI，{3}", image.Width, image.Height, image.HorizontalResolution, mode);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("读取输出文件头失败：" + ex.Message);
                return "已写入，无法读取文件头";
            }
        }

        public static void SaveBitmapWithDpi(Bitmap bitmap, string outputPath, string format, int dpi, bool grayscale = false, bool tiffLzw = true, int jpegQuality = 100)
        {
            if (bitmap == null)
                throw new ArgumentNullException("bitmap");
            if (string.IsNullOrWhiteSpace(outputPath))
                throw new ArgumentException("输出文件路径不能为空。", "outputPath");

            int safeDpi = Math.Max(1, dpi);
            Bitmap workingBitmap = bitmap;
            Bitmap grayBitmap = null;

            try
            {
                if (grayscale)
                {
                    grayBitmap = ConvertTo8BppGrayscale(bitmap, safeDpi);
                    workingBitmap = grayBitmap;
                }
                else
                {
                    workingBitmap.SetResolution(safeDpi, safeDpi);
                }

                string normalized = (format ?? string.Empty).Trim().TrimStart('.').ToLowerInvariant();
                switch (normalized)
                {
                    case "tif":
                    case "tiff":
                        SaveTiff(workingBitmap, outputPath, safeDpi, tiffLzw);
                        break;

                    case "jpg":
                    case "jpeg":
                        SaveJpeg(workingBitmap, outputPath, safeDpi, jpegQuality);
                        break;

                    case "png":
                        SavePngWithExactDpi(workingBitmap, outputPath, safeDpi);
                        break;

                    case "bmp":
                        SaveBmp24Bpp(workingBitmap, outputPath, safeDpi);
                        break;

                    default:
                        throw new NotSupportedException("不支持的图片导出格式：" + format);
                }
            }
            finally
            {
                if (grayBitmap != null)
                    grayBitmap.Dispose();
            }
        }

        /// <summary>
        /// Converts a bitmap to true 8-bit indexed grayscale (ITU-R BT.601 luminance flattened over white),
        /// reducing SEM/line-art TIFF & PNG file sizes by ~75% while preserving exact DPI metadata.
        /// </summary>
        public static Bitmap ConvertTo8BppGrayscale(Image source, int dpi)
        {
            if (source == null)
                throw new ArgumentNullException("source");

            int width = source.Width;
            int height = source.Height;
            Bitmap sourceBitmap = source as Bitmap;
            bool ownsArgb = sourceBitmap == null || sourceBitmap.PixelFormat != PixelFormat.Format32bppArgb;
            Bitmap argb = ownsArgb ? new Bitmap(width, height, PixelFormat.Format32bppArgb) : sourceBitmap;
            Bitmap gray = null;
            BitmapData srcData = null;
            BitmapData dstData = null;
            try
            {
                if (ownsArgb)
                {
                    using (var g = Graphics.FromImage(argb))
                    {
                        g.Clear(Color.White);
                        g.DrawImage(source, 0, 0, width, height);
                    }
                }

                gray = new Bitmap(width, height, PixelFormat.Format8bppIndexed);
                ColorPalette palette = gray.Palette;
                for (int i = 0; i < 256; i++)
                    palette.Entries[i] = Color.FromArgb(255, i, i, i);
                gray.Palette = palette;
                gray.SetResolution(Math.Max(1, dpi), Math.Max(1, dpi));

                var rect = new Rectangle(0, 0, width, height);
                srcData = argb.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                dstData = gray.LockBits(rect, ImageLockMode.WriteOnly, PixelFormat.Format8bppIndexed);

                int srcStride = Math.Abs(srcData.Stride);
                int dstStride = Math.Abs(dstData.Stride);
                byte[] srcRow = new byte[srcStride];
                byte[] dstRow = new byte[dstStride];

                for (int y = 0; y < height; y++)
                {
                    IntPtr srcPtr = new IntPtr(srcData.Scan0.ToInt64() + (long)y * srcData.Stride);
                    IntPtr dstPtr = new IntPtr(dstData.Scan0.ToInt64() + (long)y * dstData.Stride);
                    Marshal.Copy(srcPtr, srcRow, 0, srcStride);

                    for (int x = 0; x < width; x++)
                    {
                        int o = x * 4;
                        int alpha = srcRow[o + 3];
                        int blue = srcRow[o];
                        int green = srcRow[o + 1];
                        int red = srcRow[o + 2];

                        // Flatten transparency over white without making a second full-size
                        // ARGB bitmap when the caller already supplied 32bpp ARGB pixels.
                        if (alpha < 255)
                        {
                            int inverseAlpha = 255 - alpha;
                            blue = (blue * alpha + 255 * inverseAlpha + 127) / 255;
                            green = (green * alpha + 255 * inverseAlpha + 127) / 255;
                            red = (red * alpha + 255 * inverseAlpha + 127) / 255;
                        }

                        // ITU-R BT.601 integer luminance.
                        dstRow[x] = (byte)((77 * red + 150 * green + 29 * blue + 128) >> 8);
                    }

                    Marshal.Copy(dstRow, 0, dstPtr, dstStride);
                }

                gray.UnlockBits(dstData);
                dstData = null;
                argb.UnlockBits(srcData);
                srcData = null;

                Bitmap result = gray;
                gray = null;
                return result;
            }
            finally
            {
                if (dstData != null)
                    gray.UnlockBits(dstData);
                if (srcData != null)
                    argb.UnlockBits(srcData);
                if (ownsArgb)
                    argb.Dispose();
                if (gray != null)
                    gray.Dispose();
            }
        }

        /// <summary>
        /// Writes PNG with ceiling-rounded pHYs pixels-per-meter so that integer-truncating
        /// editorial preflight checks never read 300 DPI as 299 DPI (11811 * 0.0254 = 299.9994).
        /// </summary>
        private static void SavePngWithExactDpi(Bitmap bitmap, string outputPath, int dpi)
        {
            bitmap.Save(outputPath, ImageFormat.Png);
            uint pixelsPerMeter = (uint)Math.Ceiling(Math.Max(1, dpi) / 0.0254);
            EnsurePngPhysChunk(outputPath, pixelsPerMeter);
        }

        private static void EnsurePngPhysChunk(string path, uint pixelsPerMeter)
        {
            byte[] physTypeAndData = new byte[13];
            physTypeAndData[0] = (byte)'p';
            physTypeAndData[1] = (byte)'H';
            physTypeAndData[2] = (byte)'Y';
            physTypeAndData[3] = (byte)'s';
            WriteUInt32BigEndian(physTypeAndData, 4, pixelsPerMeter);
            WriteUInt32BigEndian(physTypeAndData, 8, pixelsPerMeter);
            physTypeAndData[12] = 1; // unit = meter
            uint crc = ComputeCrc32(physTypeAndData, 0, physTypeAndData.Length);

            long insertAfterIhdrOffset = -1;
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                // PNG magic header: 89 50 4E 47 0D 0A 1A 0A.
                byte[] signature = new byte[8];
                if (stream.Length < 33 || !TryReadExactly(stream, signature, 0, signature.Length) ||
                    signature[0] != 0x89 || signature[1] != (byte)'P' || signature[2] != (byte)'N' ||
                    signature[3] != (byte)'G' || signature[4] != 0x0D || signature[5] != 0x0A ||
                    signature[6] != 0x1A || signature[7] != 0x0A)
                {
                    throw new InvalidDataException("PNG 导出结果头部无效。");
                }

                byte[] chunkHeader = new byte[8];
                while (stream.Position + 12 <= stream.Length)
                {
                    long chunkOffset = stream.Position;
                    if (!TryReadExactly(stream, chunkHeader, 0, chunkHeader.Length))
                        break;

                    uint chunkLength = ReadUInt32BigEndian(chunkHeader, 0);
                    long dataOffset = chunkOffset + 8L;
                    long nextOffset = dataOffset + chunkLength + 4L;
                    if (nextOffset > stream.Length)
                        throw new InvalidDataException("PNG 导出结果包含不完整的数据块。");

                    bool isIhdr = chunkHeader[4] == (byte)'I' && chunkHeader[5] == (byte)'H' &&
                                  chunkHeader[6] == (byte)'D' && chunkHeader[7] == (byte)'R';
                    bool isPhys = chunkHeader[4] == (byte)'p' && chunkHeader[5] == (byte)'H' &&
                                  chunkHeader[6] == (byte)'Y' && chunkHeader[7] == (byte)'s';

                    if (isIhdr)
                        insertAfterIhdrOffset = nextOffset;

                    if (isPhys && chunkLength == 9)
                    {
                        stream.Position = dataOffset;
                        stream.Write(physTypeAndData, 4, 9);
                        byte[] crcBytes = new byte[4];
                        WriteUInt32BigEndian(crcBytes, 0, crc);
                        stream.Write(crcBytes, 0, crcBytes.Length);
                        return;
                    }

                    stream.Position = nextOffset;
                }
            }

            if (insertAfterIhdrOffset < 33)
                throw new InvalidDataException("PNG 导出结果缺少有效的 IHDR 数据块。");

            byte[] fullChunk = new byte[21];
            WriteUInt32BigEndian(fullChunk, 0, 9u);
            Buffer.BlockCopy(physTypeAndData, 0, fullChunk, 4, 13);
            WriteUInt32BigEndian(fullChunk, 17, crc);

            // GDI+ normally emits pHYs itself. If it does not, insert the fixed-size chunk
            // through a sibling file using a bounded buffer instead of allocating a second
            // image-sized byte array.
            string tempPath = path + ".phys-" + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var destination = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    CopyStreamRange(source, destination, insertAfterIhdrOffset);
                    destination.Write(fullChunk, 0, fullChunk.Length);
                    CopyStreamRange(source, destination, source.Length - source.Position);
                }

                OutputFileService.CommitOutput(tempPath, path);
            }
            finally
            {
                OutputFileService.SafeDelete(tempPath);
            }
        }

        private static bool TryReadExactly(Stream stream, byte[] buffer, int offset, int count)
        {
            int totalRead = 0;
            while (totalRead < count)
            {
                int read = stream.Read(buffer, offset + totalRead, count - totalRead);
                if (read == 0)
                    return false;
                totalRead += read;
            }
            return true;
        }

        private static void CopyStreamRange(Stream source, Stream destination, long byteCount)
        {
            byte[] buffer = new byte[81920];
            while (byteCount > 0)
            {
                int requested = (int)Math.Min(buffer.Length, byteCount);
                int read = source.Read(buffer, 0, requested);
                if (read == 0)
                    throw new EndOfStreamException("PNG 文件在 DPI 元数据修补期间被截断。");
                destination.Write(buffer, 0, read);
                byteCount -= read;
            }
        }

        private static uint ReadUInt32BigEndian(byte[] buffer, int offset)
        {
            return ((uint)buffer[offset] << 24) |
                   ((uint)buffer[offset + 1] << 16) |
                   ((uint)buffer[offset + 2] << 8) |
                   buffer[offset + 3];
        }

        private static void WriteUInt32BigEndian(byte[] buffer, int offset, uint value)
        {
            buffer[offset] = (byte)(value >> 24);
            buffer[offset + 1] = (byte)(value >> 16);
            buffer[offset + 2] = (byte)(value >> 8);
            buffer[offset + 3] = (byte)value;
        }

        private static uint[] BuildCrc32Table()
        {
            var table = new uint[256];
            for (uint i = 0; i < 256; i++)
            {
                uint c = i;
                for (int k = 0; k < 8; k++)
                {
                    c = ((c & 1) != 0) ? (0xEDB88320u ^ (c >> 1)) : (c >> 1);
                }
                table[i] = c;
            }
            return table;
        }

        private static uint ComputeCrc32(byte[] data, int offset, int length)
        {
            uint c = 0xFFFFFFFFu;
            int end = offset + length;
            for (int i = offset; i < end; i++)
            {
                c = Crc32Table[(c ^ data[i]) & 0xFF] ^ (c >> 8);
            }
            return c ^ 0xFFFFFFFFu;
        }

        private static Bitmap CloneWithDpi(Image source, int dpi)
        {
            var clone = new Bitmap(source.Width, source.Height, PixelFormat.Format32bppArgb);
            using (var graphics = Graphics.FromImage(clone))
            {
                graphics.CompositingMode = CompositingMode.SourceCopy;
                graphics.DrawImage(source, 0, 0, source.Width, source.Height);
            }
            clone.SetResolution(dpi, dpi);
            return clone;
        }

        private static Bitmap FlattenTo24BppRgbIfNeeded(Bitmap bitmap, int dpi, out bool ownsFlattened)
        {
            ownsFlattened = false;
            if (bitmap.PixelFormat == PixelFormat.Format24bppRgb ||
                bitmap.PixelFormat == PixelFormat.Format8bppIndexed)
            {
                return bitmap;
            }

            var flattened = new Bitmap(bitmap.Width, bitmap.Height, PixelFormat.Format24bppRgb);
            using (var graphics = Graphics.FromImage(flattened))
            {
                graphics.Clear(Color.White);
                graphics.DrawImage(bitmap, 0, 0, bitmap.Width, bitmap.Height);
            }
            flattened.SetResolution(Math.Max(1, dpi), Math.Max(1, dpi));
            ownsFlattened = true;
            return flattened;
        }

        private static void SaveTiff(Bitmap bitmap, string outputPath, int dpi, bool lzw)
        {
            ImageCodecInfo encoder = GetImageEncoder("image/tiff");
            bool ownsFlattened;
            Bitmap target = FlattenTo24BppRgbIfNeeded(bitmap, dpi, out ownsFlattened);
            try
            {
                if (encoder == null)
                {
                    target.Save(outputPath, ImageFormat.Tiff);
                    return;
                }

                using (var encoderParams = new EncoderParameters(1))
                using (var compressionParam = new EncoderParameter(Encoder.Compression, (long)(lzw ? EncoderValue.CompressionLZW : EncoderValue.CompressionNone)))
                {
                    encoderParams.Param[0] = compressionParam;
                    target.Save(outputPath, encoder, encoderParams);
                }
            }
            finally
            {
                if (ownsFlattened)
                    target.Dispose();
            }
        }

        private static void SaveBmp24Bpp(Bitmap bitmap, string outputPath, int dpi)
        {
            bool ownsFlattened;
            Bitmap target = FlattenTo24BppRgbIfNeeded(bitmap, dpi, out ownsFlattened);
            try
            {
                target.Save(outputPath, ImageFormat.Bmp);
            }
            finally
            {
                if (ownsFlattened)
                    target.Dispose();
            }
        }

        private static void SaveJpeg(Bitmap bitmap, string outputPath, int dpi, int quality)
        {
            ImageCodecInfo encoder = GetImageEncoder("image/jpeg");
            bool ownsFlattened;
            Bitmap target = FlattenTo24BppRgbIfNeeded(bitmap, dpi, out ownsFlattened);

            try
            {
                if (encoder == null)
                {
                    target.Save(outputPath, ImageFormat.Jpeg);
                    return;
                }

                using (var encoderParams = new EncoderParameters(1))
                using (var qualityParam = new EncoderParameter(Encoder.Quality, (long)Math.Max(1, Math.Min(100, quality))))
                {
                    encoderParams.Param[0] = qualityParam;
                    target.Save(outputPath, encoder, encoderParams);
                }
            }
            finally
            {
                if (ownsFlattened)
                    target.Dispose();
            }
        }

        private static ImageCodecInfo GetImageEncoder(string mimeType)
        {
            ImageCodecInfo[] codecs = ImageCodecInfo.GetImageEncoders();
            for (int i = 0; i < codecs.Length; i++)
            {
                if (string.Equals(codecs[i].MimeType, mimeType, StringComparison.OrdinalIgnoreCase))
                    return codecs[i];
            }
            return null;
        }
    }
}
