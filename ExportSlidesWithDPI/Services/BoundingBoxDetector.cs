using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace ExportSlidesWithDPIDoing.Services
{
    public struct NormalizedRect
    {
        public double Left;
        public double Top;
        public double Right;
        public double Bottom;
        public bool IsEmpty;

        public static NormalizedRect Empty
        {
            get { return new NormalizedRect { IsEmpty = true }; }
        }
    }

    public static class BoundingBoxDetector
    {
        /// <summary>
        /// Scans native BGR or ARGB pixels when available and returns
        /// the normalized [0, 1] bounding box of non-background content.
        /// </summary>
        public static NormalizedRect DetectNormalizedBounds(Image image, bool alphaOnlyBackground = false)
        {
            if (image == null || image.Width <= 0 || image.Height <= 0)
                return NormalizedRect.Empty;

            Rectangle pixelBounds = DetectPixelBounds(image, alphaOnlyBackground);
            if (pixelBounds.IsEmpty)
                return NormalizedRect.Empty;

            return new NormalizedRect
            {
                Left = (double)pixelBounds.Left / image.Width,
                Top = (double)pixelBounds.Top / image.Height,
                Right = (double)pixelBounds.Right / image.Width,
                Bottom = (double)pixelBounds.Bottom / image.Height,
                IsEmpty = false
            };
        }

        public static Rectangle DetectPixelBounds(Image image, bool alphaOnlyBackground = false)
        {
            if (image == null || image.Width <= 0 || image.Height <= 0)
                return Rectangle.Empty;

            Bitmap source = image as Bitmap;
            if (CanScanDirectly(source))
            {
                return ScanBounds(source, alphaOnlyBackground);
            }

            using (var bitmap = ToArgbBitmap(image))
            {
                return ScanBounds(bitmap, alphaOnlyBackground);
            }
        }

        public static Bitmap CropWhiteSpace(Image image, int marginPixels, int targetDpi, bool alphaOnlyBackground = false)
        {
            return CropWhiteSpace(image, marginPixels, targetDpi, alphaOnlyBackground, null);
        }

        internal static Bitmap CropWhiteSpace(Image image, int marginPixels, int targetDpi, bool alphaOnlyBackground, Rectangle? knownBounds)
        {
            int safeDpi = Math.Max(1, targetDpi);

            try
            {
                Bitmap source = image as Bitmap;
                bool reuseSource = CanScanDirectly(source);
                Bitmap workingBitmap = reuseSource ? source : ToArgbBitmap(image);
                try
                {
                    Rectangle bounds = knownBounds ?? ScanBounds(workingBitmap, alphaOnlyBackground);
                    if (bounds.IsEmpty)
                        return WithResolution(new Bitmap(workingBitmap), safeDpi);

                    Rectangle region = CropRegion(workingBitmap.Size, bounds, marginPixels);
                    var croppedBitmap = workingBitmap.PixelFormat == PixelFormat.Format24bppRgb
                        ? ToArgbBitmap(workingBitmap, region)
                        : workingBitmap.Clone(region, PixelFormat.Format32bppArgb);
                    return WithResolution(croppedBitmap, safeDpi);
                }
                finally
                {
                    if (!reuseSource && workingBitmap != null)
                        workingBitmap.Dispose();
                }
            }
            catch (Exception ex) when (!OutputFileService.ShouldAbortBatch(ex))
            {
                Debug.WriteLine("裁剪白边失败，保留原图：" + ex);
                return WithResolution(new Bitmap(image), safeDpi);
            }
        }

        private static Bitmap WithResolution(Bitmap bitmap, int dpi)
        {
            try
            {
                bitmap.SetResolution(dpi, dpi);
                return bitmap;
            }
            catch { bitmap.Dispose(); throw; }
        }

        internal static Rectangle CropRegion(Size size, Rectangle bounds, int marginPixels)
        {
            if (bounds.IsEmpty) return new Rectangle(Point.Empty, size);
            int margin = Math.Max(0, marginPixels);
            // Apply margins inside the canvas without adding an unbounded value to a coordinate.
            return Rectangle.FromLTRB(Math.Max(0, bounds.Left - margin), Math.Max(0, bounds.Top - margin),
                bounds.Right + Math.Min(margin, size.Width - bounds.Right),
                bounds.Bottom + Math.Min(margin, size.Height - bounds.Bottom));
        }

        internal static bool CanScanDirectly(Bitmap source)
        {
            return source != null && (source.PixelFormat == PixelFormat.Format32bppArgb ||
                source.PixelFormat == PixelFormat.Format24bppRgb);
        }

        private static Bitmap ToArgbBitmap(Image image, Rectangle? region = null)
        {
            var source = region ?? new Rectangle(0, 0, image.Width, image.Height);
            var bitmap = new Bitmap(source.Width, source.Height, PixelFormat.Format32bppArgb);
            try
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.CompositingMode = CompositingMode.SourceCopy;
                    if (region.HasValue)
                        graphics.DrawImage(image, new Rectangle(0, 0, source.Width, source.Height), source, GraphicsUnit.Pixel);
                    else
                        graphics.DrawImage(image, 0, 0, image.Width, image.Height);
                }
                return bitmap;
            }
            catch { bitmap.Dispose(); throw; }
        }

        // Native BGR rows have no alpha byte. Read exactly three bytes even at the last pixel.
        private static unsafe bool White24(byte* pixel)
        {
            return (pixel[0] & pixel[1] & pixel[2]) == 255;
        }

        // LockBits supplies BGR or BGRA rows, including a signed stride for bottom-up buffers.
        // Only fully transparent pixels or exact white can be discarded without losing pale lines.
        private static unsafe int First(uint* row, int end, bool alphaOnly, bool rgb24)
        {
            int x = 0;
            if (rgb24)
                while (x < end && White24((byte*)row + x * 3)) x++;
            else if (alphaOnly)
                while (x < end && (row[x] >> 24) == 0) x++;
            else
                while (x < end && (row[x] == uint.MaxValue || (row[x] >> 24) == 0 ||
                                   (row[x] & 0xffffffu) == 0xffffffu)) x++;
            return x;
        }

        private static unsafe int Last(uint* row, int end, int limit, bool alphaOnly, bool rgb24)
        {
            int x = end - 1;
            if (rgb24)
                while (x > limit && White24((byte*)row + x * 3)) x--;
            else if (alphaOnly)
                while (x > limit && (row[x] >> 24) == 0) x--;
            else
                while (x > limit && (row[x] == uint.MaxValue || (row[x] >> 24) == 0 ||
                                     (row[x] & 0xffffffu) == 0xffffffu)) x--;
            return x;
        }

        private static unsafe Rectangle ScanBounds(Bitmap bitmap, bool alphaOnly)
        {
            int w = bitmap.Width, h = bitmap.Height;
            bool rgb24 = bitmap.PixelFormat == PixelFormat.Format24bppRgb;
            if (rgb24 && alphaOnly) return new Rectangle(0, 0, w, h);
            var data = bitmap.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, bitmap.PixelFormat);
            try
            {
                int top = 0, bottom = h - 1, left = w, right = -1;
                for (; top < h; top++)
                {
                    uint* row = (uint*)((byte*)data.Scan0 + (long)top * data.Stride);
                    left = First(row, w, alphaOnly, rgb24);
                    if (left == w) continue;
                    right = Last(row, w, left, alphaOnly, rgb24);
                    break;
                }
                if (top == h) return Rectangle.Empty;
                for (; bottom > top; bottom--)
                {
                    uint* row = (uint*)((byte*)data.Scan0 + (long)bottom * data.Stride);
                    int first = First(row, w, alphaOnly, rgb24);
                    if (first == w) continue;
                    left = Math.Min(left, first);
                    right = Last(row, w, Math.Max(first, right), alphaOnly, rgb24);
                    break;
                }
                for (int y = top + 1; y < bottom && (left > 0 || right < w - 1); y++)
                {
                    uint* row = (uint*)((byte*)data.Scan0 + (long)y * data.Stride);
                    left = First(row, left, alphaOnly, rgb24);
                    right = Last(row, w, right, alphaOnly, rgb24);
                }
                return Rectangle.FromLTRB(left, top, right + 1, bottom + 1);
            }
            finally { bitmap.UnlockBits(data); }
        }
    }
}
