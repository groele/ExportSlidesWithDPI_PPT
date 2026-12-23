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
        /// Scans an image in 32bpp ARGB directly and returns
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

            Bitmap existingArgb = image as Bitmap;
            if (existingArgb != null && existingArgb.PixelFormat == PixelFormat.Format32bppArgb)
            {
                return DetectPixelBoundsFromArgb(existingArgb, alphaOnlyBackground);
            }

            using (var bitmap = ToArgbBitmap(image))
            {
                return DetectPixelBoundsFromArgb(bitmap, alphaOnlyBackground);
            }
        }

        public static Bitmap CropWhiteSpace(Image image, int marginPixels, int targetDpi, bool alphaOnlyBackground = false)
        {
            return CropWhiteSpace(image, marginPixels, targetDpi, alphaOnlyBackground, null);
        }

        internal static Bitmap CropWhiteSpace(Image image, int marginPixels, int targetDpi, bool alphaOnlyBackground, Rectangle? knownBounds)
        {
            int safeDpi = Math.Max(1, targetDpi);
            int safeMargin = Math.Max(0, marginPixels);

            try
            {
                Bitmap existingArgb = image as Bitmap;
                bool reuseSource = existingArgb != null && existingArgb.PixelFormat == PixelFormat.Format32bppArgb;
                Bitmap workingBitmap = reuseSource ? existingArgb : ToArgbBitmap(image);
                try
                {
                    Rectangle bounds = knownBounds ?? DetectPixelBoundsFromArgb(workingBitmap, alphaOnlyBackground);
                    if (bounds.IsEmpty)
                    {
                        var unchanged = new Bitmap(workingBitmap);
                        unchanged.SetResolution(safeDpi, safeDpi);
                        return unchanged;
                    }

                    int left = Math.Max(0, bounds.Left - safeMargin);
                    int top = Math.Max(0, bounds.Top - safeMargin);
                    int right = Math.Min(workingBitmap.Width - 1, bounds.Right - 1 + safeMargin);
                    int bottom = Math.Min(workingBitmap.Height - 1, bounds.Bottom - 1 + safeMargin);

                    int newWidth = right - left + 1;
                    int newHeight = bottom - top + 1;

                    var croppedBitmap = workingBitmap.Clone(new Rectangle(left, top, newWidth, newHeight), PixelFormat.Format32bppArgb);
                    croppedBitmap.SetResolution(safeDpi, safeDpi);
                    return croppedBitmap;
                }
                finally
                {
                    if (!reuseSource && workingBitmap != null)
                        workingBitmap.Dispose();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("裁剪白边失败，保留原图：" + ex);
                var fallback = new Bitmap(image);
                fallback.SetResolution(safeDpi, safeDpi);
                return fallback;
            }
        }

        private static Bitmap ToArgbBitmap(Image image)
        {
            var bitmap = new Bitmap(image.Width, image.Height, PixelFormat.Format32bppArgb);
            using (var graphics = Graphics.FromImage(bitmap))
            {
                graphics.CompositingMode = CompositingMode.SourceCopy;
                graphics.DrawImage(image, 0, 0, image.Width, image.Height);
            }
            return bitmap;
        }

        // LockBits supplies BGRA rows, including a signed stride for bottom-up buffers.
        // Only fully transparent pixels or exact white can be discarded without losing pale lines.
        private static unsafe int First(uint* row, int end, bool alphaOnly)
        {
            int x = 0;
            if (alphaOnly)
                while (x < end && (row[x] >> 24) == 0) x++;
            else
                while (x < end && (row[x] == uint.MaxValue || (row[x] >> 24) == 0 ||
                                   (row[x] & 0xffffffu) == 0xffffffu)) x++;
            return x;
        }

        private static unsafe int Last(uint* row, int end, int limit, bool alphaOnly)
        {
            int x = end - 1;
            if (alphaOnly)
                while (x > limit && (row[x] >> 24) == 0) x--;
            else
                while (x > limit && (row[x] == uint.MaxValue || (row[x] >> 24) == 0 ||
                                     (row[x] & 0xffffffu) == 0xffffffu)) x--;
            return x;
        }

        private static unsafe Rectangle DetectPixelBoundsFromArgb(Bitmap bitmap, bool alphaOnly)
        {
            int w = bitmap.Width, h = bitmap.Height;
            var data = bitmap.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                int top = 0, bottom = h - 1, left = w, right = -1;
                for (; top < h; top++)
                {
                    uint* row = (uint*)((byte*)data.Scan0 + (long)top * data.Stride);
                    left = First(row, w, alphaOnly);
                    if (left == w) continue;
                    right = Last(row, w, left, alphaOnly);
                    break;
                }
                if (top == h) return Rectangle.Empty;
                for (; bottom > top; bottom--)
                {
                    uint* row = (uint*)((byte*)data.Scan0 + (long)bottom * data.Stride);
                    int first = First(row, w, alphaOnly);
                    if (first == w) continue;
                    left = Math.Min(left, first);
                    right = Last(row, w, Math.Max(first, right), alphaOnly);
                    break;
                }
                for (int y = top + 1; y < bottom && (left > 0 || right < w - 1); y++)
                {
                    uint* row = (uint*)((byte*)data.Scan0 + (long)y * data.Stride);
                    left = First(row, left, alphaOnly);
                    right = Last(row, w, right, alphaOnly);
                }
                return Rectangle.FromLTRB(left, top, right + 1, bottom + 1);
            }
            finally { bitmap.UnlockBits(data); }
        }
    }
}
