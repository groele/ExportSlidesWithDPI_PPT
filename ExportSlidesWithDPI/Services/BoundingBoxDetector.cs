using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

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
        private const int WhiteTolerance = 10;

        /// <summary>
        /// Scans an image in 32bpp ARGB using a single reusable row buffer and returns
        /// the normalized [0, 1] bounding box of non-white, non-transparent content.
        /// </summary>
        public static NormalizedRect DetectNormalizedBounds(Image image)
        {
            if (image == null || image.Width <= 0 || image.Height <= 0)
                return NormalizedRect.Empty;

            Rectangle pixelBounds = DetectPixelBounds(image);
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

        public static Rectangle DetectPixelBounds(Image image)
        {
            using (var bitmap = ToArgbBitmap(image))
            {
                return DetectPixelBoundsFromArgb(bitmap);
            }
        }

        public static Bitmap CropWhiteSpace(Image image, int marginPixels, int targetDpi)
        {
            int safeDpi = Math.Max(1, targetDpi);
            int safeMargin = Math.Max(0, marginPixels);

            try
            {
                using (var bitmap = ToArgbBitmap(image))
                {
                    Rectangle bounds = DetectPixelBoundsFromArgb(bitmap);
                    if (bounds.IsEmpty)
                    {
                        var unchanged = new Bitmap(bitmap);
                        unchanged.SetResolution(safeDpi, safeDpi);
                        return unchanged;
                    }

                    int left = Math.Max(0, bounds.Left - safeMargin);
                    int top = Math.Max(0, bounds.Top - safeMargin);
                    int right = Math.Min(bitmap.Width - 1, bounds.Right - 1 + safeMargin);
                    int bottom = Math.Min(bitmap.Height - 1, bounds.Bottom - 1 + safeMargin);

                    int newWidth = right - left + 1;
                    int newHeight = bottom - top + 1;

                    var croppedBitmap = new Bitmap(newWidth, newHeight, PixelFormat.Format32bppArgb);
                    using (var graphics = Graphics.FromImage(croppedBitmap))
                    {
                        graphics.CompositingMode = CompositingMode.SourceCopy;
                        graphics.DrawImage(
                            bitmap,
                            new Rectangle(0, 0, newWidth, newHeight),
                            new Rectangle(left, top, newWidth, newHeight),
                            GraphicsUnit.Pixel);
                    }

                    croppedBitmap.SetResolution(safeDpi, safeDpi);
                    return croppedBitmap;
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

        private static Rectangle DetectPixelBoundsFromArgb(Bitmap bitmap)
        {
            int width = bitmap.Width;
            int height = bitmap.Height;
            int left = width;
            int top = height;
            int right = -1;
            int bottom = -1;

            var rectangle = new Rectangle(0, 0, width, height);
            BitmapData data = bitmap.LockBits(rectangle, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                int stride = Math.Abs(data.Stride);
                byte[] pixels = new byte[stride];

                for (int y = 0; y < height; y++)
                {
                    IntPtr rowPointer = new IntPtr(data.Scan0.ToInt64() + (long)y * data.Stride);
                    Marshal.Copy(rowPointer, pixels, 0, stride);
                    for (int x = 0; x < width; x++)
                    {
                        int offset = x * 4;
                        if (!IsBackgroundPixel(pixels[offset], pixels[offset + 1], pixels[offset + 2], pixels[offset + 3]))
                        {
                            if (x < left) left = x;
                            if (y < top) top = y;
                            if (x > right) right = x;
                            if (y > bottom) bottom = y;
                        }
                    }
                }
            }
            finally
            {
                bitmap.UnlockBits(data);
            }

            if (right < left || bottom < top)
                return Rectangle.Empty;

            return Rectangle.FromLTRB(left, top, right + 1, bottom + 1);
        }

        private static bool IsBackgroundPixel(byte blue, byte green, byte red, byte alpha)
        {
            return alpha <= WhiteTolerance ||
                   (red >= 255 - WhiteTolerance &&
                    green >= 255 - WhiteTolerance &&
                    blue >= 255 - WhiteTolerance);
        }
    }
}
