using System;

namespace ExportSlidesWithDPIDoing.Models
{
    public enum MarginUnit
    {
        Pixel = 0,
        Millimetre = 1,
        Inch = 2,
        Point = 3
    }

    public enum FileOverwritePolicy
    {
        Overwrite = 0,
        AutoRename = 1,
        Skip = 2
    }

    public sealed class ExportOptions
    {
        public const int DefaultDpi = 300;
        public const int VectorReferenceDpi = 96;
        public const int DefaultMarginPixels = 4;
        public const int VectorCropProbeDpi = 180;
        public const int MaxSafePixelDimension = 8192;
        public const string DefaultFileNameTemplate = "{文稿名}_Slide{页码}";

        public int Dpi { get; set; } = DefaultDpi;
        public string Format { get; set; } = "pdf";
        public string PageRangeText { get; set; } = "0";
        public string OutputFolder { get; set; } = string.Empty;
        public string ExplicitFileName { get; set; } = string.Empty;
        public bool CropWhiteSpace { get; set; } = true;
        public int MarginPixels { get; set; } = DefaultMarginPixels;
        public MarginUnit MarginUnit { get; set; } = MarginUnit.Pixel;
        public bool PdfSplitPerSlide { get; set; } = true;
        public bool ExportSelectionOnly { get; set; } = false;
        public bool Grayscale { get; set; } = false;
        public bool AppendTimestamp { get; set; } = false;
        public bool TransparentBackground { get; set; } = false;
        public bool TiffLzw { get; set; } = true;
        public int JpegQuality { get; set; } = 100;
        public bool SvgOutline { get; set; }
        public string EpsEngine { get; set; } = "自动选择";
        public bool OutlineFonts { get; set; } = false;
        public string CustomTranscoderPath { get; set; } = string.Empty;
        public string FileNameTemplate { get; set; } = DefaultFileNameTemplate;
        public int PageNumberPadding { get; set; } = 1;
        public FileOverwritePolicy OverwritePolicy { get; set; } = FileOverwritePolicy.Overwrite;

        public double MarginPoints
        {
            get { return Math.Max(0, MarginPixels) * 72.0 / MarginReferenceDpi; }
        }

        public double MarginMm
        {
            get { return Math.Max(0, MarginPixels) * 25.4 / MarginReferenceDpi; }
        }

        public int MarginReferenceDpi
        {
            get { return IsImageFormat ? (Dpi > 0 ? Dpi : DefaultDpi) : VectorReferenceDpi; }
        }

        public int GetMarginPixels(int targetDpi)
        {
            int margin = Math.Max(0, MarginPixels);
            if (IsImageFormat)
                return Math.Min(MaxSafePixelDimension, margin);

            double pixels = margin * ((double)Math.Max(1, targetDpi) / VectorReferenceDpi);
            return (int)Math.Min(MaxSafePixelDimension, Math.Round(pixels, MidpointRounding.AwayFromZero));
        }

        public bool IsVectorFormat
        {
            get
            {
                string fmt = (Format ?? string.Empty).Trim().ToLowerInvariant();
                return fmt == "pdf" || fmt == "svg" || fmt == "emf" || fmt == "eps";
            }
        }

        public bool IsImageFormat
        {
            get
            {
                string fmt = (Format ?? string.Empty).Trim().ToLowerInvariant();
                return fmt == "png" || fmt == "tif" || fmt == "jpg" || fmt == "bmp";
            }
        }

        public ExportOptions Clone()
        {
            return (ExportOptions)MemberwiseClone();
        }

        /// <summary>
        /// Keeps millimetre, inch, and point margins physically stable when the reference DPI changes.
        /// Pixel margins stay as a pixel count.
        /// </summary>
        public void RetargetMarginPixels(int previousReferenceDpi)
        {
            if (MarginUnit == MarginUnit.Pixel || previousReferenceDpi <= 0)
                return;

            int newReference = MarginReferenceDpi;
            if (newReference == previousReferenceDpi)
                return;

            double points = Math.Max(0, MarginPixels) * 72.0 / previousReferenceDpi;
            int pixels = (int)Math.Round(points * newReference / 72.0, MidpointRounding.AwayFromZero);
            if (pixels < 0)
                pixels = 0;
            if (pixels > MaxSafePixelDimension)
                pixels = MaxSafePixelDimension;
            MarginPixels = pixels;
        }
    }
}
