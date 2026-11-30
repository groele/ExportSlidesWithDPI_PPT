using System;
using System.Diagnostics;
using ExportSlidesWithDPIDoing.Models;

namespace ExportSlidesWithDPIDoing.Services
{
    public static class SettingsService
    {
        public static ExportOptions Load()
        {
            var options = new ExportOptions();
            try
            {
                var settings = Properties.Settings.Default;
                if (!string.IsNullOrWhiteSpace(settings.LastSaveFolder))
                    options.OutputFolder = settings.LastSaveFolder;

                if (!string.IsNullOrWhiteSpace(settings.LastFormat))
                    options.Format = settings.LastFormat.Trim().ToLowerInvariant();

                if (settings.LastDpi > 0)
                    options.Dpi = settings.LastDpi;

                options.CropWhiteSpace = settings.CropWhiteSpace;
                options.MarginPixels = settings.MarginPixels >= 0
                    ? Math.Min(settings.MarginPixels, ExportOptions.MaxSafePixelDimension)
                    : ExportOptions.DefaultMarginPixels;

                options.MarginUnit = ParseMarginUnit(settings.MarginUnit);

                options.PdfSplitPerSlide = settings.PdfSplitPerSlide;
                options.Grayscale = settings.Grayscale;
                options.AppendTimestamp = settings.AppendTimestamp;
                options.TransparentBackground = settings.TransparentBackground;
                options.CustomTranscoderPath = settings.CustomTranscoderPath ?? string.Empty;

                if (!string.IsNullOrWhiteSpace(settings.LastPageRange))
                    options.PageRangeText = settings.LastPageRange.Trim();

                options.ExportSelectionOnly = settings.ExportSelectionOnly;

                if (!string.IsNullOrWhiteSpace(settings.FileNameTemplate))
                    options.FileNameTemplate = settings.FileNameTemplate.Trim();

                if (settings.PageNumberPadding >= 1 && settings.PageNumberPadding <= 6)
                    options.PageNumberPadding = settings.PageNumberPadding;

                if (Enum.IsDefined(typeof(FileOverwritePolicy), settings.OverwritePolicy))
                    options.OverwritePolicy = (FileOverwritePolicy)settings.OverwritePolicy;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("读取用户配置失败，使用默认值：" + ex.Message);
            }
            return options;
        }

        public static void Save(ExportOptions options)
        {
            if (options == null)
                return;

            try
            {
                var settings = Properties.Settings.Default;
                settings.LastSaveFolder = options.OutputFolder ?? string.Empty;
                settings.LastFormat = (options.Format ?? "pdf").Trim().ToLowerInvariant();
                settings.LastDpi = Math.Max(1, options.Dpi);
                settings.CropWhiteSpace = options.CropWhiteSpace;
                settings.MarginPixels = options.MarginPixels;
                settings.MarginUnit = FormatMarginUnit(options.MarginUnit);
                settings.PdfSplitPerSlide = options.PdfSplitPerSlide;
                settings.Grayscale = options.Grayscale;
                settings.AppendTimestamp = options.AppendTimestamp;
                settings.TransparentBackground = options.TransparentBackground;
                settings.CustomTranscoderPath = options.CustomTranscoderPath ?? string.Empty;
                settings.LastPageRange = string.IsNullOrWhiteSpace(options.PageRangeText) ? "0" : options.PageRangeText.Trim();
                settings.ExportSelectionOnly = options.ExportSelectionOnly;
                settings.FileNameTemplate = string.IsNullOrWhiteSpace(options.FileNameTemplate)
                    ? ExportOptions.DefaultFileNameTemplate
                    : options.FileNameTemplate.Trim();
                settings.PageNumberPadding = Math.Max(1, Math.Min(6, options.PageNumberPadding));
                settings.OverwritePolicy = (int)options.OverwritePolicy;
                settings.Save();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("保存用户配置失败：" + ex.Message);
            }
        }

        public static MarginUnit ParseMarginUnit(string text)
        {
            string normalized = (text ?? string.Empty).Trim().ToLowerInvariant();
            if (normalized == "mm" || normalized == "millimetre" || normalized == "millimeter")
                return MarginUnit.Millimetre;
            if (normalized == "in" || normalized == "inch")
                return MarginUnit.Inch;
            if (normalized == "pt" || normalized == "point")
                return MarginUnit.Point;
            return MarginUnit.Pixel;
        }

        public static string FormatMarginUnit(MarginUnit unit)
        {
            switch (unit)
            {
                case MarginUnit.Millimetre: return "mm";
                case MarginUnit.Inch: return "in";
                case MarginUnit.Point: return "pt";
                default: return "px";
            }
        }
    }
}
