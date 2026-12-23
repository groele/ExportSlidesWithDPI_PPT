using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Xml.Linq;
using ExportSlidesWithDPIDoing.Models;

namespace ExportSlidesWithDPIDoing.Services
{
    public static class SettingsService
    {
        private static string GetSettingsFilePath()
        {
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(localAppData, "ResearchFlow Lab", "ExportSlidesWithDPI", "settings.xml");
        }

        public static ExportOptions Load()
        {
            string filePath = GetSettingsFilePath();
            if (File.Exists(filePath))
            {
                ExportOptions fromFile = LoadFromFile(filePath);
                if (fromFile != null)
                    return fromFile;
            }

            // One-time seamless migration from legacy version-scoped Properties.Settings.Default
            ExportOptions migrated = LoadFromLegacySettings();
            SaveToFile(migrated, filePath);
            return migrated;
        }

        public static void Save(ExportOptions options)
        {
            if (options == null)
                return;

            SaveToFile(options, GetSettingsFilePath());
            SaveToLegacySettings(options);
        }

        public static ExportOptions LoadFromFile(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return null;

            try
            {
                XDocument doc = XDocument.Load(filePath);
                XElement root = doc.Root;
                if (root == null)
                    return null;

                var options = new ExportOptions();
                string folder = ReadString(root, "LastSaveFolder");
                if (!string.IsNullOrWhiteSpace(folder))
                    options.OutputFolder = folder;

                string fmt = ReadString(root, "LastFormat");
                if (!string.IsNullOrWhiteSpace(fmt))
                    options.Format = fmt.Trim().ToLowerInvariant();

                int dpi = ReadInt(root, "LastDpi", ExportOptions.DefaultDpi);
                if (dpi > 0)
                    options.Dpi = dpi;

                options.CropWhiteSpace = ReadBool(root, "CropWhiteSpace", true);

                int margin = ReadInt(root, "MarginPixels", ExportOptions.DefaultMarginPixels);
                options.MarginPixels = margin >= 0
                    ? Math.Min(margin, ExportOptions.MaxSafePixelDimension)
                    : ExportOptions.DefaultMarginPixels;

                options.MarginUnit = ParseMarginUnit(ReadString(root, "MarginUnit"));
                options.PdfSplitPerSlide = ReadBool(root, "PdfSplitPerSlide", true);
                options.Grayscale = ReadBool(root, "Grayscale", false);
                options.AppendTimestamp = ReadBool(root, "AppendTimestamp", false);
                options.TransparentBackground = ReadBool(root, "TransparentBackground", false);
                options.TiffLzw = ReadBool(root, "TiffLzw", true);
                int quality = ReadInt(root, "JpegQuality", 100);
                if (quality == 100 || quality == 95 || quality == 90 || quality == 80) options.JpegQuality = quality;
                options.SvgOutline = ReadBool(root, "SvgOutline", false);
                string engine = ReadString(root, "EpsEngine");
                if (engine == "Ghostscript" || engine == "Inkscape" || engine == "Poppler") options.EpsEngine = engine;
                if (options.Grayscale) options.TransparentBackground = false;
                options.CustomTranscoderPath = ReadString(root, "CustomTranscoderPath") ?? string.Empty;

                string pageRange = ReadString(root, "LastPageRange");
                if (!string.IsNullOrWhiteSpace(pageRange))
                    options.PageRangeText = pageRange.Trim();

                options.ExportSelectionOnly = ReadBool(root, "ExportSelectionOnly", false);

                string template = ReadString(root, "FileNameTemplate");
                if (!string.IsNullOrWhiteSpace(template))
                    options.FileNameTemplate = template.Trim();

                int padding = ReadInt(root, "PageNumberPadding", 1);
                if (padding >= 1 && padding <= 6)
                    options.PageNumberPadding = padding;

                int policy = ReadInt(root, "OverwritePolicy", (int)FileOverwritePolicy.Overwrite);
                if (Enum.IsDefined(typeof(FileOverwritePolicy), policy))
                    options.OverwritePolicy = (FileOverwritePolicy)policy;

                return options;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("读取独立配置文件失败：" + ex.Message);
                return null;
            }
        }

        public static void SaveToFile(ExportOptions options, string filePath)
        {
            if (options == null || string.IsNullOrWhiteSpace(filePath))
                return;

            try
            {
                string dir = Path.GetDirectoryName(filePath);
                if (!string.IsNullOrEmpty(dir))
                    Directory.CreateDirectory(dir);

                var root = new XElement("ExportSlidesSettings",
                    new XElement("LastSaveFolder", options.OutputFolder ?? string.Empty),
                    new XElement("LastFormat", (options.Format ?? "pdf").Trim().ToLowerInvariant()),
                    new XElement("LastDpi", Math.Max(1, options.Dpi).ToString(CultureInfo.InvariantCulture)),
                    new XElement("CropWhiteSpace", options.CropWhiteSpace ? "true" : "false"),
                    new XElement("MarginPixels", options.MarginPixels.ToString(CultureInfo.InvariantCulture)),
                    new XElement("MarginUnit", FormatMarginUnit(options.MarginUnit)),
                    new XElement("PdfSplitPerSlide", options.PdfSplitPerSlide ? "true" : "false"),
                    new XElement("Grayscale", options.Grayscale ? "true" : "false"),
                    new XElement("AppendTimestamp", options.AppendTimestamp ? "true" : "false"),
                    new XElement("TransparentBackground", options.TransparentBackground ? "true" : "false"),
                    new XElement("TiffLzw", options.TiffLzw),
                    new XElement("JpegQuality", options.JpegQuality),
                    new XElement("SvgOutline", options.SvgOutline),
                    new XElement("EpsEngine", options.EpsEngine),
                    new XElement("CustomTranscoderPath", options.CustomTranscoderPath ?? string.Empty),
                    new XElement("LastPageRange", string.IsNullOrWhiteSpace(options.PageRangeText) ? "0" : options.PageRangeText.Trim()),
                    new XElement("ExportSelectionOnly", options.ExportSelectionOnly ? "true" : "false"),
                    new XElement("FileNameTemplate", string.IsNullOrWhiteSpace(options.FileNameTemplate)
                        ? ExportOptions.DefaultFileNameTemplate
                        : options.FileNameTemplate.Trim()),
                    new XElement("PageNumberPadding", Math.Max(1, Math.Min(6, options.PageNumberPadding)).ToString(CultureInfo.InvariantCulture)),
                    new XElement("OverwritePolicy", ((int)options.OverwritePolicy).ToString(CultureInfo.InvariantCulture)));

                string tempPath = OutputFileService.CreateStagingPath(filePath);
                try
                {
                    new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root).Save(tempPath);
                    OutputFileService.CommitOutput(tempPath, filePath);
                }
                finally
                {
                    OutputFileService.SafeDelete(tempPath);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("保存独立配置文件失败：" + ex.Message);
            }
        }

        private static ExportOptions LoadFromLegacySettings()
        {
            var options = new ExportOptions();
            try
            {
                var settings = Properties.Settings.Default;
                try { settings.Upgrade(); } catch { }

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
                Debug.WriteLine("读取旧版用户配置失败，使用默认值：" + ex.Message);
            }
            return options;
        }

        private static void SaveToLegacySettings(ExportOptions options)
        {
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
                Debug.WriteLine("同步保存旧版配置失败：" + ex.Message);
            }
        }

        private static string ReadString(XElement root, string name)
        {
            XElement el = root.Element(name);
            return el != null ? el.Value : null;
        }

        private static int ReadInt(XElement root, string name, int fallback)
        {
            string val = ReadString(root, name);
            int parsed;
            return int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed) ? parsed : fallback;
        }

        private static bool ReadBool(XElement root, string name, bool fallback)
        {
            string val = ReadString(root, name);
            bool parsed;
            return bool.TryParse(val, out parsed) ? parsed : fallback;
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
