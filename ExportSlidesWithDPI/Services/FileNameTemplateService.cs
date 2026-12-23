using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using ExportSlidesWithDPIDoing.Models;

namespace ExportSlidesWithDPIDoing.Services
{
    public static class FileNameTemplateService
    {
        private static readonly Regex WhitespaceOrInvalidChars = new Regex(@"[\s\\/:*?""<>|]+", RegexOptions.Compiled);
        private static readonly Regex MultipleUnderscores = new Regex(@"_{2,}", RegexOptions.Compiled);

        public static readonly string[] PresetTemplates =
        {
            ExportOptions.DefaultFileNameTemplate,
            "{文稿名}_{页码}_{格式}",
            "Figure_{页码}",
            "Scheme_{页码}",
            "Graphical_Abstract"
        };

        public static string SanitizeBaseName(string presName)
        {
            string rawBase = Path.GetFileNameWithoutExtension(presName ?? string.Empty);
            string safeBase = WhitespaceOrInvalidChars.Replace(rawBase ?? string.Empty, "_").Trim('_');
            return string.IsNullOrEmpty(safeBase) ? "SlideExport" : safeBase;
        }

        public static string BuildFileName(
            ExportOptions options,
            string presName,
            int? slideNumber,
            int exportIndex,
            string extensionWithDot,
            string timestamp)
        {
            ExportOptions effective = options ?? new ExportOptions();
            string dotExt = string.IsNullOrEmpty(extensionWithDot)
                ? ("." + (effective.Format ?? "pdf").Trim().ToLowerInvariant())
                : (extensionWithDot.StartsWith(".", StringComparison.Ordinal) ? extensionWithDot : "." + extensionWithDot);

            string safeBase = SanitizeBaseName(presName);
            string safeTimestamp = string.IsNullOrWhiteSpace(timestamp)
                ? DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture)
                : timestamp.Trim();

            string datePart = safeTimestamp.Length >= 8 ? safeTimestamp.Substring(0, 8) : DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
            string timePart = safeTimestamp.Length >= 14 ? safeTimestamp.Substring(8, 6) : DateTime.Now.ToString("HHmmss", CultureInfo.InvariantCulture);

            int padding = Math.Max(1, Math.Min(6, effective.PageNumberPadding));
            string formatLower = (effective.Format ?? dotExt.TrimStart('.')).Trim().ToLowerInvariant();
            string dpiText = effective.IsVectorFormat
                ? "vector"
                : ((effective.Dpi > 0 ? effective.Dpi : ExportOptions.DefaultDpi).ToString(CultureInfo.InvariantCulture) + "dpi");

            string template = string.IsNullOrWhiteSpace(effective.FileNameTemplate)
                ? ExportOptions.DefaultFileNameTemplate
                : effective.FileNameTemplate.Trim();

            string stem;
            if (!slideNumber.HasValue && string.Equals(template, ExportOptions.DefaultFileNameTemplate, StringComparison.Ordinal))
            {
                // Preserve clean merged-PDF naming when using the default template.
                stem = safeBase;
            }
            else
            {
                string pageText = slideNumber.HasValue
                    ? slideNumber.Value.ToString("D" + padding, CultureInfo.InvariantCulture)
                    : "Merged";
                string indexText = Math.Max(1, exportIndex).ToString("D" + padding, CultureInfo.InvariantCulture);

                stem = ReplaceTokens(
                    template,
                    safeBase,
                    pageText,
                    indexText,
                    formatLower,
                    dpiText,
                    datePart,
                    timePart,
                    safeTimestamp);
            }

            if (effective.ExportSelectionOnly && stem.IndexOf("Selection", StringComparison.OrdinalIgnoreCase) < 0)
            {
                stem += "_Selection";
            }

            bool templateHasTimestamp = ContainsAnyToken(template, "{时间戳}", "{timestamp}");
            if (effective.AppendTimestamp && !templateHasTimestamp)
            {
                stem += "_" + safeTimestamp;
            }

            stem = WhitespaceOrInvalidChars.Replace(stem, "_");
            stem = MultipleUnderscores.Replace(stem, "_").Trim('_', '.');
            if (string.IsNullOrEmpty(stem))
                stem = safeBase;

            // Windows reserves these names even with an extension, e.g. CON.figure.png.
            string device = stem.Split('.')[0].TrimEnd();
            if (Regex.IsMatch(device, @"^(CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|(?:COM|LPT)[1-9¹²³])$",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                stem = "_" + stem;
            return stem + dotExt;
        }

        public static string ResolveTargetPath(string desiredPath, FileOverwritePolicy policy, out bool shouldSkip)
        {
            return ResolveTargetPath(desiredPath, policy, null, out shouldSkip);
        }

        public static string ResolveTargetPath(
            string desiredPath,
            FileOverwritePolicy policy,
            ISet<string> claimedPaths,
            out bool shouldSkip)
        {
            if (string.IsNullOrWhiteSpace(desiredPath))
                throw new ArgumentException("输出文件路径不能为空。", "desiredPath");

            shouldSkip = false;
            bool claimed = IsClaimed(desiredPath, claimedPaths);
            bool exists = File.Exists(desiredPath);

            if (!exists && !claimed)
            {
                Claim(claimedPaths, desiredPath);
                return desiredPath;
            }

            if (!claimed && policy == FileOverwritePolicy.Overwrite)
            {
                Claim(claimedPaths, desiredPath);
                return desiredPath;
            }

            if (!claimed && policy == FileOverwritePolicy.Skip)
            {
                shouldSkip = true;
                return desiredPath;
            }

            string dir = Path.GetDirectoryName(desiredPath) ?? string.Empty;
            string stem = Path.GetFileNameWithoutExtension(desiredPath);
            string ext = Path.GetExtension(desiredPath);
            string resolved = null;

            for (int i = 1; i <= 9999; i++)
            {
                string candidate = Path.Combine(dir, string.Format(CultureInfo.InvariantCulture, "{0}_{1}{2}", stem, i, ext));
                if (!File.Exists(candidate) && !IsClaimed(candidate, claimedPaths))
                {
                    resolved = candidate;
                    break;
                }
            }

            if (resolved == null)
            {
                resolved = Path.Combine(
                    dir,
                    string.Format(CultureInfo.InvariantCulture, "{0}_{1}{2}", stem, Guid.NewGuid().ToString("N").Substring(0, 6), ext));
            }

            Claim(claimedPaths, resolved);
            return resolved;
        }

        private static bool IsClaimed(string path, ISet<string> claimedPaths)
        {
            if (claimedPaths == null || string.IsNullOrWhiteSpace(path))
                return false;
            return claimedPaths.Contains(NormalizeClaim(path));
        }

        private static void Claim(ISet<string> claimedPaths, string path)
        {
            if (claimedPaths == null || string.IsNullOrWhiteSpace(path))
                return;
            claimedPaths.Add(NormalizeClaim(path));
        }

        private static string NormalizeClaim(string path)
        {
            try
            {
                return Path.GetFullPath(path);
            }
            catch
            {
                return path;
            }
        }

        private static string ReplaceTokens(
            string template,
            string deckName,
            string pageText,
            string indexText,
            string formatLower,
            string dpiText,
            string datePart,
            string timePart,
            string timestamp)
        {
            var replacements = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "{文稿名}", deckName },
                { "{deck}", deckName },
                { "{name}", deckName },
                { "{页码}", pageText },
                { "{page}", pageText },
                { "{slide}", pageText },
                { "{序号}", indexText },
                { "{index}", indexText },
                { "{格式}", formatLower },
                { "{format}", formatLower },
                { "{ext}", formatLower },
                { "{dpi}", dpiText },
                { "{日期}", datePart },
                { "{date}", datePart },
                { "{时间}", timePart },
                { "{time}", timePart },
                { "{时间戳}", timestamp },
                { "{timestamp}", timestamp }
            };

            string result = template;
            foreach (var kv in replacements)
            {
                result = ReplaceIgnoreCase(result, kv.Key, kv.Value);
            }
            return result;
        }

        private static bool ContainsAnyToken(string text, params string[] tokens)
        {
            if (string.IsNullOrEmpty(text))
                return false;

            foreach (string token in tokens)
            {
                if (text.IndexOf(token, StringComparison.OrdinalIgnoreCase) >= 0)
                    return true;
            }
            return false;
        }

        private static string ReplaceIgnoreCase(string input, string search, string replacement)
        {
            int index = input.IndexOf(search, StringComparison.OrdinalIgnoreCase);
            if (index < 0)
                return input;

            string literal = (replacement ?? string.Empty).Replace("$", "$$");
            return Regex.Replace(input, Regex.Escape(search), literal, RegexOptions.IgnoreCase);
        }
    }
}
