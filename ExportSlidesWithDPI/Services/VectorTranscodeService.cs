using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using ExportSlidesWithDPIDoing.Models;
using Office = Microsoft.Office.Core;
using PdfToSvg;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace ExportSlidesWithDPIDoing.Services
{
    public static class VectorTranscodeService
    {
        private const int ProcessTimeoutMs = 60000;

        public static void ConvertPdfToOutlinedSvg(string pdf, string output, string tool, NormalizedRect bounds, double margin, bool crop)
        {
            if (string.IsNullOrEmpty(tool)) throw new InvalidOperationException("文字转轮廓需要 Poppler，请安装 pdftocairo 或选择本地字体。");
            string temp = OutputFileService.CreateStagingPath(output);
            try
            {
                RunHiddenProcess(tool, string.Format("-svg -f 1 -l 1 \"{0}\" \"{1}\"", pdf, temp));
                OutputFileService.VerifyOutputFile(temp);
                string xml = File.ReadAllText(temp);
                var doc = XDocument.Parse(xml);
                if (doc.Root == null || doc.Root.Name.LocalName != "svg" || doc.Descendants(doc.Root.Name.Namespace + "text").Any())
                    throw new InvalidOperationException("未能将所有 SVG 文字转换为路径。");
                if (crop && !bounds.IsEmpty)
                    File.WriteAllText(temp, ApplyCropToSvgMarkup(xml, bounds, margin), new UTF8Encoding(false));
                OutputFileService.CommitOutput(temp, output);
            }
            finally { OutputFileService.SafeDelete(temp); }
        }

        /// <summary>
        /// Converts a single-page vector PDF to SVG out-of-the-box using pure managed PdfToSvg.NET
        /// (zero external executables required). If external CLI crop is needed (when PdfSharp
        /// skipped rewriting a PDF 1.7 object stream), applies exact vector viewBox cropping on the SVG root.
        /// </summary>
        public static void ConvertPdfToSvgBuiltIn(
            string inputPdfPath,
            string outputSvgPath,
            NormalizedRect fallbackCropBounds,
            double marginPoints,
            bool applySvgViewBoxCrop)
        {
            if (string.IsNullOrWhiteSpace(inputPdfPath) || !File.Exists(inputPdfPath))
                throw new FileNotFoundException("用于生成 SVG 的源矢量 PDF 文件不存在。", inputPdfPath);
            if (string.IsNullOrWhiteSpace(outputSvgPath))
                throw new ArgumentException("SVG 输出路径不能为空。", "outputSvgPath");

            string stagingPath = OutputFileService.CreateStagingPath(outputSvgPath);
            try
            {
                // Use LocalFonts so Adobe Illustrator, CorelDRAW, Word, and browsers all keep
                // clean editable system font names (e.g. Arial, Times New Roman) without WOFF errors.
                var svgOptions = new SvgConversionOptions
                {
                    FontResolver = FontResolver.LocalFonts
                };

                using (var doc = PdfDocument.Open(inputPdfPath))
                {
                    if (doc.Pages.Count == 0)
                        throw new InvalidOperationException("源矢量 PDF 不包含任何页面。");

                    if (applySvgViewBoxCrop && !fallbackCropBounds.IsEmpty)
                    {
                        string svgXml = doc.Pages[0].ToSvgString(svgOptions, CancellationToken.None);
                        string croppedXml = ApplyCropToSvgMarkup(svgXml, fallbackCropBounds, marginPoints);
                        File.WriteAllText(stagingPath, croppedXml, new UTF8Encoding(false));
                    }
                    else
                    {
                        doc.Pages[0].SaveAsSvg(stagingPath, svgOptions, CancellationToken.None);
                    }
                }

                OutputFileService.VerifyOutputFile(stagingPath);
                OutputFileService.CommitOutput(stagingPath, outputSvgPath);
            }
            finally
            {
                OutputFileService.SafeDelete(stagingPath);
            }
        }

        public static string ApplyCropToSvgMarkup(string svgXml, NormalizedRect bounds, double marginPoints)
        {
            if (string.IsNullOrWhiteSpace(svgXml) || bounds.IsEmpty)
                return svgXml;

            XDocument xdoc = XDocument.Parse(svgXml, LoadOptions.PreserveWhitespace);
            XElement root = xdoc.Root;
            if (root == null || !string.Equals(root.Name.LocalName, "svg", StringComparison.OrdinalIgnoreCase))
                return svgXml;

            XAttribute viewBoxAttr = root.Attribute("viewBox");
            if (viewBoxAttr == null)
                return svgXml;

            string[] parts = viewBoxAttr.Value.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length != 4)
                return svgXml;

            double vx, vy, vw, vh;
            if (!double.TryParse(parts[0], NumberStyles.Float, CultureInfo.InvariantCulture, out vx) ||
                !double.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out vy) ||
                !double.TryParse(parts[2], NumberStyles.Float, CultureInfo.InvariantCulture, out vw) ||
                !double.TryParse(parts[3], NumberStyles.Float, CultureInfo.InvariantCulture, out vh) ||
                vw <= 0 || vh <= 0)
            {
                return svgXml;
            }

            double safeMargin = Math.Max(0.0, marginPoints);
            double x0 = Math.Max(vx, vx + bounds.Left * vw - safeMargin);
            double y0 = Math.Max(vy, vy + bounds.Top * vh - safeMargin);
            double x1 = Math.Min(vx + vw, vx + bounds.Right * vw + safeMargin);
            double y1 = Math.Min(vy + vh, vy + bounds.Bottom * vh + safeMargin);

            double newW = x1 - x0;
            double newH = y1 - y0;
            if (newW <= 1.0 || newH <= 1.0)
                return svgXml;

            root.SetAttributeValue("width", newW.ToString("0.###", CultureInfo.InvariantCulture));
            root.SetAttributeValue("height", newH.ToString("0.###", CultureInfo.InvariantCulture));
            root.SetAttributeValue("viewBox", string.Format(
                CultureInfo.InvariantCulture,
                "{0:0.###} {1:0.###} {2:0.###} {3:0.###}",
                x0, y0, newW, newH));

            return xdoc.Declaration != null
                ? xdoc.Declaration.ToString() + Environment.NewLine + xdoc.ToString(SaveOptions.DisableFormatting)
                : xdoc.ToString(SaveOptions.DisableFormatting);
        }

        /// <summary>
        /// Exports a slide natively to Windows Enhanced Metafile (EMF) vector format via PowerPoint COM.
        /// </summary>
        public static void ExportSlideAsEmf(PowerPoint.Presentation pres, int slideNumber, ExportOptions options, string outputEmfPath)
        {
            if (pres == null)
                throw new ArgumentNullException("pres");
            if (string.IsNullOrWhiteSpace(outputEmfPath))
                throw new ArgumentException("EMF 输出路径不能为空。", "outputEmfPath");

            string stagingPath = OutputFileService.CreateStagingPath(outputEmfPath);
            PowerPoint.Slides slides = null;
            PowerPoint.Slide slide = null;
            PowerPoint.Shapes shapes = null;
            PowerPoint.ShapeRange shapeRange = null;

            try
            {
                slides = pres.Slides;
                slide = slides[slideNumber];

                bool exportedTight = false;
                if (options != null && options.CropWhiteSpace)
                {
                    try
                    {
                        shapes = slide.Shapes;
                        int[] visibleIndexes = VisibleShapeIndexes(shapes);
                        if (visibleIndexes.Length > 0)
                        {
                            shapeRange = shapes.Range(visibleIndexes);
                            shapeRange.Export(stagingPath, PowerPoint.PpShapeFormat.ppShapeFormatEMF);
                            exportedTight = File.Exists(stagingPath) && new FileInfo(stagingPath).Length > 0;
                        }
                    }
                    catch (Exception ex) when (!OutputFileService.ShouldAbortBatch(ex))
                    {
                        Debug.WriteLine("紧裁 EMF 导出失败，改为整页导出：" + ex.Message);
                        OutputFileService.SafeDelete(stagingPath);
                        exportedTight = false;
                    }
                }

                if (!exportedTight)
                {
                    slide.Export(stagingPath, "EMF");
                }

                OutputFileService.VerifyOutputFile(stagingPath);
                OutputFileService.CommitOutput(stagingPath, outputEmfPath);
            }
            finally
            {
                OutputFileService.ReleaseComObject(shapeRange);
                OutputFileService.ReleaseComObject(shapes);
                OutputFileService.ReleaseComObject(slide);
                OutputFileService.ReleaseComObject(slides);
                OutputFileService.SafeDelete(stagingPath);
            }
        }

        public static string DiscoverEpsTranscoderPath(string customToolPath = null, string engine = "自动选择")
        {
            Func<string, bool> matches = path =>
            {
                string file = Path.GetFileName(path).ToLowerInvariant();
                switch (engine)
                {
                    case "Poppler": return file == "pdftocairo.exe";
                    case "Inkscape": return file == "inkscape.exe";
                    case "Ghostscript": return file == "gswin32c.exe" || file == "gswin64c.exe";
                    default: return true;
                }
            };
            if (!string.IsNullOrWhiteSpace(customToolPath) && matches(customToolPath) && File.Exists(customToolPath))
                return customToolPath;

            // Check real VSTO installation directories (including Assembly.CodeBase before CLR Shadow Copy)
            string[] bundledRelatives =
            {
                Path.Combine("tools", "pdftocairo.exe"),
                Path.Combine("tools", "gswin64c.exe"),
                Path.Combine("tools", "gswin32c.exe"),
                Path.Combine("tools", "inkscape.exe")
            };

            foreach (string baseDir in GetCandidateAddInDirectories())
            {
                foreach (string rel in bundledRelatives)
                {
                    string candidate = Path.Combine(baseDir, rel);
                    if (matches(candidate) && File.Exists(candidate))
                        return candidate;
                }
            }

            string[] pathTools = { "pdftocairo.exe", "gswin64c.exe", "gswin32c.exe", "inkscape.exe" };
            foreach (string exe in pathTools)
            {
                if (!matches(exe)) continue;
                string found = FindExecutableOnPath(exe);
                if (!string.IsNullOrEmpty(found))
                    return found;
            }

            foreach (string candidate in GetCommonInstallPaths())
            {
                if (!string.IsNullOrEmpty(candidate) && matches(candidate) && File.Exists(candidate))
                    return candidate;
            }

            return null;
        }

        public static void TranscodePdfToEps(
            string inputPdfPath,
            string outputEpsPath,
            bool outlineFonts,
            bool needsExternalCrop,
            string customToolPath)
        {
            TranscodePdfToEps(inputPdfPath, outputEpsPath, outlineFonts, needsExternalCrop, customToolPath, NormalizedRect.Empty, 0, 0, 0);
        }

        public static void TranscodePdfToEps(
            string inputPdfPath,
            string outputEpsPath,
            bool outlineFonts,
            bool needsExternalCrop,
            string customToolPath,
            NormalizedRect cropBounds,
            double marginPoints,
            double pageWidthPt,
            double pageHeightPt)
        {
            if (string.IsNullOrWhiteSpace(inputPdfPath) || !File.Exists(inputPdfPath))
                throw new FileNotFoundException("用于 EPS 转换的源矢量 PDF 文件不存在。", inputPdfPath);
            if (string.IsNullOrWhiteSpace(outputEpsPath))
                throw new ArgumentException("EPS 输出文件路径不能为空。", "outputEpsPath");

            string toolPath = DiscoverEpsTranscoderPath(customToolPath);
            if (string.IsNullOrEmpty(toolPath))
            {
                string primaryDir = GetPrimaryAddInDirectory() ?? ".";
                string expectedBundled = Path.Combine(primaryDir, "tools", "pdftocairo.exe");
                throw new InvalidOperationException(string.Format(
                    "当前导出 EPS 需要 PostScript 转码组件（注：PDF、SVG、EMF 已内置纯 C# 引擎，可直接免配置导出）。\n" +
                    "如需导出 EPS，请任选以下方式之一：\n" +
                    "1. 将 Poppler 的 pdftocairo.exe（或 Ghostscript gswin64c.exe）放入：{0}\n" +
                    "2. 安装 Ghostscript / TeX Live / Poppler / Inkscape。\n" +
                    "提示：绝大多数现代期刊与 LaTeX (pdflatex/xelatex) 均直接推荐投递真矢量 PDF。",
                    expectedBundled));
            }

            string stagingPath = OutputFileService.CreateStagingPath(outputEpsPath);
            try
            {
                string arguments = BuildEpsArguments(
                    toolPath,
                    inputPdfPath,
                    stagingPath,
                    outlineFonts,
                    needsExternalCrop,
                    cropBounds,
                    marginPoints,
                    pageWidthPt,
                    pageHeightPt);
                RunHiddenProcess(toolPath, arguments);

                OutputFileService.VerifyOutputFile(stagingPath);
                OutputFileService.CommitOutput(stagingPath, outputEpsPath);
            }
            finally
            {
                OutputFileService.SafeDelete(stagingPath);
            }
        }

        public static string BuildEpsArguments(
            string toolPath,
            string inputPdfPath,
            string stagingPath,
            bool outlineFonts,
            bool needsExternalCrop)
        {
            return BuildEpsArguments(
                toolPath,
                inputPdfPath,
                stagingPath,
                outlineFonts,
                needsExternalCrop,
                NormalizedRect.Empty,
                0,
                0,
                0);
        }

        public static string BuildEpsArguments(
            string toolPath,
            string inputPdfPath,
            string stagingPath,
            bool outlineFonts,
            bool needsExternalCrop,
            NormalizedRect cropBounds,
            double marginPoints,
            double pageWidthPt,
            double pageHeightPt)
        {
            string fileName = (Path.GetFileName(toolPath) ?? string.Empty).ToLowerInvariant();

            if (fileName.Contains("inkscape"))
            {
                var sb = new StringBuilder();
                sb.AppendFormat("\"{0}\" --pdf-page=1 --export-filename=\"{1}\" --export-type=eps",
                    inputPdfPath,
                    stagingPath);

                if (outlineFonts)
                    sb.Append(" --export-text-to-path");

                return sb.ToString();
            }

            if (fileName.StartsWith("gswin", StringComparison.Ordinal) || fileName == "gs.exe" || fileName == "rungs.exe")
            {
                var gs = new StringBuilder();
                gs.Append("-dNOPAUSE -dBATCH -dSAFER -dQUIET -dEPSCrop -sDEVICE=eps2write -dFirstPage=1 -dLastPage=1 ");
                if (outlineFonts)
                    gs.Append("-dNoOutputFonts ");
                gs.AppendFormat("\"-sOutputFile={0}\" \"{1}\"", stagingPath, inputPdfPath);
                return gs.ToString();
            }

            string cropWindow = string.Empty;
            int cropX;
            int cropY;
            int cropW;
            int cropH;
            if (needsExternalCrop &&
                TryPdfToCairoCropWindow(cropBounds, marginPoints, pageWidthPt, pageHeightPt, out cropX, out cropY, out cropW, out cropH))
            {
                cropWindow = string.Format(
                    CultureInfo.InvariantCulture,
                    " -r 72 -x {0} -y {1} -W {2} -H {3}",
                    cropX,
                    cropY,
                    cropW,
                    cropH);
            }

            return string.Format("-eps{0} -f 1 -l 1 \"{1}\" \"{2}\"", cropWindow, inputPdfPath, stagingPath);
        }

        public static bool TryPdfToCairoCropWindow(
            NormalizedRect cropBounds,
            double marginPoints,
            double pageWidthPt,
            double pageHeightPt,
            out int x,
            out int y,
            out int width,
            out int height)
        {
            x = 0;
            y = 0;
            width = 0;
            height = 0;
            if (cropBounds.IsEmpty || pageWidthPt <= 1.0 || pageHeightPt <= 1.0)
                return false;
            if (cropBounds.Right <= cropBounds.Left || cropBounds.Bottom <= cropBounds.Top)
                return false;

            double margin = Math.Max(0.0, marginPoints);
            double left = cropBounds.Left * pageWidthPt - margin;
            double top = cropBounds.Top * pageHeightPt - margin;
            double right = cropBounds.Right * pageWidthPt + margin;
            double bottom = cropBounds.Bottom * pageHeightPt + margin;
            left = Math.Max(0.0, Math.Min(pageWidthPt - 1.0, left));
            top = Math.Max(0.0, Math.Min(pageHeightPt - 1.0, top));
            right = Math.Max(left + 1.0, Math.Min(pageWidthPt, right));
            bottom = Math.Max(top + 1.0, Math.Min(pageHeightPt, bottom));

            x = (int)Math.Round(left, MidpointRounding.AwayFromZero);
            y = (int)Math.Round(top, MidpointRounding.AwayFromZero);
            width = Math.Max(1, (int)Math.Round(right - left, MidpointRounding.AwayFromZero));
            height = Math.Max(1, (int)Math.Round(bottom - top, MidpointRounding.AwayFromZero));
            return true;
        }

        private static int[] VisibleShapeIndexes(PowerPoint.Shapes shapes)
        {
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
                        indexes.Add(i);
                }
                catch (Exception ex) when (!OutputFileService.ShouldAbortBatch(ex))
                {
                    Debug.WriteLine("读取图形可见性失败：" + ex.Message);
                }
                finally
                {
                    OutputFileService.ReleaseComObject(shape);
                }
            }

            return indexes.ToArray();
        }

        private static void RunHiddenProcess(string toolPath, string arguments)
        {
            var stdout = new StringBuilder();
            var stderr = new StringBuilder();

            var startInfo = new ProcessStartInfo
            {
                FileName = toolPath,
                Arguments = arguments,
                UseShellExecute = false,
                CreateNoWindow = true,
                WindowStyle = ProcessWindowStyle.Hidden,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                WorkingDirectory = Path.GetDirectoryName(toolPath) ?? string.Empty
            };

            using (var process = new Process { StartInfo = startInfo })
            {
                process.OutputDataReceived += delegate(object sender, DataReceivedEventArgs e)
                {
                    if (e.Data != null)
                        stdout.AppendLine(e.Data);
                };
                process.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs e)
                {
                    if (e.Data != null)
                        stderr.AppendLine(e.Data);
                };

                if (!process.Start())
                    throw new InvalidOperationException("无法启动矢量转换进程：" + toolPath);

                process.BeginOutputReadLine();
                process.BeginErrorReadLine();

                if (!process.WaitForExit(ProcessTimeoutMs))
                {
                    try
                    {
                        if (!process.HasExited)
                            process.Kill();
                    }
                    catch { }

                    throw new TimeoutException(string.Format(
                        "矢量转换进程执行超时（超过 {0} 秒）：{1}",
                        ProcessTimeoutMs / 1000,
                        Path.GetFileName(toolPath)));
                }

                process.WaitForExit();

                if (process.ExitCode != 0)
                {
                    string errorDetail = stderr.ToString().Trim();
                    if (string.IsNullOrEmpty(errorDetail))
                        errorDetail = stdout.ToString().Trim();

                    throw new InvalidOperationException(string.Format(
                        "EPS 矢量转换失败（工具：{0}，退出码：{1}）。{2}",
                        Path.GetFileName(toolPath),
                        process.ExitCode,
                        string.IsNullOrEmpty(errorDetail) ? string.Empty : "\n详细信息：" + errorDetail));
                }
            }
        }

        /// <summary>
        /// Resolves original VSTO deployment directory via Assembly.CodeBase (before CLR Shadow Copy)
        /// as well as Assembly.Location and AppDomain.BaseDirectory.
        /// </summary>
        public static IList<string> GetCandidateAddInDirectories()
        {
            var dirs = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                string codeBase = typeof(VectorTranscodeService).Assembly.CodeBase;
                if (!string.IsNullOrEmpty(codeBase))
                {
                    var uri = new Uri(codeBase);
                    if (uri.IsFile)
                    {
                        string codeBaseDir = Path.GetDirectoryName(uri.LocalPath);
                        if (!string.IsNullOrEmpty(codeBaseDir) && seen.Add(codeBaseDir))
                            dirs.Add(codeBaseDir);
                    }
                }
            }
            catch { }

            try
            {
                string location = typeof(VectorTranscodeService).Assembly.Location;
                if (!string.IsNullOrEmpty(location))
                {
                    string locDir = Path.GetDirectoryName(location);
                    if (!string.IsNullOrEmpty(locDir) && seen.Add(locDir))
                        dirs.Add(locDir);
                }
            }
            catch { }

            try
            {
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                if (!string.IsNullOrEmpty(baseDir))
                {
                    string trimmed = baseDir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    if (!string.IsNullOrEmpty(trimmed) && seen.Add(trimmed))
                        dirs.Add(trimmed);
                }
            }
            catch { }

            return dirs;
        }

        private static string GetPrimaryAddInDirectory()
        {
            IList<string> dirs = GetCandidateAddInDirectories();
            return dirs.Count > 0 ? dirs[0] : null;
        }

        private static string FindExecutableOnPath(string executableName)
        {
            string pathEnv = Environment.GetEnvironmentVariable("PATH");
            if (string.IsNullOrWhiteSpace(pathEnv))
                return null;

            string[] dirs = pathEnv.Split(new[] { Path.PathSeparator }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < dirs.Length; i++)
            {
                string dir = dirs[i].Trim().Trim('"');
                if (string.IsNullOrEmpty(dir))
                    continue;

                try
                {
                    string fullPath = Path.Combine(dir, executableName);
                    if (File.Exists(fullPath))
                        return fullPath;
                }
                catch { }
            }

            return null;
        }

        private static IEnumerable<string> GetCommonInstallPaths()
        {
            string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            string programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);

            var candidates = new List<string>();

            if (!string.IsNullOrEmpty(programFiles))
            {
                candidates.Add(Path.Combine(programFiles, "poppler", "Library", "bin", "pdftocairo.exe"));
                candidates.Add(Path.Combine(programFiles, "poppler", "bin", "pdftocairo.exe"));
                candidates.Add(Path.Combine(programFiles, "Inkscape", "bin", "inkscape.exe"));
                AddGhostscriptVersions(candidates, Path.Combine(programFiles, "gs"), "gswin64c.exe");
            }

            if (!string.IsNullOrEmpty(programFilesX86))
            {
                candidates.Add(Path.Combine(programFilesX86, "poppler", "Library", "bin", "pdftocairo.exe"));
                candidates.Add(Path.Combine(programFilesX86, "Inkscape", "bin", "inkscape.exe"));
                AddGhostscriptVersions(candidates, Path.Combine(programFilesX86, "gs"), "gswin32c.exe");
            }

            if (!string.IsNullOrEmpty(localAppData))
            {
                candidates.Add(Path.Combine(localAppData, "Programs", "Inkscape", "bin", "inkscape.exe"));
                candidates.Add(Path.Combine(localAppData, "Programs", "MiKTeX", "miktex", "bin", "x64", "pdftocairo.exe"));
            }

            if (!string.IsNullOrEmpty(userProfile))
            {
                string[] condaRoots = { "miniconda3", "anaconda3", "miniforge3" };
                foreach (string conda in condaRoots)
                {
                    candidates.Add(Path.Combine(userProfile, conda, "Library", "bin", "pdftocairo.exe"));
                }
            }

            candidates.Add(@"C:\poppler\Library\bin\pdftocairo.exe");
            candidates.Add(@"C:\tools\poppler\Library\bin\pdftocairo.exe");
            AddTeXLiveGhostscript(candidates, @"C:\texlive");
            AddTeXLiveGhostscript(candidates, @"D:\texlive");

            return candidates;
        }

        private static void AddGhostscriptVersions(List<string> candidates, string gsRoot, string exeName)
        {
            try
            {
                if (!Directory.Exists(gsRoot))
                    return;

                string[] subDirs = Directory.GetDirectories(gsRoot, "gs*");
                Array.Sort(subDirs);
                for (int i = subDirs.Length - 1; i >= 0; i--)
                {
                    candidates.Add(Path.Combine(subDirs[i], "bin", exeName));
                }
            }
            catch { }
        }

        private static void AddTeXLiveGhostscript(List<string> candidates, string texLiveRoot)
        {
            try
            {
                if (!Directory.Exists(texLiveRoot))
                    return;

                string[] years = Directory.GetDirectories(texLiveRoot, "20*");
                Array.Sort(years);
                for (int i = years.Length - 1; i >= 0; i--)
                {
                    candidates.Add(Path.Combine(years[i], "tlpkg", "tlgs", "bin", "gswin64c.exe"));
                    candidates.Add(Path.Combine(years[i], "tlpkg", "tlgs", "bin", "gswin32c.exe"));
                }
            }
            catch { }
        }
    }
}
