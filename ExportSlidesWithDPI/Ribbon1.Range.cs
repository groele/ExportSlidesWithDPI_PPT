using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using ExportSlidesWithDPIDoing.Models;
using ExportSlidesWithDPIDoing.Services;
using ExportSlidesWithDPIDoing.UI;
using Microsoft.Office.Tools.Ribbon;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Office = Microsoft.Office.Core;

namespace ExportSlidesWithDPIDoing
{
    public partial class Ribbon1
    {
        private string previewTimestamp;
        private bool refreshingRange;
        private int cachedTotal = -1;
        private string cachedText;
        private List<int> cachedPages;

        // Custom page numbers are fixed. Reuse the parsed list while the deck size is unchanged.
        private List<int> SummaryPages(int total)
        {
            if (cachedTotal != total || cachedText != options.PageRangeText || cachedPages == null)
            {
                cachedPages = ResolvePages(total);
                cachedText = options.PageRangeText;
                cachedTotal = total;
            }
            return cachedPages;
        }
        private void WindowActivated(PowerPoint.Presentation pres, PowerPoint.DocumentWindow window) { RefreshContext(); }
        private void NewSlide(PowerPoint.Slide slide) { RefreshContext(); }
        private void SelectionChanged(PowerPoint.Selection selection) { RefreshContext(); }

        private void RefreshContext()
        {
            if (isExporting || isInitializing || refreshingRange) return;
            try { RefreshRangeAndFormat(true); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
        }

        private List<int> ResolvePages(int total)
        {
            List<string> invalid;
            var pages = PageRangeParser.Parse(options.PageRangeText, total, GetCurrentActiveSlideIndex, out invalid);
            if (pages.Count == 0 || invalid.Count > 0)
                throw new InvalidOperationException("当前文稿共 " + total + " 页。请在「范围 → 指定页码」重新选页。" +
                    (invalid.Count > 0 ? "\n无效页码：" + string.Join("、", invalid.Take(5)) : ""));
            return pages;
        }

        private void ChangeRange(string text, bool shapes)
        {
            if (isExporting) return;
            options.PageRangeText = text;
            options.ExportSelectionOnly = shapes;
            UpdateFormatDependentControls(true);
            SettingsService.Save(options);
        }

        private void ChoosePages()
        {
            try
            {
                var pres = GetActivePresentationOrNull();
                if (pres == null) throw new InvalidOperationException("请先打开演示文稿。");
                var pages = PageRangeParser.Parse(options.PageRangeText, pres.Slides.Count, GetCurrentActiveSlideIndex);
                if (options.ExportSelectionOnly) pages = new List<int> { GetCurrentActiveSlideIndex() };
                Pick(pres, pages);
            }
            catch (Exception ex) { ShowMessageBox(ex.Message, "指定页码", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        private List<int> Pick(PowerPoint.Presentation pres, IList<int> initial)
        {
            var slides = pres.Slides;
            int total = slides.Count;
            if (total == 0) throw new InvalidOperationException("文稿中没有可选幻灯片。");
            var hidden = new HashSet<int>();
            for (int i = 1; i <= total; i++)
                if (slides[i].SlideShowTransition.Hidden == Office.MsoTriState.msoTrue) hidden.Add(i);
            var setup = pres.PageSetup;
            double aspect = setup.SlideWidth / (double)setup.SlideHeight;
            int width = Math.Max(1, (int)Math.Round(Math.Min(320, 180 * aspect)));
            int height = Math.Max(1, (int)Math.Round(Math.Min(180, 320 / aspect)));
            using (var dialog = new PagePicker(total, initial, hidden, n =>
            {
                using (var temp = new OutputFileService.TempFile("png"))
                {
                    slides[n].Export(temp.Path, "PNG", width, height);
                    using (var img = Image.FromFile(temp.Path)) return new Bitmap(img);
                }
            }))
            {
                if (OfficeDialogs.ShowOwned(dialog) != DialogResult.OK) return null;
                if (slides.Count != total) throw new InvalidOperationException("文稿页数已变化，请重新选择。");
                ChangeRange(dialog.Result, false);
                return ResolvePages(total);
            }
        }

        private void RefreshRangeAndFormat(bool enabled)
        {
            if (refreshingRange) return;
            bool wasInitializing = isInitializing;
            refreshingRange = isInitializing = true;
            try
            {
                int total = 0, count = 0;
                string summary = "当前页";
                string detail = "当前页、全部幻灯片、指定页码或仅选中图形";
                try
                {
                    var pres = GetActivePresentationOrNull();
                    if (pres != null) total = pres.Slides.Count;
                    if (options.ExportSelectionOnly)
                    {
                        summary = "未选中图形";
                        SlideSelectionScope.EnsureActiveSelectionPresent(app);
                        summary = "仅选中图形";
                        count = 1;
                    }
                    else if (options.PageRangeText == "all")
                    {
                        count = total;
                        summary = "全部 " + count + " 页";
                    }
                    else if (options.PageRangeText == "0")
                    {
                        if (total > 0) { summary = "当前第 " + GetCurrentActiveSlideIndex() + " 页"; count = 1; }
                    }
                    else
                    {
                        summary = "请重新选页";
                        var pages = SummaryPages(total);
                        count = pages.Count;
                        string ranges = PageSelection.Compact(pages).Replace(",", "、").Replace("-", "–");
                        summary = ranges.Length <= 9 ? "第 " + ranges + " 页" : "已选 " + count + " 页";
                        detail = PageSelection.Describe(pages) + "，点击「指定页码」可修改。";
                    }
                }
                catch (Exception ex) { detail = ex.Message; }
                // Keep one display item and four commands. A command remains clickable
                // when the user wants to edit an already active custom range.
                if (scopeMenu.Items.Count == 0 || scopeMenu.Items[0].Label != summary)
                    SetChoices(scopeMenu, 0, summary);
                // Keep the count together. The image options field reserves the column width.
                string files = "预计 " + PageSelection.FileCount(options, count)
                    .ToString(CultureInfo.InvariantCulture) + " 个文件";
                if (scopeMenu.SuperTip != detail) scopeMenu.SuperTip = detail;
                if (fileCount.Label != files) fileCount.Label = files;
                bool image = options.IsImageFormat;
                comboBox1.Visible = checkBoxGrayscale.Visible = image;
                comboBox1.Enabled = checkBoxGrayscale.Enabled = enabled && image;
                imageMode.Visible = options.Format == "tif" || options.Format == "jpg";
                imageMode.Enabled = enabled;
                checkBoxTransparent.Visible = options.Format == "png";
                formatMode.Visible = vectorNote.Visible = !image;
                formatNote.Visible = !image || options.Format == "bmp";
                formatMode.Enabled = enabled;
                switch (options.Format)
                {
                    case "pdf":
                        formatMode.Label = "方式";
                        if (count > 1) SetChoices(formatMode, options.PdfSplitPerSlide ? 1 : 0, "合并 PDF", "逐页拆分");
                        else { SetChoices(formatMode, 0, count == 1 ? "单页 PDF" : "待选页"); formatMode.Enabled = false; }
                        formatNote.Label = count + " 页";
                        break;
                    case "svg":
                        formatMode.Label = "字体";
                        SetChoices(formatMode, options.SvgOutline ? 1 : 0, "本地字体", "文字转轮廓");
                        formatNote.Label = options.SvgOutline ? "需 Poppler" : "文本可编辑";
                        break;
                    case "emf":
                        formatMode.Label = "边界";
                        SetChoices(formatMode, 0, options.CropWhiteSpace || options.ExportSelectionOnly ? "按内容裁剪" : "整页画布");
                        formatMode.Enabled = false;
                        formatNote.Label = "不加留白";
                        break;
                    case "eps":
                        formatMode.Label = "引擎";
                        string[] engines = { "自动选择", "Ghostscript", "Inkscape", "Poppler" };
                        SetChoices(formatMode, Array.IndexOf(engines, options.EpsEngine), engines);
                        formatNote.Label = "外部转换";
                        break;
                    case "tif": SetChoices(imageMode, options.TiffLzw ? 0 : 1, "LZW 压缩", "不压缩"); break;
                    case "jpg":
                        SetChoices(imageMode, Array.IndexOf(new[] { 100, 95, 90, 80 }, options.JpegQuality),
                            "质量 100%", "质量 95%", "质量 90%", "质量 80%");
                        break;
                    case "bmp": formatNote.Label = options.Grayscale ? "8 位灰度" : "RGB 彩色"; break;
                }
            }
            finally { isInitializing = wasInitializing; refreshingRange = false; }
        }

        private void SetChoices(RibbonDropDown field, int index, params string[] labels)
        {
            if (field.Items.Count != labels.Length || field.Items[0].Label != labels[0])
            {
                field.Items.Clear();
                foreach (string label in labels)
                {
                    var item = Factory.CreateRibbonDropDownItem();
                    item.Label = label;
                    field.Items.Add(item);
                }
            }
            if (field.SelectedItemIndex != index) field.SelectedItemIndex = Math.Max(0, index);
        }

        private void FormatModeChanged(object sender, RibbonControlEventArgs args)
        {
            if (isInitializing || formatMode.SelectedItem == null) return;
            if (options.Format == "pdf" && formatMode.Items.Count == 2) options.PdfSplitPerSlide = formatMode.SelectedItemIndex == 1;
            if (options.Format == "svg") options.SvgOutline = formatMode.SelectedItemIndex == 1;
            if (options.Format == "eps") options.EpsEngine = formatMode.SelectedItem.Label;
            UpdateFormatDependentControls(true);
            SettingsService.Save(options);
        }

        private void ImageModeChanged(object sender, RibbonControlEventArgs args)
        {
            if (isInitializing || imageMode.SelectedItemIndex < 0) return;
            if (options.Format == "tif") options.TiffLzw = imageMode.SelectedItemIndex == 0;
            if (options.Format == "jpg") options.JpegQuality = new[] { 100, 95, 90, 80 }[imageMode.SelectedItemIndex];
            SettingsService.Save(options);
        }

        private void RefreshMarginHint()
        {
            menuMarginUnit.Label = SettingsService.FormatMarginUnit(options.MarginUnit);
            string hint = options.Format == "emf" ? "EMF 不追加留白" :
                !options.CropWhiteSpace && !options.ExportSelectionOnly ? "保留画布，不加留白" :
                options.MarginUnit == MarginUnit.Millimetre ? "每边　约 " + options.MarginPixels + " px" :
                "每边　约 " + options.MarginMm.ToString("0.##", CultureInfo.InvariantCulture) + " mm";
            if (marginHint.Label != hint) marginHint.Label = hint;
        }

        private static void ValidateCanvas(PowerPoint.Presentation pres, ExportOptions settings)
        {
            if (!settings.IsImageFormat || pres == null) return;
            var setup = pres.PageSetup;
            int max = ImageExportService.MaxDpiForSlide(setup.SlideWidth, setup.SlideHeight);
            if (settings.Dpi > max) throw new InvalidOperationException("当前画布在 " + settings.Dpi +
                " DPI 下超过 8192 像素。请改用 " + max + " DPI 或更低精度。");
        }

        private void ApplyPreset(int preset)
        {
            try
            {
                var next = options.Clone();
                int previous = next.MarginReferenceDpi;
                next.CropWhiteSpace = preset != 3;
                if (preset == 3)
                {
                    next.Format = "pdf";
                    next.PdfSplitPerSlide = false;
                    next.RetargetMarginPixels(previous);
                }
                else
                {
                    next.Format = preset == 2 ? "png" : "tif";
                    next.Dpi = preset == 0 ? 600 : preset == 1 ? 1200 : 300;
                    next.Grayscale = preset == 1;
                    next.TransparentBackground = preset == 2;
                    if (preset != 2) next.TiffLzw = true;
                    next.MarginUnit = preset == 2 ? MarginUnit.Pixel : MarginUnit.Millimetre;
                    next.MarginPixels = preset == 2 ? 10 : (int)Math.Round(next.Dpi / 25.4);
                    var pres = GetActivePresentationOrNull();
                    if (pres != null)
                    {
                        var setup = pres.PageSetup;
                        int max = ImageExportService.MaxDpiForSlide(setup.SlideWidth, setup.SlideHeight);
                        if (next.Dpi > max)
                        {
                            if (ShowMessageBox("本页按 " + next.Dpi + " DPI 导出会超过 8192 像素。改用当前画布可用的 " +
                                max + " DPI 并应用其余预设吗？", "导出预设", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
                                != DialogResult.Yes) return;
                            int old = next.MarginReferenceDpi;
                            next.Dpi = max;
                            next.RetargetMarginPixels(old);
                        }
                    }
                }
                isInitializing = true;
                options = next;
                comboBox2.Text = next.Format.ToUpperInvariant();
                comboBox1.Text = next.Dpi + " DPI";
                checkBoxGrayscale.Checked = next.Grayscale;
                checkBoxTransparent.Checked = next.TransparentBackground;
                PopulateMarginPresets();
                RefreshMarginDisplay(false);
                UpdateFormatDependentControls(true);
                SettingsService.Save(next);
            }
            catch (Exception ex) { ShowMessageBox(ex.Message, "导出预设", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            finally { isInitializing = false; }
        }

        private DialogResult PreviewPages(PowerPoint.Presentation pres, ExportOptions settings)
        {
            ValidateCanvas(pres, settings);
            previewTimestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
            var pages = settings.ExportSelectionOnly ? new List<int> { GetCurrentActiveSlideIndex() } : ResolvePages(pres.Slides.Count);
            if (settings.ExportSelectionOnly)
            {
                SlideSelectionScope.EnsureActiveSelectionPresent(app);
                settings.CropWhiteSpace = true;
                settings.PdfSplitPerSlide = true;
            }
            string deckName = pres.Name;
            string folder = !Directory.Exists(settings.OutputFolder) ? Path.Combine(GetDefaultInitialFolder(pres), AutoExportFolderName) : settings.OutputFolder;
            Func<int, int, ExportPreviewResult> render = (page, index) =>
            {
                int? namePage = settings.Format == "pdf" && !settings.PdfSplitPerSlide ? (int?)null : page;
                string file = BuildAutoFileName(settings, deckName, namePage, index + 1, "." + settings.Format, previewTimestamp);
                if (!settings.ExportSelectionOnly) return ImageExportService.CaptureExportPreview(pres, page, settings, file);
                using (var selection = SlideSelectionScope.CreateFromActiveSelection(app, pres))
                    return ImageExportService.CaptureExportPreview(pres, selection.SlideIndex, settings, file);
            };
            using (var dialog = new ExportPreviewDialog(pages, settings, folder, render, old => Pick(pres, old)))
                return OfficeDialogs.ShowOwned(dialog);
        }
    }
}
