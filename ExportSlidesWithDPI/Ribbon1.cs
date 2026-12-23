using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using ExportSlidesWithDPIDoing.Models;
using ExportSlidesWithDPIDoing.Services;
using ExportSlidesWithDPIDoing.UI;
using Microsoft.Office.Tools.Ribbon;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

/// <summary>
/// Export slides or selected figures as vector PDF/SVG/EMF/EPS or high-DPI images.
/// </summary>
/// V 8.2.2 — native Fluent 4-group layout + audit fixes & 24bpp RGB TIFF
namespace ExportSlidesWithDPIDoing
{
    public partial class Ribbon1
    {
        private static readonly string[] SupportedFormats = { "pdf", "svg", "emf", "eps", "tif", "png", "jpg", "bmp" };
        private static readonly int[] DpiOptions = { 150, 200, 300, 600, 1200 };
        private const string AutoExportFolderName = "ExportedFigures";
        public const string ScopePageRangeLabel = "按页码范围";
        public const string ScopeSelectionLabel = "仅选中图形";
        public const string CropAutoLabel = "自动裁白边";
        public const string CropKeepLabel = "保留原白边";

        private PowerPoint.Application app;
        private ExportOptions options = new ExportOptions();
        private List<int> selectedPages = new List<int>();
        private bool isExporting = false;
        private bool isInitializing = false;
        private ProgressForm progressForm;
        private string selectedExportFileName = string.Empty;
        private string exportCompletionMessage;
        private string lastExportedFile;
        private ExportReport lastExportReport;
        private string omittedPageNote;
        private readonly HashSet<string> claimedOutputPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        #region Ribbon 初始化

        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            try
            {
                app = Globals.ThisAddIn.Application;
                app.PresentationBeforeClose += App_PresentationBeforeClose;

                options = SettingsService.Load() ?? new ExportOptions();
                if (!IsSupportedFormat(options.Format))
                    options.Format = "pdf";
                if (options.Dpi <= 0)
                    options.Dpi = ExportOptions.DefaultDpi;
                if (!PageRangeParser.Validate(options.PageRangeText))
                    options.PageRangeText = "0";

                InitializeControls();
                BindEvents();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    text: string.Format("初始化失败：{0}", ex.Message),
                    caption: "错误",
                    buttons: MessageBoxButtons.OK,
                    icon: MessageBoxIcon.Error
                );
            }
        }

        private void App_PresentationBeforeClose(PowerPoint.Presentation Pres, ref bool Cancel)
        {
            try
            {
                if (isExporting)
                {
                    Cancel = true;
                    MessageBox.Show(
                        text: "正在导出幻灯片，请等待导出完成后再关闭。",
                        caption: "导出中",
                        buttons: MessageBoxButtons.OK,
                        icon: MessageBoxIcon.Warning
                    );
                    return;
                }

                CloseProgressForm();
                isExporting = false;
                selectedPages.Clear();
                selectedExportFileName = string.Empty;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("关闭时发生错误：" + ex.Message);
            }
        }

        private void DisposeButtonIcons()
        {
            if (app != null)
            {
                try { app.PresentationBeforeClose -= App_PresentationBeforeClose; }
                catch { }
            }

            RibbonButton[] buttons = { button2, button6, button5, buttonInspect, buttonOpenFolder, buttonGroupExportPreview, buttonLocateExport, buttonViewExportReport, buttonNamingRules, button4, button3 };
            foreach (RibbonButton button in buttons)
            {
                if (button != null && button.Image != null)
                {
                    Image image = button.Image;
                    button.Image = null;
                    image.Dispose();
                }
            }

            RibbonMenu[] menus = { menuMarginUnit, menuHelp };
            foreach (RibbonMenu menu in menus)
            {
                if (menu != null && menu.Image != null)
                {
                    Image image = menu.Image;
                    menu.Image = null;
                    image.Dispose();
                }
            }

            RibbonComboBox[] combos = { comboBox2, comboBox1, comboScope, editBox1, comboCrop, editBox2 };
            foreach (RibbonComboBox combo in combos)
            {
                if (combo != null && combo.Image != null)
                {
                    Image image = combo.Image;
                    combo.Image = null;
                    image.Dispose();
                }
            }
        }

        private void InitializeControls()
        {
            isInitializing = true;
            try
            {
                // Unified Fluent GDI+ icon family: 64x64 for large buttons, 32x32 for small controls & field labels.
                DisposeButtonIcons();
                button5.Image = FluentIconRenderer.CreateFolderIcon();
                button2.Image = FluentIconRenderer.CreateExportIcon();
                button6.Image = FluentIconRenderer.CreateSaveAsIcon();
                buttonInspect.Image = FluentIconRenderer.CreateInspectRulerIcon();
                menuHelp.Image = FluentIconRenderer.CreateHelpLargeIcon();

                buttonOpenFolder.Image = FluentIconRenderer.CreateOpenFolderIcon();
                buttonGroupExportPreview.Image = FluentIconRenderer.CreatePreviewIcon();
                buttonLocateExport.Image = FluentIconRenderer.CreateLocateIcon();
                buttonViewExportReport.Image = FluentIconRenderer.CreateReportIcon();
                buttonNamingRules.Image = FluentIconRenderer.CreateNamingIcon();
                menuMarginUnit.Image = FluentIconRenderer.CreateMarginUnitIcon();
                button4.Image = FluentIconRenderer.CreateGuideIcon();
                button3.Image = FluentIconRenderer.CreateAboutIcon();

                comboBox2.Image = FluentIconRenderer.CreateFormatFieldIcon();
                comboBox1.Image = FluentIconRenderer.CreateDpiFieldIcon();
                if (comboScope != null)
                    comboScope.Image = FluentIconRenderer.CreateScopeFieldIcon();
                editBox1.Image = FluentIconRenderer.CreatePageFieldIcon();
                if (comboCrop != null)
                    comboCrop.Image = FluentIconRenderer.CreateCropFieldIcon();
                if (editBox2 != null)
                    editBox2.Image = FluentIconRenderer.CreateMarginFieldIcon();

                comboBox2.Items.Clear();
                foreach (string format in SupportedFormats)
                {
                    var item = Factory.CreateRibbonDropDownItem();
                    item.Label = format.ToUpperInvariant();
                    comboBox2.Items.Add(item);
                }
                comboBox2.Text = options.Format.ToUpperInvariant();

                comboBox1.Items.Clear();
                foreach (int dpi in DpiOptions)
                {
                    var item = Factory.CreateRibbonDropDownItem();
                    item.Label = dpi.ToString(CultureInfo.InvariantCulture) + " DPI";
                    comboBox1.Items.Add(item);
                }
                comboBox1.Text = options.Dpi + " DPI";

                const string outputBoxWidth = "WWWWWWW";
                comboBox2.SizeString = outputBoxWidth;
                comboBox1.SizeString = outputBoxWidth;
                editBox1.Items.Clear();
                foreach (string preset in new[] { "0", "all" })
                {
                    var pageItem = Factory.CreateRibbonDropDownItem();
                    pageItem.Label = preset;
                    editBox1.Items.Add(pageItem);
                }
                editBox1.SizeString = outputBoxWidth;

                if (checkBoxGrayscale != null)
                {
                    checkBoxGrayscale.Checked = options.Grayscale;
                }

                if (checkBoxTimestamp != null)
                {
                    checkBoxTimestamp.Checked = options.AppendTimestamp;
                }

                editBox1.Text = options.PageRangeText;

                if (comboScope != null)
                {
                    comboScope.Items.Clear();
                    foreach (string scopeLabel in new[] { ScopePageRangeLabel, ScopeSelectionLabel })
                    {
                        var scopeItem = Factory.CreateRibbonDropDownItem();
                        scopeItem.Label = scopeLabel;
                        comboScope.Items.Add(scopeItem);
                    }
                    comboScope.SizeString = outputBoxWidth;
                    comboScope.Text = FormatScopeMode(options.ExportSelectionOnly);
                }

                if (checkBoxSplitPdf != null)
                {
                    checkBoxSplitPdf.Checked = options.PdfSplitPerSlide;
                }

                if (comboCrop != null)
                {
                    comboCrop.Items.Clear();
                    foreach (string cropLabel in new[] { CropAutoLabel, CropKeepLabel })
                    {
                        var cropItem = Factory.CreateRibbonDropDownItem();
                        cropItem.Label = cropLabel;
                        comboCrop.Items.Add(cropItem);
                    }
                    comboCrop.SizeString = outputBoxWidth;
                    comboCrop.Text = FormatCropMode(options.CropWhiteSpace || options.ExportSelectionOnly);
                }

                if (editBox2 != null)
                {
                    editBox2.SizeString = outputBoxWidth;
                    PopulateMarginPresets();
                    RefreshMarginDisplay(false);
                }

                SyncMarginUnitMenuChecks();

                if (checkBoxTransparent != null)
                {
                    checkBoxTransparent.Checked = options.TransparentBackground;
                }

                UpdateOutputFolderSuperTip();
                UpdateFormatDependentControls(true);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    text: string.Format("控件初始化失败：{0}", ex.Message),
                    caption: "错误",
                    buttons: MessageBoxButtons.OK,
                    icon: MessageBoxIcon.Error
                );
            }
            finally
            {
                isInitializing = false;
            }
        }

        private void BindEvents()
        {
            this.button2.Click += Button2_Click;
            this.button6.Click += button6_Click_1;
            this.button5.Click += button5_Click_1;

            this.comboBox2.TextChanged += ComboBox2_TextChanged;
            this.comboBox1.TextChanged += ComboBox1_TextChanged;
            if (this.checkBoxGrayscale != null)
                this.checkBoxGrayscale.Click += CheckBoxGrayscale_Click;
            if (this.checkBoxTimestamp != null)
                this.checkBoxTimestamp.Click += CheckBoxTimestamp_Click;

            this.editBox1.TextChanged += EditBox_TextChanged;
            if (this.comboScope != null)
                this.comboScope.TextChanged += ComboScope_TextChanged;
            if (this.checkBoxSplitPdf != null)
                this.checkBoxSplitPdf.Click += CheckBoxSplitPdf_Click;

            if (this.comboCrop != null)
                this.comboCrop.TextChanged += ComboCrop_TextChanged;
            if (this.editBox2 != null)
                this.editBox2.TextChanged += EditBox2_TextChanged;
            if (this.checkMarginUnitPx != null)
                this.checkMarginUnitPx.Click += (s, args) => SetMarginUnitFromMenu(MarginUnit.Pixel);
            if (this.checkMarginUnitMm != null)
                this.checkMarginUnitMm.Click += (s, args) => SetMarginUnitFromMenu(MarginUnit.Millimetre);
            if (this.checkMarginUnitIn != null)
                this.checkMarginUnitIn.Click += (s, args) => SetMarginUnitFromMenu(MarginUnit.Inch);
            if (this.checkMarginUnitPt != null)
                this.checkMarginUnitPt.Click += (s, args) => SetMarginUnitFromMenu(MarginUnit.Point);
            if (this.checkBoxTransparent != null)
                this.checkBoxTransparent.Click += CheckBoxTransparent_Click;

            if (this.buttonInspect != null)
                this.buttonInspect.Click += ButtonInspect_Click;
            if (this.buttonOpenFolder != null)
                this.buttonOpenFolder.Click += ButtonOpenFolder_Click;
            this.buttonLocateExport.Click += ButtonLocateExport_Click;
            this.buttonViewExportReport.Click += ButtonViewExportReport_Click;
            this.buttonGroupExportPreview.Click += ButtonExportPreview_Click;
            this.buttonNamingRules.Click += ButtonNamingRules_Click;
            this.button4.Click += button4_Click_1;
            this.button3.Click += button3_Click;
        }

        #endregion

        #region 事件处理

        private DialogResult ShowMessageBox(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            // Prefer Fluent notice for single-button alerts; fall back to MessageBox for multi-button prompts.
            if (buttons == MessageBoxButtons.OK)
            {
                try
                {
                    OfficeDialogs.ShowNotice(caption ?? "提示", text ?? string.Empty, icon);
                    return DialogResult.OK;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Fluent notice failed, falling back to MessageBox: " + ex.Message);
                }
            }

            try
            {
                return MessageBox.Show(
                    text: text,
                    caption: caption,
                    buttons: buttons,
                    icon: icon,
                    defaultButton: MessageBoxDefaultButton.Button1);
            }
            catch (Exception)
            {
                return DialogResult.None;
            }
        }

        private void ComboBox1_TextChanged(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing)
                return;

            int newDpi;
            if (TryParseDpi(comboBox1.Text, out newDpi))
            {
                int previousReferenceDpi = options.MarginReferenceDpi;
                options.Dpi = newDpi;
                options.RetargetMarginPixels(previousReferenceDpi);
                string formatted = options.Dpi + " DPI";
                if (!string.Equals(comboBox1.Text, formatted, StringComparison.Ordinal))
                {
                    isInitializing = true;
                    try
                    {
                        comboBox1.Text = formatted;
                    }
                    finally
                    {
                        isInitializing = false;
                    }
                }
                SettingsService.Save(options);
                RefreshMarginDisplay(true);
            }
            else
            {
                // Soft revert — avoid interrupting typing with a modal dialog.
                isInitializing = true;
                try
                {
                    comboBox1.Text = options.Dpi + " DPI";
                }
                finally
                {
                    isInitializing = false;
                }
                SetStatusBar("位图精度无效，已恢复为 " + options.Dpi + " DPI");
            }
        }

        private void ComboBox2_TextChanged(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing)
                return;

            try
            {
                string format = (comboBox2.Text ?? string.Empty).Trim().ToLowerInvariant();
                if (IsSupportedFormat(format))
                {
                    int previousReferenceDpi = options.MarginReferenceDpi;
                    options.Format = format;
                    options.RetargetMarginPixels(previousReferenceDpi);
                    UpdateFormatDependentControls(!isExporting);
                    RefreshMarginDisplay(true);
                    SettingsService.Save(options);
                }
                else
                {
                    isInitializing = true;
                    try
                    {
                        comboBox2.Text = options.Format.ToUpperInvariant();
                    }
                    finally
                    {
                        isInitializing = false;
                    }
                    SetStatusBar("仅支持 PDF / SVG / EMF / EPS / TIF / PNG / JPG / BMP");
                }
            }
            catch (Exception ex)
            {
                SetStatusBar("格式设置失败：" + ex.Message);
            }
        }

        private void CheckBoxGrayscale_Click(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing || checkBoxGrayscale == null)
                return;

            options.Grayscale = checkBoxGrayscale.Checked;
            UpdateFormatDependentControls(!isExporting);
            SettingsService.Save(options);
        }

        private void CheckBoxTimestamp_Click(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing || checkBoxTimestamp == null)
                return;

            options.AppendTimestamp = checkBoxTimestamp.Checked;
            SettingsService.Save(options);
        }

        private void EditBox_TextChanged(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing)
                return;

            string fallback = PageRangeParser.Validate(options.PageRangeText) ? options.PageRangeText : "0";
            string input = (editBox1.Text ?? string.Empty).Trim().ToLowerInvariant();
            if (string.IsNullOrEmpty(input))
            {
                editBox1.Text = "0";
                options.PageRangeText = "0";
                SettingsService.Save(options);
                return;
            }

            if (!PageRangeParser.Validate(input))
            {
                editBox1.Text = fallback;
                options.PageRangeText = fallback;
                SetStatusBar("页码格式无效，示例：0 / all / 1-3,5");
                return;
            }

            options.PageRangeText = input;
            SettingsService.Save(options);
        }

        public static string FormatScopeMode(bool selectionOnly)
        {
            return selectionOnly ? ScopeSelectionLabel : ScopePageRangeLabel;
        }

        public static bool TryParseScopeMode(string text, out bool selectionOnly)
        {
            string trimmed = (text ?? string.Empty).Trim();
            if (trimmed == ScopeSelectionLabel || trimmed == "选中图形" || string.Equals(trimmed, "selection", StringComparison.OrdinalIgnoreCase))
            {
                selectionOnly = true;
                return true;
            }
            if (trimmed == ScopePageRangeLabel || trimmed == "页码范围" || trimmed == "全部页面" || string.Equals(trimmed, "pages", StringComparison.OrdinalIgnoreCase))
            {
                selectionOnly = false;
                return true;
            }

            selectionOnly = false;
            return false;
        }

        public static string FormatCropMode(bool cropWhiteSpace)
        {
            return cropWhiteSpace ? CropAutoLabel : CropKeepLabel;
        }

        public static bool TryParseCropMode(string text, out bool cropWhiteSpace)
        {
            string trimmed = (text ?? string.Empty).Trim();
            if (trimmed == CropAutoLabel || trimmed == "自动裁剪白边" || trimmed == "裁白边" || string.Equals(trimmed, "crop", StringComparison.OrdinalIgnoreCase))
            {
                cropWhiteSpace = true;
                return true;
            }
            if (trimmed == CropKeepLabel || trimmed == "保留原画布" || trimmed == "不裁剪" || string.Equals(trimmed, "keep", StringComparison.OrdinalIgnoreCase))
            {
                cropWhiteSpace = false;
                return true;
            }

            cropWhiteSpace = true;
            return false;
        }

        private void ComboScope_TextChanged(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing || comboScope == null)
                return;

            bool selectionOnly;
            if (TryParseScopeMode(comboScope.Text, out selectionOnly))
            {
                options.ExportSelectionOnly = selectionOnly;
                string canonical = FormatScopeMode(selectionOnly);
                if (!string.Equals(comboScope.Text, canonical, StringComparison.Ordinal))
                {
                    isInitializing = true;
                    try
                    {
                        comboScope.Text = canonical;
                    }
                    finally
                    {
                        isInitializing = false;
                    }
                }
                UpdateFormatDependentControls(!isExporting);
                SettingsService.Save(options);
            }
            else
            {
                isInitializing = true;
                try
                {
                    comboScope.Text = FormatScopeMode(options.ExportSelectionOnly);
                }
                finally
                {
                    isInitializing = false;
                }
                SetStatusBar("导出对象仅支持「按页码范围」或「仅选中图形」");
            }
        }

        private void ComboCrop_TextChanged(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing || comboCrop == null)
                return;

            bool cropWhiteSpace;
            if (TryParseCropMode(comboCrop.Text, out cropWhiteSpace))
            {
                options.CropWhiteSpace = cropWhiteSpace;
                string canonical = FormatCropMode(cropWhiteSpace);
                if (!string.Equals(comboCrop.Text, canonical, StringComparison.Ordinal))
                {
                    isInitializing = true;
                    try
                    {
                        comboCrop.Text = canonical;
                    }
                    finally
                    {
                        isInitializing = false;
                    }
                }
                UpdateFormatDependentControls(!isExporting);
                SettingsService.Save(options);
            }
            else
            {
                isInitializing = true;
                try
                {
                    comboCrop.Text = FormatCropMode(options.CropWhiteSpace);
                }
                finally
                {
                    isInitializing = false;
                }
                SetStatusBar("白边裁剪仅支持「自动裁白边」或「保留原白边」");
            }
        }

        private void SetMarginUnitFromMenu(MarginUnit unit)
        {
            if (isInitializing)
                return;

            options.MarginUnit = unit;
            SyncMarginUnitMenuChecks();
            PopulateMarginPresets();
            RefreshMarginDisplay(true);
            SettingsService.Save(options);
        }

        private void SyncMarginUnitMenuChecks()
        {
            bool wasInitializing = isInitializing;
            isInitializing = true;
            try
            {
                if (checkMarginUnitPx != null)
                    checkMarginUnitPx.Checked = options.MarginUnit == MarginUnit.Pixel;
                if (checkMarginUnitMm != null)
                    checkMarginUnitMm.Checked = options.MarginUnit == MarginUnit.Millimetre;
                if (checkMarginUnitIn != null)
                    checkMarginUnitIn.Checked = options.MarginUnit == MarginUnit.Inch;
                if (checkMarginUnitPt != null)
                    checkMarginUnitPt.Checked = options.MarginUnit == MarginUnit.Point;
            }
            finally
            {
                isInitializing = wasInitializing;
            }
        }

        private static readonly string[] MarginUnitLabels = { "像素", "毫米", "英寸", "磅" };

        public static string MarginUnitLabel(MarginUnit unit)
        {
            switch (unit)
            {
                case MarginUnit.Millimetre: return "毫米";
                case MarginUnit.Inch: return "英寸";
                case MarginUnit.Point: return "磅";
                default: return "像素";
            }
        }

        public static bool TryMarginUnitFromLabel(string label, out MarginUnit unit)
        {
            string text = (label ?? string.Empty).Trim();
            if (text == "毫米" || text.Equals("mm", StringComparison.OrdinalIgnoreCase))
            {
                unit = MarginUnit.Millimetre;
                return true;
            }
            if (text == "英寸" || text.Equals("in", StringComparison.OrdinalIgnoreCase))
            {
                unit = MarginUnit.Inch;
                return true;
            }
            if (text == "磅" || text.Equals("pt", StringComparison.OrdinalIgnoreCase))
            {
                unit = MarginUnit.Point;
                return true;
            }
            if (text == "像素" || text.Equals("px", StringComparison.OrdinalIgnoreCase))
            {
                unit = MarginUnit.Pixel;
                return true;
            }

            unit = MarginUnit.Pixel;
            return false;
        }

        private void EditBox2_TextChanged(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing || editBox2 == null)
                return;

            int margin;
            if (TryParseMarginValue(editBox2.Text, options.MarginReferenceDpi, options.MarginUnit, out margin))
            {
                options.MarginPixels = margin;
                RefreshMarginDisplay(true);
                SettingsService.Save(options);
            }
            else
            {
                SetStatusBar("四周留白无效，请输入数字，或带单位如 12 px、1 mm、0.04 in、3 pt");
                RefreshMarginDisplay(false);
            }
        }

        private void CheckBoxSplitPdf_Click(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing || checkBoxSplitPdf == null)
                return;

            options.PdfSplitPerSlide = checkBoxSplitPdf.Checked;
            SettingsService.Save(options);
        }

        private void CheckBoxTransparent_Click(object sender, RibbonControlEventArgs e)
        {
            if (isInitializing || checkBoxTransparent == null)
                return;

            options.TransparentBackground = checkBoxTransparent.Checked;
            SettingsService.Save(options);
        }

        /// <summary>
        /// Explicitly synchronizes current Ribbon text/checkbox states before running an export,
        /// guarding against uncommitted RibbonEditBox text when the user clicks Export directly.
        /// </summary>
        private void SyncAndValidateControlsBeforeExport()
        {
            string formatText = (comboBox2.Text ?? string.Empty).Trim().ToLowerInvariant();
            if (!IsSupportedFormat(formatText))
                throw new InvalidOperationException("不支持的导出格式，请选择 PDF、SVG、EMF、EPS、TIF、PNG、JPG 或 BMP。");
            options.Format = formatText;

            int parsedDpi;
            if (TryParseDpi(comboBox1.Text, out parsedDpi))
            {
                options.Dpi = parsedDpi;
                string formattedDpi = options.Dpi + " DPI";
                if (!string.Equals(comboBox1.Text, formattedDpi, StringComparison.Ordinal))
                {
                    isInitializing = true;
                    try
                    {
                        comboBox1.Text = formattedDpi;
                    }
                    finally
                    {
                        isInitializing = false;
                    }
                }
            }
            else if (options.IsImageFormat)
            {
                throw new InvalidOperationException("无效的位图精度数值，请输入正整数（如 300 或 600 DPI）。");
            }
            else if (options.Dpi <= 0)
            {
                options.Dpi = ExportOptions.DefaultDpi;
            }

            if (checkBoxGrayscale != null)
                options.Grayscale = checkBoxGrayscale.Checked;

            if (checkBoxTimestamp != null)
                options.AppendTimestamp = checkBoxTimestamp.Checked;

            if (comboScope != null)
            {
                bool parsedScope;
                if (TryParseScopeMode(comboScope.Text, out parsedScope))
                    options.ExportSelectionOnly = parsedScope;
            }

            if (!options.ExportSelectionOnly)
                ReadPageRangeFromControls();

            if (comboCrop != null && !options.ExportSelectionOnly)
            {
                bool parsedCrop;
                if (TryParseCropMode(comboCrop.Text, out parsedCrop))
                    options.CropWhiteSpace = parsedCrop;
            }

            if (editBox2 != null && (options.CropWhiteSpace || options.ExportSelectionOnly))
            {
                int margin;
                if (!TryParseMarginValue(editBox2.Text, options.MarginReferenceDpi, options.MarginUnit, out margin))
                    throw new InvalidOperationException("四周留白数值无效，请输入数字，单位由「留白单位」决定。");
                options.MarginPixels = margin;
                RefreshMarginDisplay(false);
            }

            if (checkBoxSplitPdf != null)
                options.PdfSplitPerSlide = checkBoxSplitPdf.Checked;
            if (checkBoxTransparent != null)
                options.TransparentBackground = checkBoxTransparent.Checked;

            SettingsService.Save(options);
        }

        private void Button2_Click(object sender, RibbonControlEventArgs e)
        {
            if (isExporting)
            {
                // Progress window already visible — do not stack another modal.
                SetStatusBar("正在导出中，请稍候…");
                return;
            }

            PowerPoint.Presentation pres = null;
            PowerPoint.Slides slides = null;
            bool exportSucceeded = false;
            exportCompletionMessage = null;
            omittedPageNote = null;
            claimedOutputPaths.Clear();
            try
            {
                SyncAndValidateControlsBeforeExport();

                pres = GetActivePresentationOrNull();
                if (pres == null)
                    throw new InvalidOperationException("当前没有打开的演示文稿。");

                // Auto-pick ExportedFigures next to the deck (or Documents) — no folder dialog on Export.
                EnsureOutputFolderReady(pres, allowPickerFallback: true);

                ExportOptions runOptions = options.Clone();
                runOptions.ExplicitFileName = selectedExportFileName;
                if (!string.IsNullOrEmpty(runOptions.ExplicitFileName))
                    runOptions.OverwritePolicy = FileOverwritePolicy.Overwrite;
                if (runOptions.Grayscale)
                {
                    runOptions.TransparentBackground = false;
                }

                if (runOptions.ExportSelectionOnly)
                {
                    using (var selScope = SlideSelectionScope.CreateFromActiveSelection(app, pres))
                    {
                        lastExportedFile = null;
                        lastExportReport = null;
                        isExporting = true;
                        SetExportControlsEnabled(false);

                        selectedPages = new List<int> { selScope.SlideIndex };
                        runOptions.CropWhiteSpace = true;
                        runOptions.PdfSplitPerSlide = true;

                        ExecuteExportByFormat(pres, selectedPages, runOptions);
                    }
                }
                else
                {
                    slides = pres.Slides;
                    int totalSlideCount = slides.Count;

                    List<string> omittedTokens;
                    selectedPages = PageRangeParser.Parse(
                        options.PageRangeText,
                        totalSlideCount,
                        GetCurrentActiveSlideIndex,
                        out omittedTokens);
                    if (selectedPages.Count == 0)
                        throw new InvalidOperationException("未解析到可导出的有效幻灯片页码，请检查页码范围。");

                    lastExportedFile = null;
                    lastExportReport = null;
                    if (omittedTokens != null && omittedTokens.Count > 0)
                        omittedPageNote = "已忽略超出范围的页码：" + string.Join("、", omittedTokens.ToArray());

                    bool isMergedMultiPagePdf = IsPdfFormat() && !options.PdfSplitPerSlide;
                    if (!string.IsNullOrEmpty(selectedExportFileName) && selectedPages.Count > 1 && !isMergedMultiPagePdf)
                    {
                        throw new InvalidOperationException(
                            "“另存导出”一次只能保存为单个文件（单页，或合并的多页 PDF）；多页拆分导出请直接点击“立即导出”。");
                    }

                    isExporting = true;
                    SetExportControlsEnabled(false);

                    ExecuteExportByFormat(pres, selectedPages, runOptions);
                }

                if (CountCommittedPages() == 0 && CountPages(ExportPageStatus.Failed) > 0)
                    throw new InvalidOperationException(exportCompletionMessage ?? "所选页面均未写入。");
                exportSucceeded = true;
            }
            catch (Exception ex)
            {
                CloseProgressForm();
                if (IsSoftExportException(ex))
                {
                    SetStatusBar(ex.Message);
                }
                else
                {
                    ShowMessageBox(
                        string.Format("导出失败：{0}", ex.Message),
                        "导出错误",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
            }
            finally
            {
                if (exportSucceeded)
                {
                    NotifyExportSucceeded(CountCommittedPages(), options.OutputFolder);
                }

                OutputFileService.ReleaseComObject(slides);
                OutputFileService.ReleaseComObject(pres);
                selectedExportFileName = string.Empty;
                isExporting = false;
                SetExportControlsEnabled(true);
                CloseProgressForm();
            }
        }

        /// <summary>
        /// Soft validation / cancel paths — surface on StatusBar instead of a modal.
        /// </summary>
        private static bool IsSoftExportException(Exception ex)
        {
            if (ex == null)
                return false;

            string msg = ex.Message ?? string.Empty;
            return msg.IndexOf("没有打开的演示文稿", StringComparison.Ordinal) >= 0
                || msg.IndexOf("未选择导出文件夹", StringComparison.Ordinal) >= 0
                || msg.IndexOf("没有有效的幻灯片", StringComparison.Ordinal) >= 0
                || msg.IndexOf("页码范围格式无效", StringComparison.Ordinal) >= 0
                || msg.IndexOf("不支持的导出格式", StringComparison.Ordinal) >= 0
                || msg.IndexOf("一次只能保存为单个文件", StringComparison.Ordinal) >= 0
                || msg.IndexOf("四周留白数值无效", StringComparison.Ordinal) >= 0
                || msg.IndexOf("无效的位图精度", StringComparison.Ordinal) >= 0
                || msg.IndexOf("像素上限", StringComparison.Ordinal) >= 0
                || msg.IndexOf("导出已取消", StringComparison.Ordinal) >= 0;
        }

        private void ExecuteExportByFormat(PowerPoint.Presentation pres, IList<int> pages, ExportOptions runOptions)
        {
            if (runOptions.Format == "pdf")
            {
                ExportPdfSlides(pres, pages, runOptions);
            }
            else if (runOptions.Format == "svg")
            {
                ExportSvgSlides(pres, pages, runOptions);
            }
            else if (runOptions.Format == "emf")
            {
                ExportEmfSlides(pres, pages, runOptions);
            }
            else if (runOptions.Format == "eps")
            {
                ExportEpsSlides(pres, pages, runOptions);
            }
            else if (runOptions.IsImageFormat)
            {
                ExportImageSlides(pres, pages, runOptions);
            }
            else
            {
                throw new NotSupportedException("不支持的导出格式：" + runOptions.Format);
            }
        }

        private PowerPoint.Presentation GetActivePresentationOrNull()
        {
            if (app == null)
                return null;

            PowerPoint.Presentations presentations = null;
            try
            {
                presentations = app.Presentations;
                if (presentations == null || presentations.Count == 0)
                    return null;

                return app.ActivePresentation;
            }
            catch
            {
                return null;
            }
            finally
            {
                OutputFileService.ReleaseComObject(presentations);
            }
        }

        private string GetDefaultInitialFolder(PowerPoint.Presentation pres)
        {
            try
            {
                if (pres != null)
                {
                    string presPath = pres.Path;
                    if (!string.IsNullOrWhiteSpace(presPath) && Directory.Exists(presPath))
                        return presPath;
                }
            }
            catch
            {
            }

            return Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        }

        private int GetCurrentActiveSlideIndex()
        {
            PowerPoint.DocumentWindow window = null;
            PowerPoint.View view = null;
            PowerPoint.Slide slide = null;
            try
            {
                window = app.ActiveWindow;
                view = window.View;
                slide = view.Slide;
                return slide.SlideIndex;
            }
            finally
            {
                OutputFileService.ReleaseComObject(slide);
                OutputFileService.ReleaseComObject(view);
                OutputFileService.ReleaseComObject(window);
            }
        }

        private static string BuildAutoFileName(
            ExportOptions runOptions,
            string presName,
            int? slideNumber,
            int exportIndex,
            string extensionWithDot,
            string timestamp)
        {
            return FileNameTemplateService.BuildFileName(
                runOptions,
                presName,
                slideNumber,
                exportIndex,
                extensionWithDot,
                timestamp);
        }

        private void ExportPdfSlides(PowerPoint.Presentation pres, IList<int> pages, ExportOptions runOptions)
        {
            string timestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
            string presName = pres.Name;

            progressForm = new ProgressForm { TotalSlides = pages.Count };
            progressForm.Show();

            var indexBySlide = new Dictionary<int, int>();
            for (int i = 0; i < pages.Count; i++)
            {
                if (!indexBySlide.ContainsKey(pages[i]))
                    indexBySlide[pages[i]] = i + 1;
            }

            Func<int, string> getSinglePageOutputPath = slideNumber =>
            {
                int exportIdx = indexBySlide.ContainsKey(slideNumber) ? indexBySlide[slideNumber] : 1;
                string fileName = (pages.Count == 1 && !string.IsNullOrEmpty(runOptions.ExplicitFileName))
                    ? EnsureExtension(runOptions.ExplicitFileName, ".pdf")
                    : BuildAutoFileName(runOptions, presName, slideNumber, exportIdx, ".pdf", timestamp);
                return Path.Combine(runOptions.OutputFolder, fileName);
            };

            string mergedFileName = !string.IsNullOrEmpty(runOptions.ExplicitFileName)
                ? EnsureExtension(runOptions.ExplicitFileName, ".pdf")
                : BuildAutoFileName(runOptions, presName, null, 1, ".pdf", timestamp);
            string mergedOutputPath = Path.Combine(runOptions.OutputFolder, mergedFileName);

            PdfExportResult result = VectorPdfService.ExportSlidesAsPdf(
                pres,
                pages,
                runOptions,
                getSinglePageOutputPath,
                mergedOutputPath,
                OnSlideProgress,
                ResetExportProgress,
                claimedOutputPaths);

            if (result != null && !string.IsNullOrEmpty(result.LastOutputPath))
                lastExportedFile = result.LastOutputPath;

            var report = new ExportReport
            {
                OutputFolder = runOptions.OutputFolder,
                Format = "pdf"
            };
            foreach (int slideNumber in pages)
            {
                string outPath = result != null && result.PageOutputPaths.ContainsKey(slideNumber)
                    ? result.PageOutputPaths[slideNumber]
                    : string.Empty;
                bool cropSkipped = result != null && result.CropSkippedSlides.Contains(slideNumber);

                if (result != null && result.FailedSlides.Contains(slideNumber))
                {
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = outPath,
                        Format = "pdf",
                        Status = ExportPageStatus.Failed,
                        ModeDescription = "导出失败",
                        Detail = result.FailureMessages.ContainsKey(slideNumber)
                            ? result.FailureMessages[slideNumber]
                            : (result.FirstFailureMessage ?? string.Empty)
                    });
                }
                else if (result != null && result.SkippedSlides.Contains(slideNumber))
                {
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = string.Empty,
                        Format = "pdf",
                        Status = ExportPageStatus.Skipped,
                        ModeDescription = "已跳过",
                        Detail = "同名文件已存在（按覆盖策略跳过）"
                    });
                }
                else if (string.IsNullOrEmpty(outPath))
                    throw new InvalidOperationException("未确认第 " + slideNumber + " 页的 PDF 输出路径。");
                else
                {
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = outPath,
                        Format = "pdf",
                        Status = cropSkipped ? ExportPageStatus.SuccessVectorUncropped : ExportPageStatus.SuccessVector,
                        ModeDescription = cropSkipped ? "真矢量 PDF（未裁切）" : "真矢量 PDF",
                        Detail = cropSkipped
                            ? "裁切失败，已保留 PowerPoint 原生矢量，没有改成位图。"
                            : (runOptions.PdfSplitPerSlide ? "独立单页矢量" : "合并多页矢量")
                    });
                }
            }
            lastExportReport = report;

            if (result != null && !string.IsNullOrEmpty(result.UnmergedNote))
                exportCompletionMessage = result.UnmergedNote;

            if (result != null && result.CropSkippedSlides.Count > 0)
            {
                exportCompletionMessage = string.Format(
                    CultureInfo.InvariantCulture,
                    "导出完成（页 {0} 未能裁切，已保留原生矢量 PDF）",
                    string.Join(",", result.CropSkippedSlides));
            }

            if (result != null && result.FailedSlides.Count > 0)
            {
                ReportPartialFailures(pages.Count, result.FailedSlides, result.FirstFailureMessage);
            }

            NoteSkipSummary();
        }

        private void ExportSvgSlides(PowerPoint.Presentation pres, IList<int> pages, ExportOptions runOptions)
        {
            string timestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
            string presName = pres.Name;

            progressForm = new ProgressForm { TotalSlides = pages.Count };
            progressForm.Show();

            var failedSlides = new List<int>();
            string firstError = null;
            var report = new ExportReport { OutputFolder = runOptions.OutputFolder, Format = "svg" };
            lastExportReport = report;

            for (int i = 0; i < pages.Count; i++)
            {
                int slideNumber = pages[i];
                string fullPath = string.Empty;
                try
                {
                    string fileName = (pages.Count == 1 && !string.IsNullOrEmpty(runOptions.ExplicitFileName))
                        ? EnsureExtension(runOptions.ExplicitFileName, ".svg")
                        : BuildAutoFileName(runOptions, presName, slideNumber, i + 1, ".svg", timestamp);
                    string desiredPath = Path.Combine(runOptions.OutputFolder, fileName);

                    bool shouldSkip;
                    fullPath = FileNameTemplateService.ResolveTargetPath(desiredPath, runOptions.OverwritePolicy, claimedOutputPaths, out shouldSkip);
                    if (shouldSkip)
                    {
                        report.Records.Add(new ExportPageRecord
                        {
                            SlideNumber = slideNumber,
                            OutputPath = string.Empty,
                            Format = "svg",
                            Status = ExportPageStatus.Skipped,
                            ModeDescription = "已跳过",
                            Detail = "同名文件已存在（按覆盖策略跳过）"
                        });
                        continue;
                    }

                    using (var tempVectorPdf = new OutputFileService.TempFile("pdf"))
                    {
                        NormalizedRect bounds;
                        bool needsExternalCrop;
                        VectorPdfService.ExportSingleSlideStrictVectorPdf(
                            pres,
                            slideNumber,
                            runOptions,
                            tempVectorPdf.Path,
                            out bounds,
                            out needsExternalCrop);

                        fullPath = OutputFileService.WriteWithPolicy(fullPath, runOptions.OverwritePolicy, claimedOutputPaths,
                            target => VectorTranscodeService.ConvertPdfToSvgBuiltIn(
                                tempVectorPdf.Path,
                                target,
                                bounds,
                                runOptions.MarginPoints,
                                needsExternalCrop));
                    }
                    if (fullPath == null)
                    {
                        report.Records.Add(new ExportPageRecord
                        {
                            SlideNumber = slideNumber, OutputPath = string.Empty, Format = runOptions.Format,
                            Status = ExportPageStatus.Skipped, ModeDescription = "已跳过", Detail = "写入时出现同名文件"
                        });
                        continue;
                    }
                    lastExportedFile = fullPath;
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = fullPath,
                        Format = "svg",
                        Status = ExportPageStatus.SuccessVector,
                        ModeDescription = "真矢量 SVG"
                    });
                }
                catch (ExportCancelledException)
                {
                    throw;
                }
                catch (Exception ex) when (!OutputFileService.ShouldAbortBatch(ex))
                {
                    failedSlides.Add(slideNumber);
                    if (firstError == null) firstError = ex.Message;
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = string.Empty,
                        Format = "svg",
                        Status = ExportPageStatus.Failed,
                        ModeDescription = "导出失败",
                        Detail = ex.Message
                    });
                    fullPath = string.Empty;
                    Debug.WriteLine(string.Format("幻灯片 {0} SVG 导出失败：{1}", slideNumber, ex));
                }
                finally
                {
                    OnSlideProgress();
                }
            }

            lastExportReport = report;
            ReportPartialFailures(pages.Count, failedSlides, firstError);
            NoteSkipSummary();
        }

        private void ExportEmfSlides(PowerPoint.Presentation pres, IList<int> pages, ExportOptions runOptions)
        {
            string timestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
            string presName = pres.Name;

            progressForm = new ProgressForm { TotalSlides = pages.Count };
            progressForm.Show();

            var failedSlides = new List<int>();
            string firstError = null;
            var report = new ExportReport { OutputFolder = runOptions.OutputFolder, Format = "emf" };
            lastExportReport = report;

            for (int i = 0; i < pages.Count; i++)
            {
                int slideNumber = pages[i];
                string fullPath = string.Empty;
                try
                {
                    string fileName = (pages.Count == 1 && !string.IsNullOrEmpty(runOptions.ExplicitFileName))
                        ? EnsureExtension(runOptions.ExplicitFileName, ".emf")
                        : BuildAutoFileName(runOptions, presName, slideNumber, i + 1, ".emf", timestamp);
                    string desiredPath = Path.Combine(runOptions.OutputFolder, fileName);

                    bool shouldSkip;
                    fullPath = FileNameTemplateService.ResolveTargetPath(desiredPath, runOptions.OverwritePolicy, claimedOutputPaths, out shouldSkip);
                    if (shouldSkip)
                    {
                        report.Records.Add(new ExportPageRecord
                        {
                            SlideNumber = slideNumber,
                        OutputPath = string.Empty,
                        Format = "emf",
                        Status = ExportPageStatus.Skipped,
                            ModeDescription = "已跳过",
                            Detail = "同名文件已存在（按覆盖策略跳过）"
                        });
                        continue;
                    }

                    fullPath = OutputFileService.WriteWithPolicy(fullPath, runOptions.OverwritePolicy, claimedOutputPaths,
                        target => VectorTranscodeService.ExportSlideAsEmf(pres, slideNumber, runOptions, target));
                    if (fullPath == null)
                    {
                        report.Records.Add(new ExportPageRecord
                        {
                            SlideNumber = slideNumber, OutputPath = string.Empty, Format = runOptions.Format,
                            Status = ExportPageStatus.Skipped, ModeDescription = "已跳过", Detail = "写入时出现同名文件"
                        });
                        continue;
                    }
                    lastExportedFile = fullPath;
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = fullPath,
                        Format = "emf",
                        Status = ExportPageStatus.SuccessVector,
                        ModeDescription = "真矢量 EMF"
                    });
                }
                catch (ExportCancelledException)
                {
                    throw;
                }
                catch (Exception ex) when (!OutputFileService.ShouldAbortBatch(ex))
                {
                    failedSlides.Add(slideNumber);
                    if (firstError == null) firstError = ex.Message;
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = string.Empty,
                        Format = "emf",
                        Status = ExportPageStatus.Failed,
                        ModeDescription = "导出失败",
                        Detail = ex.Message
                    });
                    Debug.WriteLine(string.Format("幻灯片 {0} EMF 导出失败：{1}", slideNumber, ex));
                }
                finally
                {
                    OnSlideProgress();
                }
            }

            lastExportReport = report;
            ReportPartialFailures(pages.Count, failedSlides, firstError);
            NoteSkipSummary();
        }

        private void ExportEpsSlides(PowerPoint.Presentation pres, IList<int> pages, ExportOptions runOptions)
        {
            // Fail fast before rendering PDFs if no EPS PostScript transcoder is available.
            if (string.IsNullOrEmpty(VectorTranscodeService.DiscoverEpsTranscoderPath(runOptions.CustomTranscoderPath)))
            {
                using (var dummy = new OutputFileService.TempFile("pdf"))
                {
                    File.WriteAllBytes(dummy.Path, new byte[] { 0x25 });
                    VectorTranscodeService.TranscodePdfToEps(dummy.Path, dummy.Path + ".eps", false, false, runOptions.CustomTranscoderPath);
                }
            }

            string timestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
            string presName = pres.Name;

            progressForm = new ProgressForm { TotalSlides = pages.Count };
            progressForm.Show();

            var failedSlides = new List<int>();
            string firstError = null;
            var report = new ExportReport { OutputFolder = runOptions.OutputFolder, Format = "eps" };
            lastExportReport = report;

            for (int i = 0; i < pages.Count; i++)
            {
                int slideNumber = pages[i];
                string fullPath = string.Empty;
                try
                {
                    string fileName = (pages.Count == 1 && !string.IsNullOrEmpty(runOptions.ExplicitFileName))
                        ? EnsureExtension(runOptions.ExplicitFileName, ".eps")
                        : BuildAutoFileName(runOptions, presName, slideNumber, i + 1, ".eps", timestamp);
                    string desiredPath = Path.Combine(runOptions.OutputFolder, fileName);

                    bool shouldSkip;
                    fullPath = FileNameTemplateService.ResolveTargetPath(desiredPath, runOptions.OverwritePolicy, claimedOutputPaths, out shouldSkip);
                    if (shouldSkip)
                    {
                        report.Records.Add(new ExportPageRecord
                        {
                            SlideNumber = slideNumber,
                        OutputPath = string.Empty,
                        Format = "eps",
                        Status = ExportPageStatus.Skipped,
                            ModeDescription = "已跳过",
                            Detail = "同名文件已存在（按覆盖策略跳过）"
                        });
                        continue;
                    }

                    NormalizedRect bounds = NormalizedRect.Empty;
                    bool needsExternalCrop = false;
                    float pageWidthPt = 0f;
                    float pageHeightPt = 0f;
                    PowerPoint.PageSetup pageSetup = null;
                    try
                    {
                        pageSetup = pres.PageSetup;
                        pageWidthPt = pageSetup.SlideWidth;
                        pageHeightPt = pageSetup.SlideHeight;
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(pageSetup);
                    }

                    using (var tempVectorPdf = new OutputFileService.TempFile("pdf"))
                    {
                        VectorPdfService.ExportSingleSlideStrictVectorPdf(
                            pres,
                            slideNumber,
                            runOptions,
                            tempVectorPdf.Path,
                            out bounds,
                            out needsExternalCrop);

                        fullPath = OutputFileService.WriteWithPolicy(fullPath, runOptions.OverwritePolicy, claimedOutputPaths,
                            target => VectorTranscodeService.TranscodePdfToEps(
                                tempVectorPdf.Path,
                                target,
                                runOptions.OutlineFonts,
                                needsExternalCrop,
                                runOptions.CustomTranscoderPath,
                                bounds,
                                runOptions.MarginPoints,
                                pageWidthPt,
                                pageHeightPt));
                    }

                    string epsTool = VectorTranscodeService.DiscoverEpsTranscoderPath(runOptions.CustomTranscoderPath);
                    bool popplerCrop = !string.IsNullOrEmpty(epsTool) &&
                        Path.GetFileName(epsTool).IndexOf("pdftocairo", StringComparison.OrdinalIgnoreCase) >= 0;
                    bool epsUncropped = needsExternalCrop && !popplerCrop;
                    if (fullPath == null)
                    {
                        report.Records.Add(new ExportPageRecord
                        {
                            SlideNumber = slideNumber, OutputPath = string.Empty, Format = runOptions.Format,
                            Status = ExportPageStatus.Skipped, ModeDescription = "已跳过", Detail = "写入时出现同名文件"
                        });
                        continue;
                    }
                    lastExportedFile = fullPath;
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = fullPath,
                        Format = "eps",
                        Status = epsUncropped ? ExportPageStatus.SuccessVectorUncropped : ExportPageStatus.SuccessVector,
                        ModeDescription = epsUncropped ? "真矢量 EPS（未裁切）" : "真矢量 EPS",
                        Detail = epsUncropped ? "PDF 裁切框未能改写，当前转码器未按探测边界裁切。" : string.Empty
                    });
                }
                catch (ExportCancelledException)
                {
                    throw;
                }
                catch (Exception ex) when (!OutputFileService.ShouldAbortBatch(ex))
                {
                    failedSlides.Add(slideNumber);
                    if (firstError == null) firstError = ex.Message;
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = string.Empty,
                        Format = "eps",
                        Status = ExportPageStatus.Failed,
                        ModeDescription = "导出失败",
                        Detail = ex.Message
                    });
                    Debug.WriteLine(string.Format("幻灯片 {0} EPS 导出失败：{1}", slideNumber, ex));
                }
                finally
                {
                    OnSlideProgress();
                }
            }

            lastExportReport = report;
            ReportPartialFailures(pages.Count, failedSlides, firstError);
            NoteSkipSummary();
        }

        private void ExportImageSlides(PowerPoint.Presentation pres, IList<int> pages, ExportOptions runOptions)
        {
            string timestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
            string presName = pres.Name;
            string dotExt = "." + runOptions.Format;

            progressForm = new ProgressForm { TotalSlides = pages.Count };
            progressForm.Show();

            var failedSlides = new List<int>();
            string firstError = null;
            var report = new ExportReport { OutputFolder = runOptions.OutputFolder, Format = runOptions.Format };
            lastExportReport = report;

            for (int i = 0; i < pages.Count; i++)
            {
                int slideNumber = pages[i];
                string fullPath = string.Empty;
                try
                {
                    string fileName = (pages.Count == 1 && !string.IsNullOrEmpty(runOptions.ExplicitFileName))
                        ? EnsureExtension(runOptions.ExplicitFileName, dotExt)
                        : BuildAutoFileName(runOptions, presName, slideNumber, i + 1, dotExt, timestamp);

                    string desiredPath = Path.Combine(runOptions.OutputFolder, fileName);
                    bool shouldSkip;
                    fullPath = FileNameTemplateService.ResolveTargetPath(desiredPath, runOptions.OverwritePolicy, claimedOutputPaths, out shouldSkip);
                    if (shouldSkip)
                    {
                        report.Records.Add(new ExportPageRecord
                        {
                            SlideNumber = slideNumber,
                        OutputPath = string.Empty,
                        Format = runOptions.Format,
                        Status = ExportPageStatus.Skipped,
                            ModeDescription = "已跳过",
                            Detail = "同名文件已存在（按覆盖策略跳过）"
                        });
                        continue;
                    }

                    fullPath = OutputFileService.WriteWithPolicy(fullPath, runOptions.OverwritePolicy, claimedOutputPaths,
                        target => ImageExportService.ExportSlideAsImage(pres, slideNumber, runOptions, target));
                    if (fullPath == null)
                    {
                        report.Records.Add(new ExportPageRecord
                        {
                            SlideNumber = slideNumber, OutputPath = string.Empty, Format = runOptions.Format,
                            Status = ExportPageStatus.Skipped, ModeDescription = "已跳过", Detail = "写入时出现同名文件"
                        });
                        continue;
                    }
                    lastExportedFile = fullPath;
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = fullPath,
                        Format = runOptions.Format,
                        Status = ExportPageStatus.SuccessBitmap,
                        ModeDescription = string.Format(CultureInfo.InvariantCulture, "位图 {0} ({1} DPI)", runOptions.Format.ToUpperInvariant(), runOptions.Dpi),
                        Detail = runOptions.Grayscale ? (runOptions.Format == "jpg" || runOptions.Format == "jpeg" ? "灰度外观（RGB 编码）" : "8-bit 灰度") : (runOptions.TransparentBackground && runOptions.Format == "png" ? "透明背景" : string.Empty)
                    });
                }
                catch (ExportCancelledException)
                {
                    throw;
                }
                catch (Exception ex) when (!OutputFileService.ShouldAbortBatch(ex))
                {
                    failedSlides.Add(slideNumber);
                    if (firstError == null) firstError = ex.Message;
                    report.Records.Add(new ExportPageRecord
                    {
                        SlideNumber = slideNumber,
                        OutputPath = string.Empty,
                        Format = runOptions.Format,
                        Status = ExportPageStatus.Failed,
                        ModeDescription = "导出失败",
                        Detail = ex.Message
                    });
                    Debug.WriteLine(string.Format("幻灯片 {0} 导出失败：{1}", slideNumber, ex));
                }
                finally
                {
                    OnSlideProgress();
                }
            }

            lastExportReport = report;
            ReportPartialFailures(pages.Count, failedSlides, firstError);
            NoteSkipSummary();
        }

        private void ReportPartialFailures(int totalCount, List<int> failedSlides, string firstError)
        {
            if (failedSlides == null || failedSlides.Count == 0)
                return;

            int skipped = CountPages(ExportPageStatus.Skipped);
            int committed = Math.Max(0, totalCount - failedSlides.Count - skipped);
            string detail = string.IsNullOrEmpty(firstError) ? string.Empty : ("；原因：" + firstError);
            string failureMessage = string.Format(
                CultureInfo.InvariantCulture,
                committed == 0 ? "未写入文件，失败页 {2}{3}" : "部分导出：写入 {0}/{1}，失败页 {2}{3}",
                committed,
                totalCount,
                string.Join(", ", failedSlides),
                detail);
            if (skipped > 0)
                failureMessage += string.Format(CultureInfo.InvariantCulture, "，跳过 {0} 页", skipped);
            exportCompletionMessage = string.IsNullOrEmpty(exportCompletionMessage)
                ? failureMessage
                : failureMessage + "；" + exportCompletionMessage;
        }

        private void OnSlideProgress()
        {
            if (progressForm != null && !progressForm.IsDisposed && progressForm.CancelRequested)
                throw new ExportCancelledException();

            if (progressForm != null && !progressForm.IsDisposed)
            {
                progressForm.UpdateProgress();
                progressForm.Refresh();
            }
        }

        private void ResetExportProgress()
        {
            if (progressForm != null && !progressForm.IsDisposed)
                progressForm.ResetProgress();
        }

        private void CloseProgressForm()
        {
            if (progressForm != null && !progressForm.IsDisposed)
            {
                try
                {
                    progressForm.ForceClose();
                    progressForm.Dispose();
                }
                catch { }
            }
            progressForm = null;
        }

        private void ReadPageRangeFromControls()
        {
            string rangeText = (editBox1.Text ?? string.Empty).Trim().ToLowerInvariant();
            if (string.IsNullOrEmpty(rangeText))
                rangeText = "0";
            if (!PageRangeParser.Validate(rangeText))
                throw new InvalidOperationException("页码范围格式无效，请输入如 0、all 或 1-3,5。");
            options.PageRangeText = rangeText;
        }

        private int CountCommittedPages()
        {
            return CountPages(ExportPageStatus.SuccessVector)
                + CountPages(ExportPageStatus.SuccessVectorUncropped)
                + CountPages(ExportPageStatus.SuccessBitmap);
        }

        private int CountPages(ExportPageStatus status)
        {
            if (lastExportReport == null || lastExportReport.Records == null)
                return 0;
            int count = 0;
            for (int i = 0; i < lastExportReport.Records.Count; i++)
            {
                if (lastExportReport.Records[i].Status == status)
                    count++;
            }
            return count;
        }

        private void NoteSkipSummary()
        {
            if (!string.IsNullOrEmpty(exportCompletionMessage))
                return;
            int skipped = CountPages(ExportPageStatus.Skipped);
            if (skipped <= 0)
                return;
            int committed = CountCommittedPages();
            exportCompletionMessage = committed == 0
                ? "没有写入新文件（同名文件已按策略跳过）。"
                : string.Format(CultureInfo.InvariantCulture, "已导出 {0} 页，跳过 {1} 页", committed, skipped);
        }

        private void UpdateOutputFolderSuperTip()
        {
            if (button5 != null)
            {
                button5.SuperTip = string.IsNullOrWhiteSpace(options.OutputFolder)
                    ? "选择「立即导出」和「另存导出」共用的文件夹。\n未设置时，两者都使用文稿旁 ExportedFigures。"
                    : ("「立即导出」和「另存导出」共用此文件夹。\n当前位置：" + options.OutputFolder);
            }

            if (button2 != null)
            {
                button2.SuperTip = string.IsNullOrWhiteSpace(options.OutputFolder)
                    ? "按当前设置导出。未设置目录时自动写入文稿旁 ExportedFigures，不弹窗打断。"
                    : ("按当前设置导出到：\n" + options.OutputFolder);
            }

            if (buttonOpenFolder != null)
            {
                if (string.IsNullOrWhiteSpace(options.OutputFolder))
                {
                    buttonOpenFolder.SuperTip = "在资源管理器中打开导出文件夹，并选中最近导出的文件。\n若尚未设置，将自动创建 ExportedFigures。";
                }
                else
                {
                    buttonOpenFolder.SuperTip = "在资源管理器中打开当前导出文件夹，并选中最近导出的文件。\n当前位置：" + options.OutputFolder;
                }
            }

            if (button6 != null)
            {
                button6.SuperTip = string.IsNullOrWhiteSpace(options.OutputFolder)
                    ? "在与「立即导出」相同的目录中命名并导出。\n未选择目录时，使用文稿旁 ExportedFigures。"
                    : ("在与「立即导出」相同的目录中命名并导出。\n当前位置：" + options.OutputFolder);
            }
        }

        private void UpdateFormatDependentControls(bool globalEnabled)
        {
            if (comboBox1 != null)
                comboBox1.Enabled = globalEnabled && options.IsImageFormat;

            if (checkBoxGrayscale != null)
                checkBoxGrayscale.Enabled = globalEnabled && options.IsImageFormat;

            if (editBox1 != null)
                editBox1.Enabled = globalEnabled && !options.ExportSelectionOnly;

            if (checkBoxSplitPdf != null)
                checkBoxSplitPdf.Enabled = globalEnabled && IsPdfFormat() && !options.ExportSelectionOnly;

            if (comboCrop != null)
            {
                comboCrop.Enabled = globalEnabled && !options.ExportSelectionOnly;
                string expectedCropText = FormatCropMode(options.ExportSelectionOnly ? true : options.CropWhiteSpace);
                if (!string.Equals(comboCrop.Text, expectedCropText, StringComparison.Ordinal))
                {
                    bool wasInit = isInitializing;
                    isInitializing = true;
                    try
                    {
                        comboCrop.Text = expectedCropText;
                    }
                    finally
                    {
                        isInitializing = wasInit;
                    }
                }
            }

            bool marginEnabled = globalEnabled && (options.CropWhiteSpace || options.ExportSelectionOnly) && !string.Equals(options.Format, "emf", StringComparison.OrdinalIgnoreCase);
            if (editBox2 != null)
                editBox2.Enabled = marginEnabled;
            if (menuMarginUnit != null)
                menuMarginUnit.Enabled = marginEnabled;

            if (checkBoxTransparent != null)
                checkBoxTransparent.Enabled = globalEnabled && string.Equals(options.Format, "png", StringComparison.OrdinalIgnoreCase) && !options.Grayscale;
        }

        private void SetExportControlsEnabled(bool enabled)
        {
            button2.Enabled = enabled;
            button6.Enabled = enabled;
            button5.Enabled = enabled;
            comboBox2.Enabled = enabled;
            if (menuHelp != null)
                menuHelp.Enabled = enabled;

            if (comboScope != null)
                comboScope.Enabled = enabled;
            if (checkBoxTimestamp != null)
                checkBoxTimestamp.Enabled = enabled;
            if (buttonInspect != null)
                buttonInspect.Enabled = enabled;
            if (buttonOpenFolder != null)
                buttonOpenFolder.Enabled = enabled;
            if (buttonGroupExportPreview != null)
                buttonGroupExportPreview.Enabled = enabled;
            bool hasLastFile = !string.IsNullOrEmpty(lastExportedFile);
            bool hasReport = lastExportReport != null;
            if (buttonLocateExport != null)
                buttonLocateExport.Enabled = enabled && hasLastFile;
            if (buttonViewExportReport != null)
                buttonViewExportReport.Enabled = enabled && hasReport;

            button4.Enabled = enabled;
            button3.Enabled = enabled;

            UpdateFormatDependentControls(enabled);
        }

        private void ButtonInspect_Click(object sender, RibbonControlEventArgs e)
        {
            if (isExporting)
            {
                SetStatusBar("正在导出中，请稍候再检查尺寸…");
                return;
            }

            PowerPoint.Presentation pres = null;
            try
            {
                pres = GetActivePresentationOrNull();
                if (pres == null)
                {
                    SetStatusBar("请先打开演示文稿后再使用尺寸检查");
                    return;
                }

                SyncControlsSoftForInspect();

                double marginMm = (options.ExportSelectionOnly || options.CropWhiteSpace) ? options.MarginMm : 0.0;
                SlideFigureMetrics metrics = SlideSelectionScope.InspectActiveSlideOrSelection(app, pres, marginMm);
                OutputFileService.ReleaseComObject(pres);
                pres = null;

                Func<List<SlideFigureMetrics>> inspectAllSlides = () =>
                {
                    PowerPoint.Presentation activePres = null;
                    try
                    {
                        activePres = GetActivePresentationOrNull();
                        if (activePres == null)
                            return new List<SlideFigureMetrics>();
                        return SlideSelectionScope.InspectAllSlides(activePres, marginMm);
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(activePres);
                    }
                };

                Action<int> navigateToSlide = slideIdx =>
                {
                    PowerPoint.DocumentWindow win = null;
                    PowerPoint.View view = null;
                    try
                    {
                        win = app.ActiveWindow;
                        if (win != null)
                        {
                            view = win.View;
                            if (view != null)
                            {
                                view.GotoSlide(slideIdx);
                                SetStatusBar("已跳转到第 " + slideIdx + " 页");
                            }
                        }
                    }
                    catch (Exception navEx)
                    {
                        SetStatusBar("跳转幻灯片失败：" + navEx.Message);
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(view);
                        OutputFileService.ReleaseComObject(win);
                    }
                };

                OfficeDialogs.ShowInspectionDialog(metrics, options, inspectAllSlides, navigateToSlide);
            }
            catch (Exception ex)
            {
                ShowMessageBox(
                    text: string.Format("尺寸检查失败：{0}", ex.Message),
                    caption: "尺寸检查",
                    buttons: MessageBoxButtons.OK,
                    icon: MessageBoxIcon.Warning);
            }
            finally
            {
                OutputFileService.ReleaseComObject(pres);
            }
        }

        private void SyncControlsSoftForInspect()
        {
            string fmt = (comboBox2.Text ?? string.Empty).Trim().ToLowerInvariant();
            if (IsSupportedFormat(fmt))
                options.Format = fmt;

            int parsedDpi;
            if (TryParseDpi(comboBox1.Text, out parsedDpi))
                options.Dpi = parsedDpi;

            if (checkBoxGrayscale != null)
                options.Grayscale = checkBoxGrayscale.Checked;

            if (checkBoxTimestamp != null)
                options.AppendTimestamp = checkBoxTimestamp.Checked;

            if (comboScope != null)
            {
                bool parsedScope;
                if (TryParseScopeMode(comboScope.Text, out parsedScope))
                    options.ExportSelectionOnly = parsedScope;
            }

            if (comboCrop != null && !options.ExportSelectionOnly)
            {
                bool parsedCrop;
                if (TryParseCropMode(comboCrop.Text, out parsedCrop))
                    options.CropWhiteSpace = parsedCrop;
            }

            int parsedMargin;
            if (editBox2 != null && TryParseMarginValue(editBox2.Text, options.MarginReferenceDpi, options.MarginUnit, out parsedMargin))
                options.MarginPixels = parsedMargin;

            if (checkBoxTransparent != null)
                options.TransparentBackground = checkBoxTransparent.Checked;
        }

        private void ButtonOpenFolder_Click(object sender, RibbonControlEventArgs e)
        {
            PowerPoint.Presentation pres = null;
            try
            {
                if (string.IsNullOrWhiteSpace(options.OutputFolder) || !Directory.Exists(options.OutputFolder))
                {
                    try
                    {
                        pres = GetActivePresentationOrNull();
                        EnsureOutputFolderReady(pres, allowPickerFallback: false);
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(pres);
                        pres = null;
                    }
                }

                if (string.IsNullOrWhiteSpace(options.OutputFolder) || !Directory.Exists(options.OutputFolder))
                {
                    SetStatusBar("尚未设置导出目录，请先点击“选择目录”");
                    return;
                }

                OutputFileService.OpenContainingFolder(options.OutputFolder);
                SetStatusBar("已打开：" + options.OutputFolder);
            }
            catch (Exception ex)
            {
                SetStatusBar("打开导出目录失败：" + ex.Message);
            }
            finally
            {
                OutputFileService.ReleaseComObject(pres);
            }
        }

        private void ButtonLocateExport_Click(object sender, RibbonControlEventArgs e)
        {
            string path = lastExportedFile;
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                lastExportedFile = null;
                SetExportControlsEnabled(!isExporting);
                SetStatusBar("找不到最近导出的文件，可能已移动或删除。");
                return;
            }

            try
            {
                OutputFileService.OpenFolderAndSelectFile(path);
                SetStatusBar("已定位：" + path);
            }
            catch (Exception ex)
            {
                SetStatusBar("定位导出文件失败：" + ex.Message);
            }
        }

        private void ButtonViewExportReport_Click(object sender, RibbonControlEventArgs e)
        {
            if (lastExportReport == null)
            {
                SetStatusBar("本次会话尚未执行导出，暂无导出报告。");
                return;
            }

            try
            {
                OfficeDialogs.ShowExportReportDialog(lastExportReport);
            }
            catch (Exception ex)
            {
                SetStatusBar("打开导出报告失败：" + ex.Message);
            }
        }

        private void ButtonExportPreview_Click(object sender, RibbonControlEventArgs e)
        {
            if (isExporting)
            {
                SetStatusBar("正在导出中，请稍候再预览…");
                return;
            }

            PowerPoint.Presentation pres = null;
            PowerPoint.Slides slides = null;
            try
            {
                pres = GetActivePresentationOrNull();
                if (pres == null)
                {
                    SetStatusBar("请先打开演示文稿后再使用导出预览");
                    return;
                }

                SyncControlsSoftForInspect();
                if (!options.ExportSelectionOnly)
                    ReadPageRangeFromControls();
                ExportOptions previewOptions = options.Clone();
                if (previewOptions.Grayscale)
                    previewOptions.TransparentBackground = false;

                string timestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
                string dotExt = "." + (previewOptions.Format ?? "pdf").Trim().ToLowerInvariant();
                DialogResult previewResult = DialogResult.Cancel;

                if (previewOptions.ExportSelectionOnly)
                {
                    using (var selScope = SlideSelectionScope.CreateFromActiveSelection(app, pres))
                    {
                        previewOptions.CropWhiteSpace = true;
                        string fileName = BuildAutoFileName(previewOptions, pres.Name, selScope.SlideIndex, 1, dotExt, timestamp);
                        using (ExportPreviewResult preview = ImageExportService.CaptureExportPreview(pres, selScope.SlideIndex, previewOptions, fileName))
                        {
                            previewResult = OfficeDialogs.ShowExportPreviewDialog(preview);
                        }
                    }
                }
                else
                {
                    slides = pres.Slides;
                    List<string> omittedTokens;
                    List<int> pages = PageRangeParser.Parse(
                        previewOptions.PageRangeText,
                        slides.Count,
                        GetCurrentActiveSlideIndex,
                        out omittedTokens);
                    if (pages.Count == 0)
                        throw new InvalidOperationException("没有有效的幻灯片可预览，请检查页码范围。");

                    int targetSlide = pages[0];
                    int? nameSlide = (string.Equals(previewOptions.Format, "pdf", StringComparison.OrdinalIgnoreCase) && !previewOptions.PdfSplitPerSlide)
                        ? (int?)null
                        : targetSlide;
                    string fileName = BuildAutoFileName(previewOptions, pres.Name, nameSlide, 1, dotExt, timestamp);

                    using (ExportPreviewResult preview = ImageExportService.CaptureExportPreview(pres, targetSlide, previewOptions, fileName))
                    {
                        previewResult = OfficeDialogs.ShowExportPreviewDialog(preview);
                    }
                }

                OutputFileService.ReleaseComObject(slides);
                slides = null;
                OutputFileService.ReleaseComObject(pres);
                pres = null;

                if (previewResult == DialogResult.OK)
                {
                    Button2_Click(sender, e);
                }
            }
            catch (Exception ex)
            {
                if (IsSoftExportException(ex))
                {
                    SetStatusBar(ex.Message);
                }
                else
                {
                    ShowMessageBox(
                        text: string.Format("导出预览失败：{0}", ex.Message),
                        caption: "导出预览",
                        buttons: MessageBoxButtons.OK,
                        icon: MessageBoxIcon.Warning);
                }
            }
            finally
            {
                OutputFileService.ReleaseComObject(slides);
                OutputFileService.ReleaseComObject(pres);
            }
        }

        private void ButtonNamingRules_Click(object sender, RibbonControlEventArgs e)
        {
            PowerPoint.Presentation pres = null;
            try
            {
                pres = GetActivePresentationOrNull();
                string sampleDeckName = pres != null ? pres.Name : "Manuscript.pptx";
                OutputFileService.ReleaseComObject(pres);
                pres = null;

                if (OfficeDialogs.ShowNamingRulesDialog(options, sampleDeckName))
                {
                    SettingsService.Save(options);
                    SetStatusBar("已更新文件命名规则：" + options.FileNameTemplate);
                }
            }
            catch (Exception ex)
            {
                SetStatusBar("打开命名规则设置失败：" + ex.Message);
            }
            finally
            {
                OutputFileService.ReleaseComObject(pres);
            }
        }

        private void button3_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                OfficeDialogs.ShowAboutDialog();
            }
            catch (Exception ex)
            {
                ShowMessageBox(
                    text: string.Format("打开关于窗口失败：{0}", ex.Message),
                    caption: "错误",
                    buttons: MessageBoxButtons.OK,
                    icon: MessageBoxIcon.Error
                );
            }
        }

        private void button4_Click_1(object sender, RibbonControlEventArgs e)
        {
            try
            {
                OfficeDialogs.ShowGuideDialog();
            }
            catch (Exception ex)
            {
                ShowMessageBox(
                    text: string.Format("打开使用说明失败：{0}", ex.Message),
                    caption: "错误",
                    buttons: MessageBoxButtons.OK,
                    icon: MessageBoxIcon.Error
                );
            }
        }

        private void button5_Click_1(object sender, RibbonControlEventArgs e)
        {
            try
            {
                string initialFolder = !string.IsNullOrEmpty(options.OutputFolder) && Directory.Exists(options.OutputFolder)
                    ? options.OutputFolder
                    : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);

                string selectedFolder = SelectFolderWithPowerPoint(initialFolder);
                if (!string.IsNullOrEmpty(selectedFolder))
                {
                    CommitSharedOutputFolder(selectedFolder);
                    SetStatusBar("导出目录已更新，「立即导出」和「另存导出」将使用：" + selectedFolder);
                }
            }
            catch (Exception ex)
            {
                ShowMessageBox(
                    text: string.Format("选择路径时发生错误：{0}\n请重试", ex.Message),
                    caption: "错误",
                    buttons: MessageBoxButtons.OK,
                    icon: MessageBoxIcon.Error
                );
            }
        }

        /// <summary>
        /// Prefer an existing folder; otherwise create ExportedFigures beside the deck (or under Documents).
        /// Folder picker is only a last-resort fallback when allowPickerFallback is true.
        /// The resolved folder is the single path shared by Export and Save As.
        /// </summary>
        private void EnsureOutputFolderReady(PowerPoint.Presentation pres, bool allowPickerFallback)
        {
            try
            {
                string folder = ResolveSharedOutputFolder(pres, announceAutoFolder: true);
                if (!string.IsNullOrEmpty(folder))
                    return;
            }
            catch (Exception autoEx)
            {
                Debug.WriteLine("Auto export folder failed: " + autoEx.Message);
                if (!allowPickerFallback)
                    throw;
            }

            string baseDir = GetDefaultInitialFolder(pres);
            string chosenFolder = SelectFolderWithPowerPoint(baseDir);
            if (string.IsNullOrWhiteSpace(chosenFolder))
                throw new InvalidOperationException("未选择导出文件夹，已取消导出。");

            CommitSharedOutputFolder(chosenFolder);
        }

        /// <summary>
        /// Returns the one folder used by both Export and Save As.
        /// A folder chosen with 「选择文件夹」 or a previous Save As wins; otherwise ExportedFigures is created and remembered.
        /// </summary>
        private string ResolveSharedOutputFolder(PowerPoint.Presentation pres, bool announceAutoFolder)
        {
            if (!string.IsNullOrWhiteSpace(options.OutputFolder) && Directory.Exists(options.OutputFolder))
            {
                OutputFileService.EnsureOutputFolderIsWritable(options.OutputFolder);
                return options.OutputFolder;
            }

            string baseDir = GetDefaultInitialFolder(pres);
            string autoFolder = Path.Combine(baseDir, AutoExportFolderName);
            Directory.CreateDirectory(autoFolder);
            OutputFileService.EnsureOutputFolderIsWritable(autoFolder);
            CommitSharedOutputFolder(autoFolder);
            if (announceAutoFolder)
                SetStatusBar("已自动使用导出目录：" + autoFolder);
            return autoFolder;
        }

        private void CommitSharedOutputFolder(string folder)
        {
            OutputFileService.EnsureOutputFolderIsWritable(folder);
            options.OutputFolder = folder;
            UpdateOutputFolderSuperTip();
            SettingsService.Save(options);
        }

        private void NotifyExportSucceeded(int pageCount, string folder)
        {
            string folderText = string.IsNullOrEmpty(folder) ? string.Empty : folder;
            string msg;
            if (!string.IsNullOrEmpty(omittedPageNote))
            {
                exportCompletionMessage = string.IsNullOrEmpty(exportCompletionMessage)
                    ? omittedPageNote
                    : exportCompletionMessage + "；" + omittedPageNote;
            }
            if (!string.IsNullOrEmpty(exportCompletionMessage))
            {
                msg = exportCompletionMessage + " → " + folderText;
            }
            else
            {
                msg = pageCount <= 1
                    ? "导出完成 → " + folderText
                    : string.Format(CultureInfo.InvariantCulture, "已导出 {0} 页 → {1}", pageCount, folderText);
            }

            if (pageCount > 0 && progressForm != null && !progressForm.IsDisposed)
            {
                try
                {
                    // Non-blocking complete flash; host closes the form in finally without Sleep.
                    progressForm.ShowCompleted(folderText);
                    progressForm.Refresh();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Progress complete flash failed: " + ex.Message);
                }
            }

            SetStatusBar(msg);
        }

        private void SetStatusBar(string text)
        {
            try
            {
                if (app == null)
                    return;

                // StatusBar is available at runtime on PowerPoint.Application but may be
                // missing from the embedded interop type library used at compile time.
                dynamic powerPoint = app;
                powerPoint.StatusBar = text ?? string.Empty;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("StatusBar update failed: " + ex.Message);
            }
        }

        private string SelectFolderWithPowerPoint(string initialFolder)
        {
            object dialogObject = null;
            try
            {
                dynamic powerPoint = app;
                dialogObject = powerPoint.FileDialog(Office.MsoFileDialogType.msoFileDialogFolderPicker);
                dynamic dialog = dialogObject;
                dialog.Title = "选择导出文件夹";
                dialog.ButtonName = "选择文件夹";
                dialog.InitialFileName = initialFolder.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                    ? initialFolder
                    : initialFolder + Path.DirectorySeparatorChar;
                if (dialog.Show() != -1)
                    return null;

                dynamic selectedItems = dialog.SelectedItems;
                return Convert.ToString(selectedItems[1]);
            }
            finally
            {
                OutputFileService.ReleaseComObject(dialogObject);
            }
        }

        private void button6_Click_1(object sender, RibbonControlEventArgs e)
        {
            if (isExporting)
            {
                SetStatusBar("正在导出中，请稍候…");
                return;
            }

            PowerPoint.Presentation pres = null;
            PowerPoint.Slides slides = null;
            try
            {
                SyncAndValidateControlsBeforeExport();

                pres = GetActivePresentationOrNull();
                if (pres == null)
                    throw new InvalidOperationException("当前没有打开的演示文稿。");

                if (options.ExportSelectionOnly)
                {
                    SlideSelectionScope.EnsureActiveSelectionPresent(app);
                }
                else
                {
                    slides = pres.Slides;
                    List<int> plannedPages = PageRangeParser.Parse(
                        options.PageRangeText,
                        slides.Count,
                        GetCurrentActiveSlideIndex);
                    if (plannedPages.Count == 0)
                        throw new InvalidOperationException("未解析到可导出的有效幻灯片页码，请检查页码范围。");

                    bool isMergedMultiPagePdf = IsPdfFormat() && !options.PdfSplitPerSlide;
                    if (plannedPages.Count > 1 && !isMergedMultiPagePdf)
                    {
                        throw new InvalidOperationException(
                            "“另存导出”一次只能保存为单个文件（单页，或合并的多页 PDF）；多页拆分导出请直接点击“立即导出”。");
                    }
                    OutputFileService.ReleaseComObject(slides);
                    slides = null;
                }

                string sharedFolder = ResolveSharedOutputFolder(pres, announceAutoFolder: false);

                string ext = (options.Format ?? "pdf").Trim().ToLowerInvariant();
                if (!IsSupportedFormat(ext))
                    ext = "pdf";

                // SetFolder forces the shared export directory over PowerPoint's last-visited
                // folder. SetFileName receives only the suggested name, so the edit box does
                // not show the full path.
                IntPtr owner = IntPtr.Zero;
                try
                {
                    if (app != null)
                        owner = new IntPtr(app.HWND);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Save As owner window unavailable: " + ex.Message);
                }

                string selectedFullPath;
                if (!SaveAsFileDialog.TryShow(owner, sharedFolder, SuggestDefaultSaveAsFileName(ext), ext, out selectedFullPath))
                    return;

                string selectedPath = Path.GetDirectoryName(selectedFullPath);
                string selectedFileName = Path.GetFileName(selectedFullPath);

                    if (string.IsNullOrEmpty(selectedPath))
                    {
                        ShowMessageBox(
                            text: "请选择有效的保存路径。",
                            caption: "路径无效",
                            buttons: MessageBoxButtons.OK,
                            icon: MessageBoxIcon.Warning
                        );
                        return;
                    }

                    try
                    {
                        OutputFileService.EnsureOutputFolderIsWritable(selectedPath);
                        OutputFileService.CheckLocalDriveFreeSpace(selectedPath);
                    }
                    catch (UnauthorizedAccessException)
                    {
                        ShowMessageBox(
                            text: "没有权限在所选目录创建文件。",
                            caption: "权限不足",
                            buttons: MessageBoxButtons.OK,
                            icon: MessageBoxIcon.Error
                        );
                        return;
                    }
                    catch (Exception ex)
                    {
                        ShowMessageBox(
                            text: string.Format("保存路径检查失败：{0}\n请选择其他路径。", ex.Message),
                            caption: "路径错误",
                            buttons: MessageBoxButtons.OK,
                            icon: MessageBoxIcon.Error
                        );
                        return;
                    }

                    string fullPath = Path.Combine(selectedPath, selectedFileName);
                    if (File.Exists(fullPath))
                    {
                        try
                        {
                            FileAttributes attributes = File.GetAttributes(fullPath);
                            if ((attributes & FileAttributes.ReadOnly) == FileAttributes.ReadOnly)
                            {
                                ShowMessageBox(
                                    text: "所选文件是只读的，无法替换。",
                                    caption: "文件只读",
                                    buttons: MessageBoxButtons.OK,
                                    icon: MessageBoxIcon.Error
                                );
                                return;
                            }

                            using (FileStream fs = File.Open(fullPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                            {
                            }
                        }
                        catch (IOException)
                        {
                            ShowMessageBox(
                                text: "所选文件正在被其他程序使用，无法替换。",
                                caption: "文件被占用",
                                buttons: MessageBoxButtons.OK,
                                icon: MessageBoxIcon.Error
                            );
                            return;
                        }
                    }

                    string extension = Path.GetExtension(selectedFileName).TrimStart('.').ToLowerInvariant();
                    if (!IsSupportedFormat(extension))
                    {
                        ShowMessageBox(
                            text: "不支持的文件格式，请选择 PDF、SVG、EMF、EPS、TIF、PNG、JPG 或 BMP 格式。",
                            caption: "格式错误",
                            buttons: MessageBoxButtons.OK,
                            icon: MessageBoxIcon.Warning
                        );
                        return;
                    }

                    CommitSharedOutputFolder(selectedPath);
                    options.Format = extension;
                    selectedExportFileName = selectedFileName;

                    isInitializing = true;
                    try
                    {
                        comboBox2.Text = extension.ToUpperInvariant();
                        UpdateFormatDependentControls(!isExporting);
                    }
                    finally
                    {
                        isInitializing = false;
                    }

                    SettingsService.Save(options);
                    OutputFileService.ReleaseComObject(pres);
                    pres = null;
                    Button2_Click(sender, e);
            }
            catch (Exception ex)
            {
                if (IsSoftExportException(ex) || ex.Message.IndexOf("框选要导出的图形", StringComparison.Ordinal) >= 0 || ex.Message.IndexOf("有效幻灯片页码", StringComparison.Ordinal) >= 0)
                {
                    SetStatusBar(ex.Message);
                }
                else
                {
                    ShowMessageBox(
                        text: string.Format("选择路径时发生错误：{0}\n请重试", ex.Message),
                        caption: "错误",
                        buttons: MessageBoxButtons.OK,
                        icon: MessageBoxIcon.Error
                    );
                }
            }
            finally
            {
                OutputFileService.ReleaseComObject(slides);
                OutputFileService.ReleaseComObject(pres);
            }
        }

        private string SuggestDefaultSaveAsFileName(string ext)
        {
            PowerPoint.Presentation pres = null;
            PowerPoint.Slides slides = null;
            try
            {
                pres = GetActivePresentationOrNull();
                if (pres == null)
                    return "Fig." + ext;

                int? slideNumber = GetCurrentActiveSlideIndex();
                if (!options.ExportSelectionOnly)
                {
                    try
                    {
                        ReadPageRangeFromControls();
                    }
                    catch (InvalidOperationException)
                    {
                        // Keep the current slide when the page box is incomplete.
                    }

                    slides = pres.Slides;
                    List<int> pages = PageRangeParser.Parse(options.PageRangeText, slides.Count, GetCurrentActiveSlideIndex);
                    bool mergedPdf = string.Equals(ext, "pdf", StringComparison.OrdinalIgnoreCase)
                        && !options.PdfSplitPerSlide
                        && pages.Count > 1;
                    if (mergedPdf)
                        slideNumber = null;
                    else if (pages.Count >= 1)
                        slideNumber = pages[0];
                }

                return BuildAutoFileName(options, pres.Name, slideNumber, 1, "." + ext, string.Empty);
            }
            catch
            {
                return "Fig." + ext;
            }
            finally
            {
                OutputFileService.ReleaseComObject(slides);
                OutputFileService.ReleaseComObject(pres);
            }
        }

        #endregion

        #region 辅助方法

        private bool IsPdfFormat()
        {
            return string.Equals(options.Format, "pdf", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsSupportedFormat(string format)
        {
            if (string.IsNullOrWhiteSpace(format))
                return false;

            string normalized = format.Trim().ToLowerInvariant();
            return SupportedFormats.Contains(normalized);
        }

        public static bool TryParseDpi(string text, out int dpi)
        {
            dpi = 0;
            if (string.IsNullOrWhiteSpace(text))
                return false;

            string trimmed = text.Trim();
            if (trimmed.EndsWith("dpi", StringComparison.OrdinalIgnoreCase))
            {
                trimmed = trimmed.Substring(0, trimmed.Length - 3).Trim();
            }

            if (string.IsNullOrEmpty(trimmed))
                return false;

            int parsed;
            if (int.TryParse(trimmed, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed) && parsed > 0)
            {
                dpi = parsed;
                return true;
            }

            return false;
        }

        public static bool TryParseMarginValue(string text, int referenceDpi, out int pixels)
        {
            return TryParseMarginValue(text, referenceDpi, MarginUnit.Pixel, out pixels);
        }

        public static bool TryParseMarginValue(string text, int referenceDpi, MarginUnit preferredUnit, out int pixels)
        {
            pixels = 0;
            if (string.IsNullOrWhiteSpace(text))
                return false;

            string trimmed = text.Trim();
            MarginUnit explicitUnit;
            string numberText;
            if (TrySplitMarginToken(trimmed, out numberText, out explicitUnit))
                return ConvertMarginToPixels(numberText, explicitUnit, referenceDpi, out pixels);

            return ConvertMarginToPixels(trimmed, preferredUnit, referenceDpi, out pixels);
        }

        public static string FormatMarginEntry(int marginPixels, int referenceDpi, MarginUnit unit)
        {
            double value = MarginInUnit(marginPixels, referenceDpi, unit);
            if (unit == MarginUnit.Pixel)
                return Math.Round(value, MidpointRounding.AwayFromZero).ToString("0", CultureInfo.InvariantCulture);
            if (unit == MarginUnit.Inch)
                return value.ToString("0.###", CultureInfo.InvariantCulture);
            return value.ToString("0.##", CultureInfo.InvariantCulture);
        }

        private static double MarginInUnit(int marginPixels, int referenceDpi, MarginUnit unit)
        {
            double pixels = Math.Max(0, marginPixels);
            double dpi = Math.Max(1, referenceDpi);
            switch (unit)
            {
                case MarginUnit.Millimetre:
                    return pixels * 25.4 / dpi;
                case MarginUnit.Inch:
                    return pixels / dpi;
                case MarginUnit.Point:
                    return pixels * 72.0 / dpi;
                default:
                    return pixels;
            }
        }

        private static bool TrySplitMarginToken(string text, out string numberText, out MarginUnit unit)
        {
            numberText = text ?? string.Empty;
            unit = MarginUnit.Pixel;
            string trimmed = numberText.Trim();
            if (EndsWithUnit(trimmed, "像素", out numberText) || EndsWithUnit(trimmed, "px", out numberText))
            {
                unit = MarginUnit.Pixel;
                return true;
            }
            if (EndsWithUnit(trimmed, "毫米", out numberText) || EndsWithUnit(trimmed, "mm", out numberText))
            {
                unit = MarginUnit.Millimetre;
                return true;
            }
            if (EndsWithUnit(trimmed, "英寸", out numberText) || EndsWithUnit(trimmed, "inch", out numberText) || EndsWithUnit(trimmed, "in", out numberText))
            {
                unit = MarginUnit.Inch;
                return true;
            }
            if (EndsWithUnit(trimmed, "磅", out numberText) || EndsWithUnit(trimmed, "pt", out numberText))
            {
                unit = MarginUnit.Point;
                return true;
            }

            numberText = trimmed;
            return false;
        }

        private static bool EndsWithUnit(string text, string unitToken, out string numberText)
        {
            numberText = text;
            if (text.EndsWith(unitToken, StringComparison.OrdinalIgnoreCase))
            {
                numberText = text.Substring(0, text.Length - unitToken.Length).Trim();
                return true;
            }
            return false;
        }

        private static bool ConvertMarginToPixels(string numberText, MarginUnit unit, int referenceDpi, out int pixels)
        {
            pixels = 0;
            double value;
            if (!double.TryParse(numberText, NumberStyles.Float, CultureInfo.InvariantCulture, out value) &&
                !double.TryParse(numberText, NumberStyles.Float, CultureInfo.CurrentCulture, out value))
            {
                return false;
            }
            if (value < 0.0 || double.IsNaN(value) || double.IsInfinity(value))
                return false;

            double dpi = Math.Max(1, referenceDpi);
            double converted;
            switch (unit)
            {
                case MarginUnit.Millimetre:
                    converted = value * dpi / 25.4;
                    break;
                case MarginUnit.Inch:
                    converted = value * dpi;
                    break;
                case MarginUnit.Point:
                    converted = value * dpi / 72.0;
                    break;
                default:
                    converted = value;
                    break;
            }

            if (converted > ExportOptions.MaxSafePixelDimension)
                return false;

            pixels = (int)Math.Round(converted, MidpointRounding.AwayFromZero);
            return true;
        }

        private void PopulateMarginPresets()
        {
            if (editBox2 == null)
                return;

            string[] presets;
            switch (options.MarginUnit)
            {
                case MarginUnit.Millimetre:
                    presets = new[] { "0", "0.5", "1", "2", "5" };
                    break;
                case MarginUnit.Inch:
                    presets = new[] { "0", "0.02", "0.04", "0.08", "0.2" };
                    break;
                case MarginUnit.Point:
                    presets = new[] { "0", "2", "4", "8", "12" };
                    break;
                default:
                    presets = new[] { "0", "4", "8", "12", "24" };
                    break;
            }

            bool wasInitializing = isInitializing;
            isInitializing = true;
            try
            {
                editBox2.Items.Clear();
                foreach (string preset in presets)
                {
                    var item = Factory.CreateRibbonDropDownItem();
                    item.Label = preset;
                    editBox2.Items.Add(item);
                }
            }
            finally
            {
                isInitializing = wasInitializing;
            }
        }

        private void RefreshMarginDisplay(bool showStatus)
        {
            if (editBox2 == null)
                return;

            int dpi = options.MarginReferenceDpi;
            string entry = FormatMarginEntry(options.MarginPixels, dpi, options.MarginUnit);
            string unitToken = SettingsService.FormatMarginUnit(options.MarginUnit);
            string displayWithUnit = entry + " " + unitToken;
            string basis = options.IsImageFormat
                ? options.Dpi.ToString(CultureInfo.InvariantCulture) + " DPI 位图"
                : "96 px/英寸矢量参考";
            bool wasInitializing = isInitializing;
            isInitializing = true;
            try
            {
                // Hide unit suffix in the input box — display clean bare number only.
                editBox2.Text = entry;
                editBox2.SuperTip = "每侧留白：" + displayWithUnit + "（当前默认单位：" + MarginUnitLabel(options.MarginUnit) +
                                    " " + unitToken + "，基准：" + basis +
                                    "）。直接输入纯数字即可；也可在「偏好与帮助 -> 留白单位」切换默认单位。";
                SyncMarginUnitMenuChecks();
            }
            finally
            {
                isInitializing = wasInitializing;
            }

            if (showStatus)
                SetStatusBar("四周留白：" + displayWithUnit);
        }

        private static string EnsureExtension(string fileName, string dotExtension)
        {
            if (string.Equals(Path.GetExtension(fileName), dotExtension, StringComparison.OrdinalIgnoreCase))
                return fileName;

            return Path.ChangeExtension(fileName, dotExtension);
        }

        #endregion
    }
}
