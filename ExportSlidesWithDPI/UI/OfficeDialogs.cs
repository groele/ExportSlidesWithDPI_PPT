using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;
using ExportSlidesWithDPIDoing.Models;
using ExportSlidesWithDPIDoing.Services;

namespace ExportSlidesWithDPIDoing.UI
{
    /// <summary>
    /// Modern Microsoft Office 365 Fluent-styled modal dialogs for figure inspection, user guide, and about info.
    /// </summary>
    public static class OfficeDialogs
    {
        private const string DeveloperHomePageUrl = "https://groele.github.io/SK-Creative.github.io/";

        private static readonly Color AccentRed = Color.FromArgb(196, 62, 28);           // #C43E1C
        private static readonly Color AccentRedHover = Color.FromArgb(169, 50, 21);      // #A93215
        private static readonly Color AccentRedPressed = Color.FromArgb(142, 41, 17);    // #8E2911
        private static readonly Color OfficeBlue = Color.FromArgb(43, 87, 154);          // #2B579A
        private static readonly Color EmeraldGreen = Color.FromArgb(16, 124, 65);        // #107C41
        private static readonly Color FolderGold = Color.FromArgb(232, 163, 37);         // #E8A325

        private static readonly Color TitleColor = Color.FromArgb(32, 31, 30);           // #201F1E
        private static readonly Color BodyColor = Color.FromArgb(50, 49, 48);            // #323130
        private static readonly Color SecondaryTextColor = Color.FromArgb(96, 94, 92);   // #605E5C

        private static readonly Color SurfaceSubtle = Color.FromArgb(250, 249, 248);     // #FAF9F8
        private static readonly Color BorderSubtle = Color.FromArgb(225, 223, 221);      // #E1DFDD
        private static readonly Color RowDividerColor = Color.FromArgb(237, 235, 233);   // #EDEBE9
        private static readonly Color ButtonBorderColor = Color.FromArgb(200, 198, 196); // #C8C6C4
        private static readonly Color ButtonHoverSubtle = Color.FromArgb(243, 242, 241); // #F3F2F1
        private static readonly Color ButtonDownSubtle = Color.FromArgb(232, 230, 228);  // #E8E6E4

        private static readonly Color WarningFill = Color.FromArgb(255, 244, 206);       // #FFF4CE
        private static readonly Color WarningBorder = Color.FromArgb(237, 212, 142);     // #EDD48E

        /// <summary>
        /// Displays the scientific figure physical size, pixel dimensions, and single/double column typography inspection dialog.
        /// </summary>
        public static void ShowInspectionDialog(
            SlideFigureMetrics metrics,
            ExportOptions options,
            Func<List<SlideFigureMetrics>> inspectAllSlides = null,
            Action<int> navigateToSlide = null)
        {
            if (metrics == null)
                return;

            ExportOptions effectiveOptions = options ?? new ExportOptions();
            List<IDisposable> resources = new List<IDisposable>();

            using (Form dialog = CreateBaseDialog("尺寸检查", resources, out Font baseFont, out Font titleFont, out Font boldBodyFont, out Font subFont, out float dpi))
            {
                int clientWidth = S(520, dpi);
                int padX = S(24, dpi);
                int contentWidth = clientWidth - padX * 2;
                int accentHeight = Math.Max(4, S(4, dpi));

                AddTopAccentBar(dialog, clientWidth, accentHeight);

                Bitmap inspectIcon = FluentIconRenderer.CreateInspectRulerIcon();
                resources.Add(inspectIcon);

                int y = accentHeight + S(18, dpi);
                y = AddDialogHeader(
                    dialog,
                    inspectIcon,
                    S(30, dpi),
                    "图形尺寸与论文排版检查",
                    "基于当前图形边界与导出设置计算的物理毫米尺寸及期刊版面折算参考",
                    titleFont,
                    subFont,
                    padX,
                    y,
                    contentWidth,
                    dpi);

                y += S(14, dpi);

                // Build key-value rows
                var rows = new List<KeyValuePair<string, string>>();

                string scopeText;
                if (metrics.IsSelection)
                {
                    scopeText = string.Format(
                        CultureInfo.InvariantCulture,
                        "选中图形（第 {0} 页，{1} 个对象）",
                        metrics.SlideIndex,
                        metrics.ObjectCount);
                }
                else if (metrics.ObjectCount > 0)
                {
                    scopeText = string.Format(
                        CultureInfo.InvariantCulture,
                        "当前第 {0} 页可见内容（{1} 个对象）",
                        metrics.SlideIndex,
                        metrics.ObjectCount);
                }
                else
                {
                    scopeText = string.Format(
                        CultureInfo.InvariantCulture,
                        "当前第 {0} 页可见内容（空白页）",
                        metrics.SlideIndex);
                }
                rows.Add(new KeyValuePair<string, string>("检测范围", scopeText));

                string sizeText = string.Format(
                    CultureInfo.InvariantCulture,
                    "宽 {0:0.0} mm × 高 {1:0.0} mm",
                    metrics.WidthMm,
                    metrics.HeightMm);
                if ((effectiveOptions.ExportSelectionOnly || effectiveOptions.CropWhiteSpace) && effectiveOptions.MarginPixels > 0)
                {
                    int marginDpi = Math.Max(1, effectiveOptions.MarginReferenceDpi);
                    sizeText += string.Format(
                        CultureInfo.InvariantCulture,
                        "（每侧留白 {0} {1}）",
                        Ribbon1.FormatMarginEntry(effectiveOptions.MarginPixels, marginDpi, effectiveOptions.MarginUnit),
                        Ribbon1.MarginUnitLabel(effectiveOptions.MarginUnit));
                }
                rows.Add(new KeyValuePair<string, string>("实际物理尺寸", sizeText));

                int safeDpi = effectiveOptions.Dpi > 0 ? effectiveOptions.Dpi : ExportOptions.DefaultDpi;
                int pxWidth = Math.Max(1, (int)Math.Round(metrics.WidthMm * safeDpi / 25.4));
                int pxHeight = Math.Max(1, (int)Math.Round(metrics.HeightMm * safeDpi / 25.4));
                string pixelText = effectiveOptions.IsVectorFormat
                    ? string.Format(CultureInfo.InvariantCulture, "{0} × {1} px（当前为真矢量模式，按 {2} DPI 折算参考）", pxWidth, pxHeight, safeDpi)
                    : string.Format(CultureInfo.InvariantCulture, "{0} × {1} px（按当前 {2} DPI 计算）", pxWidth, pxHeight, safeDpi);
                rows.Add(new KeyValuePair<string, string>("位图像素尺寸", pixelText));

                if (metrics.MinFontSizePt.HasValue || metrics.MinLineWeightPt.HasValue)
                {
                    List<string> typeParts = new List<string>();
                    if (metrics.MinFontSizePt.HasValue)
                        typeParts.Add(string.Format(CultureInfo.InvariantCulture, "最小字号 {0:0.#} pt", metrics.MinFontSizePt.Value));
                    if (metrics.MinLineWeightPt.HasValue)
                        typeParts.Add(string.Format(CultureInfo.InvariantCulture, "最小线宽 {0:0.##} pt", metrics.MinLineWeightPt.Value));
                    rows.Add(new KeyValuePair<string, string>("最小字号 / 线宽", string.Join("  ·  ", typeParts.ToArray())));
                }

                double widthMm = Math.Max(0.1, metrics.WidthMm);
                double singleColScale = 89.0 / widthMm;
                double doubleColScale = 180.0 / widthMm;
                int singleColEffDpi = Math.Max(1, (int)Math.Round(safeDpi / singleColScale));
                int doubleColEffDpi = Math.Max(1, (int)Math.Round(safeDpi / doubleColScale));

                string singleDpiSuffix = effectiveOptions.IsVectorFormat
                    ? string.Format(CultureInfo.InvariantCulture, "有效 {0} DPI（矢量无损）", singleColEffDpi)
                    : string.Format(CultureInfo.InvariantCulture, "有效 {0} DPI", singleColEffDpi);
                string doubleDpiSuffix = effectiveOptions.IsVectorFormat
                    ? string.Format(CultureInfo.InvariantCulture, "有效 {0} DPI（矢量无损）", doubleColEffDpi)
                    : string.Format(CultureInfo.InvariantCulture, "有效 {0} DPI", doubleColEffDpi);

                bool showSmallFontWarning = false;
                if (metrics.MinFontSizePt.HasValue)
                {
                    double singleColFontPt = metrics.MinFontSizePt.Value * singleColScale;
                    double doubleColFontPt = metrics.MinFontSizePt.Value * doubleColScale;

                    rows.Add(new KeyValuePair<string, string>(
                        "单栏参考 (89 mm)",
                        string.Format(CultureInfo.InvariantCulture, "等效最小字号 {0:0.0} pt  |  {1}", singleColFontPt, singleDpiSuffix)));
                    rows.Add(new KeyValuePair<string, string>(
                        "双栏参考 (180 mm)",
                        string.Format(CultureInfo.InvariantCulture, "等效最小字号 {0:0.0} pt  |  {1}", doubleColFontPt, doubleDpiSuffix)));

                    if (singleColFontPt < 5.5)
                    {
                        showSmallFontWarning = true;
                    }
                }
                else
                {
                    rows.Add(new KeyValuePair<string, string>(
                        "单栏参考 (89 mm)",
                        string.Format(CultureInfo.InvariantCulture, "缩放 {0:0}%  |  {1}", singleColScale * 100.0, singleDpiSuffix)));
                    rows.Add(new KeyValuePair<string, string>(
                        "双栏参考 (180 mm)",
                        string.Format(CultureInfo.InvariantCulture, "缩放 {0:0}%  |  {1}", doubleColScale * 100.0, doubleDpiSuffix)));
                }

                BorderedCardPanel summaryCard = BuildKeyValueCard(
                    rows,
                    padX,
                    y,
                    contentWidth,
                    S(136, dpi),
                    baseFont,
                    boldBodyFont,
                    dpi);
                dialog.Controls.Add(summaryCard);
                y = summaryCard.Bottom;

                if (showSmallFontWarning)
                {
                    y += S(12, dpi);
                    string warningText = "排版提示：放入期刊单栏 (89 mm) 后等效最小字号小于 5.5 pt，印刷成稿可能偏小不易辨识。建议适当调大 PPT 字号，或采用双栏 (180 mm) 排版。";
                    BorderedCardPanel warningCard = BuildWarningBanner(warningText, padX, y, contentWidth, baseFont, dpi);
                    dialog.Controls.Add(warningCard);
                    y = warningCard.Bottom;
                }

                y += S(18, dpi);

                Button okButton = CreatePrimaryButton("确定", baseFont, dpi);
                okButton.DialogResult = DialogResult.OK;

                var actionButtons = new List<Button>();
                bool openBatchRequested = false;
                if (inspectAllSlides != null)
                {
                    Button batchButton = CreateSecondaryButton("全文批量检查", baseFont, dpi);
                    batchButton.Click += (s, args) =>
                    {
                        openBatchRequested = true;
                        dialog.DialogResult = DialogResult.Cancel;
                        dialog.Close();
                    };
                    actionButtons.Add(batchButton);
                }
                actionButtons.Add(okButton);

                Panel actionBar = BuildActionBar(clientWidth, y, actionButtons.ToArray(), dpi);
                dialog.Controls.Add(actionBar);

                dialog.AcceptButton = okButton;
                dialog.CancelButton = okButton;
                dialog.ClientSize = new Size(clientWidth, actionBar.Bottom);

                ShowModal(dialog);

                if (openBatchRequested && inspectAllSlides != null)
                {
                    List<SlideFigureMetrics> allMetrics = inspectAllSlides();
                    ShowBatchInspectionDialog(allMetrics, effectiveOptions, navigateToSlide);
                }
            }
        }

        public static void ShowBatchInspectionDialog(
            List<SlideFigureMetrics> allMetrics,
            ExportOptions options,
            Action<int> navigateToSlide)
        {
            if (allMetrics == null)
                return;

            ExportOptions effectiveOptions = options ?? new ExportOptions();
            List<IDisposable> resources = new List<IDisposable>();

            using (Form dialog = CreateBaseDialog("全文尺寸批量检查", resources, out Font baseFont, out Font titleFont, out Font boldBodyFont, out Font subFont, out float dpi))
            {
                int clientWidth = S(740, dpi);
                int padX = S(24, dpi);
                int contentWidth = clientWidth - padX * 2;
                int accentHeight = Math.Max(4, S(4, dpi));

                AddTopAccentBar(dialog, clientWidth, accentHeight);

                Bitmap inspectIcon = FluentIconRenderer.CreateInspectRulerIcon();
                resources.Add(inspectIcon);

                int issueCount = 0;
                for (int i = 0; i < allMetrics.Count; i++)
                {
                    if (allMetrics[i].HasIssue)
                        issueCount++;
                }

                string subtitle = string.Format(
                    CultureInfo.InvariantCulture,
                    "共检查 {0} 页幻灯片：{1} 页通过，{2} 页存在排版或空白提示（双击行或点击“跳转到幻灯片”定位）",
                    allMetrics.Count,
                    allMetrics.Count - issueCount,
                    issueCount);

                int y = accentHeight + S(18, dpi);
                y = AddDialogHeader(
                    dialog,
                    inspectIcon,
                    S(30, dpi),
                    "全文尺寸与排版批量检查",
                    subtitle,
                    titleFont,
                    subFont,
                    padX,
                    y,
                    contentWidth,
                    dpi);

                y += S(10, dpi);

                CheckBox issuesOnlyCheck = new CheckBox
                {
                    Text = "仅显示存在问题的幻灯片",
                    Font = baseFont,
                    ForeColor = BodyColor,
                    AutoSize = true,
                    Checked = issueCount > 0,
                    Location = new Point(padX, y)
                };
                dialog.Controls.Add(issuesOnlyCheck);
                y = issuesOnlyCheck.Bottom + S(8, dpi);

                ListView listView = new ListView
                {
                    Location = new Point(padX, y),
                    Size = new Size(contentWidth, S(280, dpi)),
                    View = View.Details,
                    FullRowSelect = true,
                    GridLines = true,
                    MultiSelect = false,
                    Font = baseFont,
                    BorderStyle = BorderStyle.FixedSingle,
                    BackColor = Color.White
                };
                listView.Columns.Add("页码", S(62, dpi));
                listView.Columns.Add("物理尺寸 (mm)", S(130, dpi));
                listView.Columns.Add("最小字号", S(84, dpi));
                listView.Columns.Add("单栏等效字号", S(105, dpi));
                listView.Columns.Add("最小线宽", S(84, dpi));
                listView.Columns.Add("检查结果", S(220, dpi));

                Action populateList = () =>
                {
                    listView.BeginUpdate();
                    listView.Items.Clear();
                    bool filterIssues = issuesOnlyCheck.Checked;
                    foreach (SlideFigureMetrics m in allMetrics)
                    {
                        if (filterIssues && !m.HasIssue)
                            continue;

                        string sizeStr = string.Format(CultureInfo.InvariantCulture, "{0:0.0} × {1:0.0}", m.WidthMm, m.HeightMm);
                        string fontStr = m.MinFontSizePt.HasValue ? string.Format(CultureInfo.InvariantCulture, "{0:0.#} pt", m.MinFontSizePt.Value) : "-";
                        double? singleFont = m.GetScaledFontSizePt(89.0);
                        string singleStr = singleFont.HasValue ? string.Format(CultureInfo.InvariantCulture, "{0:0.0} pt", singleFont.Value) : "-";
                        string lineStr = m.MinLineWeightPt.HasValue ? string.Format(CultureInfo.InvariantCulture, "{0:0.##} pt", m.MinLineWeightPt.Value) : "-";

                        var item = new ListViewItem("第 " + m.SlideIndex + " 页");
                        item.SubItems.Add(sizeStr);
                        item.SubItems.Add(fontStr);
                        item.SubItems.Add(singleStr);
                        item.SubItems.Add(lineStr);
                        item.SubItems.Add(m.GetIssueSummary());
                        item.Tag = m.SlideIndex;
                        if (m.HasIssue)
                        {
                            item.BackColor = WarningFill;
                        }
                        listView.Items.Add(item);
                    }
                    listView.EndUpdate();
                };

                issuesOnlyCheck.CheckedChanged += (s, args) => populateList();
                populateList();

                Action jumpToSelected = () =>
                {
                    if (listView.SelectedItems.Count == 0 || navigateToSlide == null)
                        return;
                    int slideIdx = (int)listView.SelectedItems[0].Tag;
                    navigateToSlide(slideIdx);
                };

                listView.DoubleClick += (s, args) => jumpToSelected();
                dialog.Controls.Add(listView);
                y = listView.Bottom + S(16, dpi);

                Button jumpButton = CreateSecondaryButton("跳转到选中幻灯片", baseFont, dpi);
                jumpButton.Enabled = navigateToSlide != null;
                jumpButton.Click += (s, args) => jumpToSelected();

                Button closeButton = CreatePrimaryButton("关闭", baseFont, dpi);
                closeButton.DialogResult = DialogResult.OK;

                Panel actionBar = BuildActionBar(clientWidth, y, new Button[] { jumpButton, closeButton }, dpi);
                dialog.Controls.Add(actionBar);

                dialog.AcceptButton = closeButton;
                dialog.CancelButton = closeButton;
                dialog.ClientSize = new Size(clientWidth, actionBar.Bottom);

                ShowModal(dialog);
            }
        }

        public static DialogResult ShowExportPreviewDialog(ExportPreviewResult preview)
        {
            if (preview == null || preview.PreviewBitmap == null)
                return DialogResult.Cancel;

            List<IDisposable> resources = new List<IDisposable>();

            using (Form dialog = CreateBaseDialog("导出预览", resources, out Font baseFont, out Font titleFont, out Font boldBodyFont, out Font subFont, out float dpi))
            {
                int clientWidth = S(680, dpi);
                int padX = S(24, dpi);
                int contentWidth = clientWidth - padX * 2;
                int accentHeight = Math.Max(4, S(4, dpi));

                AddTopAccentBar(dialog, clientWidth, accentHeight);

                Bitmap icon = FluentIconRenderer.CreateExportIcon();
                resources.Add(icon);

                string scopeDesc = preview.IsSelectionOnly
                    ? string.Format(CultureInfo.InvariantCulture, "第 {0} 页选中图形", preview.SlideNumber)
                    : string.Format(CultureInfo.InvariantCulture, "第 {0} 页", preview.SlideNumber);

                int y = accentHeight + S(18, dpi);
                y = AddDialogHeader(
                    dialog,
                    icon,
                    S(30, dpi),
                    "导出效果与裁剪边界预览",
                    string.Format(CultureInfo.InvariantCulture, "预览目标：{0}  ·  虚线框表示检测到的内容边界，外框为最终含留白输出边界", scopeDesc),
                    titleFont,
                    subFont,
                    padX,
                    y,
                    contentWidth,
                    dpi);

                y += S(12, dpi);

                int canvasHeight = S(290, dpi);
                PreviewCanvasPanel canvas = new PreviewCanvasPanel(preview)
                {
                    Location = new Point(padX, y),
                    Size = new Size(contentWidth, canvasHeight)
                };
                dialog.Controls.Add(canvas);
                y = canvas.Bottom + S(12, dpi);

                var rows = new List<KeyValuePair<string, string>>();
                rows.Add(new KeyValuePair<string, string>("输出文件名", string.IsNullOrEmpty(preview.OutputFileName) ? "-" : preview.OutputFileName));
                rows.Add(new KeyValuePair<string, string>(
                    "预计输出尺寸",
                    preview.IsVectorFormat
                        ? string.Format(CultureInfo.InvariantCulture, "物理 {0:0.0} × {1:0.0} mm（真矢量；按 {2} DPI 折算 {3} × {4} px）",
                            preview.ExpectedWidthMm, preview.ExpectedHeightMm, preview.TargetDpi, preview.ExpectedPixelWidth, preview.ExpectedPixelHeight)
                        : string.Format(CultureInfo.InvariantCulture, "{0} × {1} px（{2} DPI · {3:0.0} × {4:0.0} mm）",
                            preview.ExpectedPixelWidth, preview.ExpectedPixelHeight, preview.TargetDpi, preview.ExpectedWidthMm, preview.ExpectedHeightMm)));

                int marginReferenceDpi = preview.IsVectorFormat
                    ? ExportOptions.VectorReferenceDpi
                    : Math.Max(1, preview.TargetDpi);
                string cropText = preview.CropWhiteSpace
                    ? string.Format(CultureInfo.InvariantCulture, "开启（每侧留白 {0} {1}）",
                        Ribbon1.FormatMarginEntry(preview.MarginPixels, marginReferenceDpi, preview.MarginUnit),
                        Ribbon1.MarginUnitLabel(preview.MarginUnit))
                    : "关闭（保留完整幻灯片画布）";
                rows.Add(new KeyValuePair<string, string>("裁剪与留白", cropText));

                string bgText = preview.TransparentBackground ? "透明背景 (PNG)" : "白色/幻灯片背景";
                string colorText = preview.Grayscale
                    ? (preview.Format == "JPG" || preview.Format == "JPEG" ? "灰度（RGB 编码）" : "8-bit 黑白灰度")
                    : "彩色";
                rows.Add(new KeyValuePair<string, string>("背景与色彩", bgText + "  ·  " + colorText));

                BorderedCardPanel infoCard = BuildKeyValueCard(rows, padX, y, contentWidth, S(120, dpi), baseFont, boldBodyFont, dpi);
                dialog.Controls.Add(infoCard);
                y = infoCard.Bottom + S(16, dpi);

                Button exportNowButton = CreatePrimaryButton("立即导出", baseFont, dpi);
                exportNowButton.DialogResult = DialogResult.OK;

                Button closeButton = CreateSecondaryButton("关闭", baseFont, dpi);
                closeButton.DialogResult = DialogResult.Cancel;

                Panel actionBar = BuildActionBar(clientWidth, y, new Button[] { closeButton, exportNowButton }, dpi);
                dialog.Controls.Add(actionBar);

                dialog.AcceptButton = exportNowButton;
                dialog.CancelButton = closeButton;
                dialog.ClientSize = new Size(clientWidth, actionBar.Bottom);

                ShowModal(dialog);
                return dialog.DialogResult;
            }
        }

        public static bool ShowNamingRulesDialog(ExportOptions options, string sampleDeckName)
        {
            if (options == null)
                return false;

            List<IDisposable> resources = new List<IDisposable>();
            bool saved = false;

            using (Form dialog = CreateBaseDialog("文件命名规则", resources, out Font baseFont, out Font titleFont, out Font boldBodyFont, out Font subFont, out float dpi))
            {
                int clientWidth = S(560, dpi);
                int padX = S(24, dpi);
                int contentWidth = clientWidth - padX * 2;
                int accentHeight = Math.Max(4, S(4, dpi));

                AddTopAccentBar(dialog, clientWidth, accentHeight);

                Bitmap icon = FluentIconRenderer.CreateNamingIcon();
                resources.Add(icon);

                int y = accentHeight + S(18, dpi);
                y = AddDialogHeader(
                    dialog,
                    icon,
                    S(28, dpi),
                    "文件命名规则与覆盖策略",
                    "支持占位符模板、页码补零及同名文件冲突处理",
                    titleFont,
                    subFont,
                    padX,
                    y,
                    contentWidth,
                    dpi);

                y += S(14, dpi);

                int labelWidth = S(120, dpi);
                int inputWidth = contentWidth - labelWidth - S(10, dpi);

                Label presetLabel = new Label
                {
                    Text = "预设模板",
                    Font = boldBodyFont,
                    ForeColor = BodyColor,
                    Location = new Point(padX, y + S(4, dpi)),
                    Size = new Size(labelWidth, S(22, dpi))
                };
                ComboBox presetCombo = new ComboBox
                {
                    Font = baseFont,
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Location = new Point(padX + labelWidth + S(10, dpi), y),
                    Size = new Size(inputWidth, S(26, dpi))
                };
                presetCombo.Items.Add("默认：{文稿名}_Slide{页码}");
                presetCombo.Items.Add("{文稿名}_{页码}_{格式}");
                presetCombo.Items.Add("Figure_{页码}");
                presetCombo.Items.Add("Scheme_{页码}");
                presetCombo.Items.Add("Graphical_Abstract");
                presetCombo.Items.Add("自定义模板...");

                dialog.Controls.Add(presetLabel);
                dialog.Controls.Add(presetCombo);
                y = presetCombo.Bottom + S(10, dpi);

                Label templateLabel = new Label
                {
                    Text = "命名模板",
                    Font = boldBodyFont,
                    ForeColor = BodyColor,
                    Location = new Point(padX, y + S(4, dpi)),
                    Size = new Size(labelWidth, S(22, dpi))
                };
                TextBox templateBox = new TextBox
                {
                    Font = baseFont,
                    Text = string.IsNullOrWhiteSpace(options.FileNameTemplate) ? ExportOptions.DefaultFileNameTemplate : options.FileNameTemplate,
                    Location = new Point(padX + labelWidth + S(10, dpi), y),
                    Size = new Size(inputWidth, S(26, dpi))
                };
                dialog.Controls.Add(templateLabel);
                dialog.Controls.Add(templateBox);
                y = templateBox.Bottom + S(6, dpi);

                FluentTextBlock tokenHint = CreateTextBlock(
                    "可用占位符：{文稿名}  {页码}  {序号}  {格式}  {DPI}  {日期}  {时间}  {时间戳}",
                    subFont,
                    SecondaryTextColor,
                    padX + labelWidth + S(10, dpi),
                    y,
                    inputWidth,
                    dpi);
                dialog.Controls.Add(tokenHint);
                y = tokenHint.Bottom + S(10, dpi);

                Label padLabel = new Label
                {
                    Text = "页码/序号补零",
                    Font = boldBodyFont,
                    ForeColor = BodyColor,
                    Location = new Point(padX, y + S(4, dpi)),
                    Size = new Size(labelWidth, S(22, dpi))
                };
                ComboBox padCombo = new ComboBox
                {
                    Font = baseFont,
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Location = new Point(padX + labelWidth + S(10, dpi), y),
                    Size = new Size(inputWidth, S(26, dpi))
                };
                padCombo.Items.Add("不补零 (1, 2, 12)");
                padCombo.Items.Add("2 位补零 (01, 02, 12)");
                padCombo.Items.Add("3 位补零 (001, 002, 012)");
                padCombo.Items.Add("4 位补零 (0001, 0002, 0012)");
                padCombo.SelectedIndex = Math.Max(0, Math.Min(3, options.PageNumberPadding - 1));
                dialog.Controls.Add(padLabel);
                dialog.Controls.Add(padCombo);
                y = padCombo.Bottom + S(10, dpi);

                Label policyLabel = new Label
                {
                    Text = "同名文件策略",
                    Font = boldBodyFont,
                    ForeColor = BodyColor,
                    Location = new Point(padX, y + S(4, dpi)),
                    Size = new Size(labelWidth, S(22, dpi))
                };
                ComboBox policyCombo = new ComboBox
                {
                    Font = baseFont,
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Location = new Point(padX + labelWidth + S(10, dpi), y),
                    Size = new Size(inputWidth, S(26, dpi))
                };
                policyCombo.Items.Add("直接覆盖已有文件（默认）");
                policyCombo.Items.Add("自动递增编号避免覆盖 (_1, _2)");
                policyCombo.Items.Add("跳过已存在的同名文件");
                policyCombo.SelectedIndex = Math.Max(0, Math.Min(2, (int)options.OverwritePolicy));
                dialog.Controls.Add(policyLabel);
                dialog.Controls.Add(policyCombo);
                y = policyCombo.Bottom + S(14, dpi);

                BorderedCardPanel previewCard = new BorderedCardPanel
                {
                    Location = new Point(padX, y),
                    Size = new Size(contentWidth, S(58, dpi)),
                    BackColor = SurfaceSubtle,
                    LeftAccentColor = OfficeBlue,
                    LeftAccentWidth = Math.Max(3, S(3, dpi))
                };
                Label previewLabel = new Label
                {
                    Font = baseFont,
                    ForeColor = BodyColor,
                    Location = new Point(S(14, dpi), S(8, dpi)),
                    Size = new Size(contentWidth - S(24, dpi), S(42, dpi)),
                    AutoEllipsis = true
                };
                previewCard.Controls.Add(previewLabel);
                dialog.Controls.Add(previewCard);
                y = previewCard.Bottom + S(16, dpi);

                string deckName = string.IsNullOrWhiteSpace(sampleDeckName) ? "Manuscript.pptx" : sampleDeckName;
                Action updateLivePreview = () =>
                {
                    ExportOptions temp = options.Clone();
                    temp.FileNameTemplate = templateBox.Text;
                    temp.PageNumberPadding = padCombo.SelectedIndex + 1;
                    string dotExt = "." + (string.IsNullOrWhiteSpace(temp.Format) ? "pdf" : temp.Format);
                    string ex1 = FileNameTemplateService.BuildFileName(temp, deckName, 1, 1, dotExt, "20261130120000000");
                    string ex12 = FileNameTemplateService.BuildFileName(temp, deckName, 12, 2, dotExt, "20261130120000000");
                    previewLabel.Text = "示例输出（第 1 页 / 第 12 页）：\n" + ex1 + "    |    " + ex12;
                };

                // Match initial preset selection
                string cur = templateBox.Text.Trim();
                int matchedPreset = 5;
                for (int i = 0; i < FileNameTemplateService.PresetTemplates.Length; i++)
                {
                    if (string.Equals(cur, FileNameTemplateService.PresetTemplates[i], StringComparison.Ordinal))
                    {
                        matchedPreset = i;
                        break;
                    }
                }
                presetCombo.SelectedIndex = matchedPreset;

                bool suppressPresetSync = false;
                presetCombo.SelectedIndexChanged += (s, args) =>
                {
                    if (suppressPresetSync)
                        return;
                    int idx = presetCombo.SelectedIndex;
                    if (idx >= 0 && idx < FileNameTemplateService.PresetTemplates.Length)
                    {
                        templateBox.Text = FileNameTemplateService.PresetTemplates[idx];
                    }
                };
                templateBox.TextChanged += (s, args) =>
                {
                    suppressPresetSync = true;
                    try
                    {
                        string t = templateBox.Text.Trim();
                        int match = 5;
                        for (int i = 0; i < FileNameTemplateService.PresetTemplates.Length; i++)
                        {
                            if (string.Equals(t, FileNameTemplateService.PresetTemplates[i], StringComparison.Ordinal))
                            {
                                match = i;
                                break;
                            }
                        }
                        presetCombo.SelectedIndex = match;
                    }
                    finally
                    {
                        suppressPresetSync = false;
                    }
                    updateLivePreview();
                };
                padCombo.SelectedIndexChanged += (s, args) => updateLivePreview();
                updateLivePreview();

                Button okButton = CreatePrimaryButton("保存规则", baseFont, dpi);
                okButton.Click += (s, args) =>
                {
                    options.FileNameTemplate = string.IsNullOrWhiteSpace(templateBox.Text)
                        ? ExportOptions.DefaultFileNameTemplate
                        : templateBox.Text.Trim();
                    options.PageNumberPadding = padCombo.SelectedIndex + 1;
                    options.OverwritePolicy = (FileOverwritePolicy)Math.Max(0, Math.Min(2, policyCombo.SelectedIndex));
                    saved = true;
                    dialog.DialogResult = DialogResult.OK;
                    dialog.Close();
                };

                Button cancelButton = CreateSecondaryButton("取消", baseFont, dpi);
                cancelButton.DialogResult = DialogResult.Cancel;

                Panel actionBar = BuildActionBar(clientWidth, y, new Button[] { cancelButton, okButton }, dpi);
                dialog.Controls.Add(actionBar);

                dialog.AcceptButton = okButton;
                dialog.CancelButton = cancelButton;
                dialog.ClientSize = new Size(clientWidth, actionBar.Bottom);

                ShowModal(dialog);
            }

            return saved;
        }

        public static void ShowExportReportDialog(ExportReport report)
        {
            if (report == null)
                return;

            List<IDisposable> resources = new List<IDisposable>();

            using (Form dialog = CreateBaseDialog("导出报告", resources, out Font baseFont, out Font titleFont, out Font boldBodyFont, out Font subFont, out float dpi))
            {
                int clientWidth = S(720, dpi);
                int padX = S(24, dpi);
                int contentWidth = clientWidth - padX * 2;
                int accentHeight = Math.Max(4, S(4, dpi));

                AddTopAccentBar(dialog, clientWidth, accentHeight);

                Bitmap icon = FluentIconRenderer.CreateReportIcon();
                resources.Add(icon);

                string subtitle = string.Format(
                    CultureInfo.InvariantCulture,
                    "格式：{0}  ·  导出时间：{1:yyyy-MM-dd HH:mm:ss}  ·  共 {2} 项记录",
                    (report.Format ?? string.Empty).ToUpperInvariant(),
                    report.CreatedAt,
                    report.Records.Count);

                int y = accentHeight + S(18, dpi);
                y = AddDialogHeader(
                    dialog,
                    icon,
                    S(28, dpi),
                    "逐页导出状态报告",
                    subtitle,
                    titleFont,
                    subFont,
                    padX,
                    y,
                    contentWidth,
                    dpi);

                y += S(10, dpi);

                if (report.HasUncroppedVector)
                {
                    BorderedCardPanel warn = BuildWarningBanner(
                        "部分页面未能裁切，已保留 PowerPoint 原生矢量，没有改成位图。",
                        padX,
                        y,
                        contentWidth,
                        baseFont,
                        dpi);
                    dialog.Controls.Add(warn);
                    y = warn.Bottom + S(10, dpi);
                }

                ListView listView = new ListView
                {
                    Location = new Point(padX, y),
                    Size = new Size(contentWidth, S(250, dpi)),
                    View = View.Details,
                    FullRowSelect = true,
                    GridLines = true,
                    Font = baseFont,
                    BorderStyle = BorderStyle.FixedSingle,
                    BackColor = Color.White
                };
                listView.Columns.Add("页码", S(62, dpi));
                listView.Columns.Add("输出模式", S(160, dpi));
                listView.Columns.Add("输出文件", S(220, dpi));
                listView.Columns.Add("说明", S(220, dpi));

                foreach (ExportPageRecord rec in report.Records)
                {
                    string fileName = string.IsNullOrEmpty(rec.OutputPath) ? "-" : System.IO.Path.GetFileName(rec.OutputPath);
                    var item = new ListViewItem("第 " + rec.SlideNumber + " 页");
                    item.SubItems.Add(rec.ModeDescription ?? rec.Status.ToString());
                    item.SubItems.Add(fileName);
                    item.SubItems.Add(rec.Detail ?? string.Empty);
                    if (rec.Status == ExportPageStatus.SuccessVectorUncropped || rec.Status == ExportPageStatus.Failed)
                    {
                        item.BackColor = WarningFill;
                    }
                    listView.Items.Add(item);
                }

                dialog.Controls.Add(listView);
                y = listView.Bottom + S(16, dpi);

                Button saveReportBtn = CreateSecondaryButton("保存文本报告", baseFont, dpi);
                saveReportBtn.Click += (s, args) =>
                {
                    try
                    {
                        string path = !string.IsNullOrEmpty(report.ReportFilePath) && System.IO.File.Exists(report.ReportFilePath)
                            ? report.ReportFilePath
                            : report.SaveToFolder(report.OutputFolder);
                        if (!string.IsNullOrEmpty(path))
                        {
                            OutputFileService.OpenFolderAndSelectFile(path);
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("保存报告失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                };

                Button closeButton = CreatePrimaryButton("关闭", baseFont, dpi);
                closeButton.DialogResult = DialogResult.OK;

                Panel actionBar = BuildActionBar(clientWidth, y, new Button[] { saveReportBtn, closeButton }, dpi);
                dialog.Controls.Add(actionBar);

                dialog.AcceptButton = closeButton;
                dialog.CancelButton = closeButton;
                dialog.ClientSize = new Size(clientWidth, actionBar.Bottom);

                ShowModal(dialog);
            }
        }

        /// <summary>
        /// Displays the clean 4-section Office Fluent usage guide dialog.
        /// </summary>
        public static void ShowGuideDialog()
        {
            List<IDisposable> resources = new List<IDisposable>();

            using (Form dialog = CreateBaseDialog("使用说明", resources, out Font baseFont, out Font titleFont, out Font boldBodyFont, out Font subFont, out float dpi))
            {
                int clientWidth = S(548, dpi);
                int padX = S(24, dpi);
                int contentWidth = clientWidth - padX * 2;
                int accentHeight = Math.Max(4, S(4, dpi));

                AddTopAccentBar(dialog, clientWidth, accentHeight);

                Bitmap guideIcon = FluentIconRenderer.CreateGuideIcon();
                resources.Add(guideIcon);

                int y = accentHeight + S(18, dpi);
                y = AddDialogHeader(
                    dialog,
                    guideIcon,
                    S(28, dpi),
                    "使用说明与科研制图导出指南",
                    "快速了解真矢量无损导出、高清位图压缩、局部图形裁切与页码语法",
                    titleFont,
                    subFont,
                    padX,
                    y,
                    contentWidth,
                    dpi);

                y += S(14, dpi);

                GuideSection[] sections = new GuideSection[]
                {
                    new GuideSection(
                        "1. 真矢量导出（PDF / SVG / EMF / EPS）",
                        "完整保留可无限缩放的几何线条与可检索文字，无需设置 DPI。PDF 支持按页拆分为独立单页文件或合并输出；SVG、EMF、EPS 可直接用于 Illustrator、Visio 或 LaTeX 论文排版。",
                        AccentRed),
                    new GuideSection(
                        "2. 高清位图与黑白灰度（TIF LZW / PNG / DPI）",
                        "位图支持 150、300、600 DPI，以及不超过 8192 像素的更高精度。TIF 自动启用 LZW 无损压缩；PNG 可使用透明背景；JPG 与 BMP 同样可导出。勾选「转为灰度」生成灰度图（JPG 为 24 位灰度，TIF 与 PNG 为 8 位）。勾选「追加时间戳」可避免覆盖同名旧图。",
                        OfficeBlue),
                    new GuideSection(
                        "3. 仅导出选中图形与白边裁剪",
                        "在「对象」选择「仅选中图形」可只导出当前框选的局部子图，并暂时隐藏同页其余图形与母版图形。在「裁剪」选择「自动裁白边」可紧贴内容边界裁切。留白单位支持 px、mm、in、pt；矢量按 96 px/英寸换算，EMF 按可见图形紧裁且不追加留白。",
                        EmeraldGreen),
                    new GuideSection(
                        "4. 页码、目录与排版预检",
                        "页码框输入 0 / all / 1-3,5。未点「选择目录」时，点「立即导出」会自动写入文稿旁 ExportedFigures，状态栏提示结果，尽量不弹窗打断。投稿前可点「尺寸检查」评估单栏 (89 mm) / 双栏 (180 mm) 等效字号。",
                        FolderGold)
                };

                for (int i = 0; i < sections.Length; i++)
                {
                    BorderedCardPanel sectionCard = BuildGuideSectionCard(
                        sections[i],
                        padX,
                        y,
                        contentWidth,
                        boldBodyFont,
                        baseFont,
                        dpi);
                    dialog.Controls.Add(sectionCard);
                    y = sectionCard.Bottom;
                    if (i < sections.Length - 1)
                        y += S(9, dpi);
                }

                y += S(18, dpi);

                Button closeButton = CreatePrimaryButton("关闭", baseFont, dpi);
                closeButton.DialogResult = DialogResult.OK;
                Panel actionBar = BuildActionBar(clientWidth, y, new Button[] { closeButton }, dpi);
                dialog.Controls.Add(actionBar);

                dialog.AcceptButton = closeButton;
                dialog.CancelButton = closeButton;
                dialog.ClientSize = new Size(clientWidth, actionBar.Bottom);

                ShowModal(dialog);
            }
        }

        /// <summary>
        /// Displays the clean Office Fluent About dialog with plugin metadata and developer homepage button.
        /// </summary>
        public static void ShowAboutDialog()
        {
            List<IDisposable> resources = new List<IDisposable>();

            using (Form dialog = CreateBaseDialog("关于", resources, out Font baseFont, out Font titleFont, out Font boldBodyFont, out Font subFont, out float dpi))
            {
                int clientWidth = S(492, dpi);
                int padX = S(24, dpi);
                int contentWidth = clientWidth - padX * 2;
                int accentHeight = Math.Max(4, S(4, dpi));

                AddTopAccentBar(dialog, clientWidth, accentHeight);

                Bitmap brandIcon = FluentIconRenderer.CreateExportIcon();
                resources.Add(brandIcon);

                int y = accentHeight + S(20, dpi);
                y = AddDialogHeader(
                    dialog,
                    brandIcon,
                    S(40, dpi),
                    "PPT 科研图件导出插件",
                    "面向学术期刊投稿的真矢量与高分辨率位图一键导出工具",
                    titleFont,
                    subFont,
                    padX,
                    y,
                    contentWidth,
                    dpi);

                y += S(16, dpi);

                var aboutRows = new List<KeyValuePair<string, string>>
                {
                    new KeyValuePair<string, string>("当前版本", "v8.2.1"),
                    new KeyValuePair<string, string>("开发者", "Sekking (ResearchFlow Lab)"),
                    new KeyValuePair<string, string>("联系邮箱", "shikun.creative@gmail.com"),
                    new KeyValuePair<string, string>("支持格式", "PDF / SVG / EMF / EPS 真矢量 · TIF / PNG / JPG / BMP 高清位图")
                };

                BorderedCardPanel infoCard = BuildKeyValueCard(
                    aboutRows,
                    padX,
                    y,
                    contentWidth,
                    S(112, dpi),
                    baseFont,
                    boldBodyFont,
                    dpi);
                dialog.Controls.Add(infoCard);
                y = infoCard.Bottom + S(20, dpi);

                Button visitButton = CreatePrimaryButton("访问开发者主页", baseFont, dpi);
                visitButton.Click += delegate
                {
                    try
                    {
                        ProcessStartInfo psi = new ProcessStartInfo(DeveloperHomePageUrl)
                        {
                            UseShellExecute = true
                        };
                        Process.Start(psi);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(
                            dialog,
                            "打开开发者主页失败：" + ex.Message,
                            "提示",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                    }
                };

                Button closeButton = CreateSecondaryButton("关闭", baseFont, dpi);
                closeButton.DialogResult = DialogResult.Cancel;

                Panel actionBar = BuildActionBar(clientWidth, y, new Button[] { visitButton, closeButton }, dpi);
                dialog.Controls.Add(actionBar);

                dialog.AcceptButton = closeButton;
                dialog.CancelButton = closeButton;
                dialog.ClientSize = new Size(clientWidth, actionBar.Bottom);

                ShowModal(dialog);
            }
        }

        /// <summary>
        /// Compact Fluent notice used instead of WinForms MessageBox for OK-only alerts.
        /// </summary>
        public static void ShowNotice(string caption, string message, MessageBoxIcon icon)
        {
            List<IDisposable> resources = new List<IDisposable>();

            using (Form dialog = CreateBaseDialog(
                string.IsNullOrWhiteSpace(caption) ? "提示" : caption,
                resources,
                out Font baseFont,
                out Font titleFont,
                out Font boldBodyFont,
                out Font subFont,
                out float dpi))
            {
                int clientWidth = S(460, dpi);
                int padX = S(24, dpi);
                int contentWidth = clientWidth - padX * 2;
                int accentHeight = Math.Max(4, S(4, dpi));

                AddTopAccentBar(dialog, clientWidth, accentHeight);

                Bitmap noticeIcon;
                string title;
                if (icon == MessageBoxIcon.Error)
                {
                    noticeIcon = FluentIconRenderer.CreateAboutIcon();
                    title = string.IsNullOrWhiteSpace(caption) ? "出错了" : caption;
                }
                else if (icon == MessageBoxIcon.Warning)
                {
                    noticeIcon = FluentIconRenderer.CreateInspectRulerIcon();
                    title = string.IsNullOrWhiteSpace(caption) ? "请注意" : caption;
                }
                else
                {
                    noticeIcon = FluentIconRenderer.CreateExportIcon();
                    title = string.IsNullOrWhiteSpace(caption) ? "提示" : caption;
                }
                resources.Add(noticeIcon);

                int y = accentHeight + S(18, dpi);
                y = AddDialogHeader(
                    dialog,
                    noticeIcon,
                    S(28, dpi),
                    title,
                    null,
                    titleFont,
                    subFont,
                    padX,
                    y,
                    contentWidth,
                    dpi);

                y += S(12, dpi);

                FluentTextBlock body = CreateTextBlock(
                    message ?? string.Empty,
                    baseFont,
                    BodyColor,
                    padX,
                    y,
                    contentWidth,
                    dpi);
                dialog.Controls.Add(body);
                y = body.Bottom + S(18, dpi);

                Button okButton = CreatePrimaryButton("确定", baseFont, dpi);
                okButton.DialogResult = DialogResult.OK;
                Panel actionBar = BuildActionBar(clientWidth, y, new Button[] { okButton }, dpi);
                dialog.Controls.Add(actionBar);

                dialog.AcceptButton = okButton;
                dialog.CancelButton = okButton;
                dialog.ClientSize = new Size(clientWidth, actionBar.Bottom);

                ShowModal(dialog);
            }
        }

        #region Dialog Construction Helpers

        private static Form CreateBaseDialog(
            string windowTitle,
            List<IDisposable> resources,
            out Font baseFont,
            out Font titleFont,
            out Font boldBodyFont,
            out Font subFont,
            out float dpiScale)
        {
            baseFont = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            titleFont = new Font("Microsoft YaHei UI", 11.5F, FontStyle.Bold, GraphicsUnit.Point);
            boldBodyFont = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold, GraphicsUnit.Point);
            subFont = new Font("Microsoft YaHei UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point);

            resources.Add(baseFont);
            resources.Add(titleFont);
            resources.Add(boldBodyFont);
            resources.Add(subFont);

            Form form = new Form();
            form.AutoScaleMode = AutoScaleMode.None;
            form.Text = windowTitle;
            form.BackColor = Color.White;
            form.Font = baseFont;
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.StartPosition = FormStartPosition.CenterScreen;
            form.TopMost = true;
            form.MaximizeBox = false;
            form.MinimizeBox = false;
            form.ShowIcon = false;

            using (Graphics g = form.CreateGraphics())
            {
                dpiScale = g.DpiX > 0f ? (g.DpiX / 96f) : 1.0f;
            }

            form.Disposed += delegate
            {
                for (int i = 0; i < resources.Count; i++)
                {
                    try
                    {
                        if (resources[i] != null)
                            resources[i].Dispose();
                    }
                    catch
                    {
                    }
                }
                resources.Clear();
            };

            return form;
        }

        private static void AddTopAccentBar(Form dialog, int width, int height)
        {
            Panel accent = new Panel
            {
                Location = new Point(0, 0),
                Size = new Size(width, height),
                BackColor = AccentRed,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            dialog.Controls.Add(accent);
        }

        private static int AddDialogHeader(
            Form dialog,
            Bitmap iconBitmap,
            int iconSize,
            string title,
            string subtitle,
            Font titleFont,
            Font subtitleFont,
            int x,
            int y,
            int totalWidth,
            float dpi)
        {
            CrispIconBox iconBox = new CrispIconBox(iconBitmap)
            {
                Location = new Point(x, y + S(2, dpi)),
                Size = new Size(iconSize, iconSize)
            };
            dialog.Controls.Add(iconBox);

            int textX = x + iconSize + S(12, dpi);
            int textWidth = Math.Max(S(100, dpi), totalWidth - iconSize - S(12, dpi));

            FluentTextBlock titleBlock = CreateTextBlock(title, titleFont, TitleColor, textX, y, textWidth, dpi);
            dialog.Controls.Add(titleBlock);

            int nextY = titleBlock.Bottom;
            if (!string.IsNullOrEmpty(subtitle))
            {
                nextY += S(3, dpi);
                FluentTextBlock subBlock = CreateTextBlock(subtitle, subtitleFont, SecondaryTextColor, textX, nextY, textWidth, dpi);
                dialog.Controls.Add(subBlock);
                nextY = subBlock.Bottom;
            }

            return Math.Max(iconBox.Bottom, nextY);
        }

        private static BorderedCardPanel BuildKeyValueCard(
            IList<KeyValuePair<string, string>> rows,
            int x,
            int y,
            int width,
            int keyColWidth,
            Font regularFont,
            Font boldFont,
            float dpi)
        {
            int padX = S(14, dpi);
            int padY = S(10, dpi);
            int colGap = S(12, dpi);
            int valX = padX + keyColWidth + colGap;
            int valWidth = Math.Max(S(80, dpi), width - valX - padX);

            BorderedCardPanel card = new BorderedCardPanel
            {
                Location = new Point(x, y),
                BackColor = SurfaceSubtle,
                BorderColor = BorderSubtle
            };

            int curY = padY;
            for (int i = 0; i < rows.Count; i++)
            {
                KeyValuePair<string, string> row = rows[i];

                FluentTextBlock keyBlock = CreateTextBlock(row.Key, regularFont, SecondaryTextColor, padX, curY, keyColWidth, dpi);
                Font valueFont = (i == 1) ? boldFont : regularFont;
                Color valueColor = (i == 1) ? TitleColor : BodyColor;
                FluentTextBlock valBlock = CreateTextBlock(row.Value, valueFont, valueColor, valX, curY, valWidth, dpi);

                card.Controls.Add(keyBlock);
                card.Controls.Add(valBlock);

                int rowBottom = Math.Max(keyBlock.Bottom, valBlock.Bottom);
                if (i < rows.Count - 1)
                {
                    int dividerY = rowBottom + S(8, dpi);
                    card.DividerOffsets.Add(dividerY);
                    curY = dividerY + S(8, dpi);
                }
                else
                {
                    curY = rowBottom + padY;
                }
            }

            card.Size = new Size(width, curY);
            return card;
        }

        private static BorderedCardPanel BuildWarningBanner(
            string message,
            int x,
            int y,
            int width,
            Font font,
            float dpi)
        {
            int leftStripe = Math.Max(3, S(4, dpi));
            int padLeft = leftStripe + S(12, dpi);
            int padRight = S(12, dpi);
            int padY = S(10, dpi);
            int textWidth = Math.Max(S(80, dpi), width - padLeft - padRight);

            BorderedCardPanel banner = new BorderedCardPanel
            {
                Location = new Point(x, y),
                BackColor = WarningFill,
                BorderColor = WarningBorder,
                LeftAccentColor = FolderGold,
                LeftAccentWidth = leftStripe
            };

            FluentTextBlock block = CreateTextBlock(message, font, BodyColor, padLeft, padY, textWidth, dpi);
            banner.Controls.Add(block);
            banner.Size = new Size(width, block.Bottom + padY);
            return banner;
        }

        private static BorderedCardPanel BuildGuideSectionCard(
            GuideSection section,
            int x,
            int y,
            int width,
            Font headingFont,
            Font bodyFont,
            float dpi)
        {
            int leftStripe = Math.Max(3, S(3, dpi));
            int padLeft = leftStripe + S(13, dpi);
            int padRight = S(14, dpi);
            int padY = S(10, dpi);
            int textWidth = Math.Max(S(100, dpi), width - padLeft - padRight);

            BorderedCardPanel card = new BorderedCardPanel
            {
                Location = new Point(x, y),
                BackColor = SurfaceSubtle,
                BorderColor = BorderSubtle,
                LeftAccentColor = section.AccentColor,
                LeftAccentWidth = leftStripe
            };

            FluentTextBlock titleBlock = CreateTextBlock(section.Title, headingFont, TitleColor, padLeft, padY, textWidth, dpi);
            card.Controls.Add(titleBlock);

            int bodyY = titleBlock.Bottom + S(4, dpi);
            FluentTextBlock bodyBlock = CreateTextBlock(section.Description, bodyFont, BodyColor, padLeft, bodyY, textWidth, dpi);
            card.Controls.Add(bodyBlock);

            card.Size = new Size(width, bodyBlock.Bottom + padY);
            return card;
        }

        private static Panel BuildActionBar(int clientWidth, int topY, IList<Button> buttons, float dpi)
        {
            int barHeight = S(54, dpi);
            int padRight = S(24, dpi);
            int btnGap = S(10, dpi);

            TopBorderPanel bar = new TopBorderPanel(BorderSubtle)
            {
                Location = new Point(0, topY),
                Size = new Size(clientWidth, barHeight),
                BackColor = SurfaceSubtle
            };

            int rightCursor = clientWidth - padRight;
            for (int i = buttons.Count - 1; i >= 0; i--)
            {
                Button btn = buttons[i];
                int btnY = (barHeight - btn.Height) / 2;
                btn.Location = new Point(rightCursor - btn.Width, btnY);
                bar.Controls.Add(btn);
                rightCursor -= (btn.Width + btnGap);
            }

            return bar;
        }

        private static Button CreatePrimaryButton(string text, Font font, float dpi)
        {
            Size textSize = TextRenderer.MeasureText(text, font);
            int width = Math.Max(S(88, dpi), textSize.Width + S(32, dpi));
            int height = Math.Max(S(32, dpi), textSize.Height + S(12, dpi));

            Button btn = new Button
            {
                Text = text,
                Font = font,
                Size = new Size(width, height),
                FlatStyle = FlatStyle.Flat,
                BackColor = AccentRed,
                ForeColor = Color.White,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = AccentRedHover;
            btn.FlatAppearance.MouseDownBackColor = AccentRedPressed;
            return btn;
        }

        private static Button CreateSecondaryButton(string text, Font font, float dpi)
        {
            Size textSize = TextRenderer.MeasureText(text, font);
            int width = Math.Max(S(88, dpi), textSize.Width + S(32, dpi));
            int height = Math.Max(S(32, dpi), textSize.Height + S(12, dpi));

            Button btn = new Button
            {
                Text = text,
                Font = font,
                Size = new Size(width, height),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = BodyColor,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false
            };
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.BorderColor = ButtonBorderColor;
            btn.FlatAppearance.MouseOverBackColor = ButtonHoverSubtle;
            btn.FlatAppearance.MouseDownBackColor = ButtonDownSubtle;
            return btn;
        }

        private static FluentTextBlock CreateTextBlock(
            string text,
            Font font,
            Color color,
            int x,
            int y,
            int maxWidth,
            float dpi)
        {
            FluentTextBlock block = new FluentTextBlock(text, font, color, maxWidth, S(2, dpi));
            block.Location = new Point(x, y);
            return block;
        }

        private static void ShowModal(Form dialog)
        {
            try
            {
                IntPtr mainHandle = Process.GetCurrentProcess().MainWindowHandle;
                if (mainHandle != IntPtr.Zero)
                {
                    dialog.ShowDialog(new Win32WindowOwner(mainHandle));
                    return;
                }
            }
            catch
            {
            }

            dialog.ShowDialog();
        }

        private static int S(int logicalPixels, float dpiScale)
        {
            return (int)Math.Round(logicalPixels * dpiScale);
        }

        #endregion

        #region Custom Fluent Controls

        private struct GuideSection
        {
            public readonly string Title;
            public readonly string Description;
            public readonly Color AccentColor;

            public GuideSection(string title, string description, Color accentColor)
            {
                Title = title;
                Description = description;
                AccentColor = accentColor;
            }
        }

        private sealed class Win32WindowOwner : IWin32Window
        {
            private readonly IntPtr handle;

            public Win32WindowOwner(IntPtr windowHandle)
            {
                handle = windowHandle;
            }

            public IntPtr Handle
            {
                get { return handle; }
            }
        }

        private sealed class CrispIconBox : Control
        {
            private readonly Bitmap bitmap;

            public CrispIconBox(Bitmap iconBitmap)
            {
                bitmap = iconBitmap;
                SetStyle(
                    ControlStyles.UserPaint |
                    ControlStyles.AllPaintingInWmPaint |
                    ControlStyles.OptimizedDoubleBuffer |
                    ControlStyles.SupportsTransparentBackColor,
                    true);
                BackColor = Color.Transparent;
                TabStop = false;
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                if (bitmap == null)
                    return;

                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                e.Graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                e.Graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                e.Graphics.DrawImage(bitmap, new Rectangle(0, 0, Width, Height));
            }
        }

        private sealed class FluentTextBlock : Control
        {
            private const TextFormatFlags RenderFlags =
                TextFormatFlags.WordBreak |
                TextFormatFlags.Left |
                TextFormatFlags.Top |
                TextFormatFlags.NoPadding |
                TextFormatFlags.TextBoxControl;

            public FluentTextBlock(string text, Font font, Color foreColor, int width, int extraBottomPx)
            {
                SetStyle(
                    ControlStyles.UserPaint |
                    ControlStyles.AllPaintingInWmPaint |
                    ControlStyles.OptimizedDoubleBuffer |
                    ControlStyles.SupportsTransparentBackColor |
                    ControlStyles.ResizeRedraw,
                    true);
                BackColor = Color.Transparent;
                TabStop = false;
                Text = text ?? string.Empty;
                Font = font;
                ForeColor = foreColor;

                Size measured = TextRenderer.MeasureText(
                    Text,
                    Font,
                    new Size(Math.Max(10, width), int.MaxValue),
                    RenderFlags);
                Size = new Size(width, Math.Max(measured.Height + extraBottomPx, 16));
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                TextRenderer.DrawText(e.Graphics, Text, Font, ClientRectangle, ForeColor, RenderFlags);
            }
        }

        private sealed class BorderedCardPanel : Panel
        {
            public Color BorderColor { get; set; }
            public Color LeftAccentColor { get; set; }
            public int LeftAccentWidth { get; set; }
            public List<int> DividerOffsets { get; private set; }

            public BorderedCardPanel()
            {
                DividerOffsets = new List<int>();
                BorderColor = BorderSubtle;
                LeftAccentColor = Color.Empty;
                LeftAccentWidth = 0;
                SetStyle(
                    ControlStyles.UserPaint |
                    ControlStyles.AllPaintingInWmPaint |
                    ControlStyles.OptimizedDoubleBuffer |
                    ControlStyles.ResizeRedraw,
                    true);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);

                if (DividerOffsets.Count > 0)
                {
                    using (Pen divPen = new Pen(RowDividerColor, 1f))
                    {
                        int x1 = Math.Max(1, LeftAccentWidth + 12);
                        int x2 = Math.Max(x1, Width - 13);
                        for (int i = 0; i < DividerOffsets.Count; i++)
                        {
                            int dy = DividerOffsets[i];
                            e.Graphics.DrawLine(divPen, x1, dy, x2, dy);
                        }
                    }
                }

                if (LeftAccentWidth > 0 && LeftAccentColor != Color.Empty)
                {
                    using (SolidBrush accentBrush = new SolidBrush(LeftAccentColor))
                    {
                        e.Graphics.FillRectangle(accentBrush, 0, 0, LeftAccentWidth, Height);
                    }
                }

                if (Width > 1 && Height > 1)
                {
                    using (Pen borderPen = new Pen(BorderColor, 1f))
                    {
                        e.Graphics.DrawRectangle(borderPen, 0, 0, Width - 1, Height - 1);
                    }
                }
            }
        }

        private sealed class PreviewCanvasPanel : Panel
        {
            private readonly ExportPreviewResult preview;

            public PreviewCanvasPanel(ExportPreviewResult previewResult)
            {
                preview = previewResult;
                SetStyle(
                    ControlStyles.UserPaint |
                    ControlStyles.AllPaintingInWmPaint |
                    ControlStyles.OptimizedDoubleBuffer |
                    ControlStyles.ResizeRedraw,
                    true);
                BackColor = Color.FromArgb(245, 244, 243);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;

                using (Pen borderPen = new Pen(BorderSubtle, 1f))
                {
                    g.DrawRectangle(borderPen, 0, 0, Width - 1, Height - 1);
                }

                if (preview == null || preview.PreviewBitmap == null)
                    return;

                int pad = 14;
                int availW = Math.Max(10, Width - pad * 2);
                int availH = Math.Max(10, Height - pad * 2);

                Bitmap bmp = preview.PreviewBitmap;
                double scale = Math.Min((double)availW / Math.Max(1, bmp.Width), (double)availH / Math.Max(1, bmp.Height));
                int drawW = Math.Max(1, (int)Math.Round(bmp.Width * scale));
                int drawH = Math.Max(1, (int)Math.Round(bmp.Height * scale));
                int drawX = (Width - drawW) / 2;
                int drawY = (Height - drawH) / 2;
                Rectangle destRect = new Rectangle(drawX, drawY, drawW, drawH);

                if (preview.TransparentBackground)
                {
                    DrawCheckerboard(g, destRect);
                }
                else
                {
                    using (SolidBrush whiteBrush = new SolidBrush(Color.White))
                    {
                        g.FillRectangle(whiteBrush, destRect);
                    }
                }

                g.DrawImage(bmp, destRect);

                // Outer final export boundary
                using (Pen outerPen = new Pen(AccentRed, 1.5f))
                {
                    g.DrawRectangle(outerPen, destRect);
                }

                // Inner content boundary before margin/padding
                if (preview.CropWhiteSpace && !preview.ContentRectInPreview.IsEmpty && bmp.Width > 0 && bmp.Height > 0)
                {
                    float rx = drawX + (float)(preview.ContentRectInPreview.Left * scale);
                    float ry = drawY + (float)(preview.ContentRectInPreview.Top * scale);
                    float rw = (float)(preview.ContentRectInPreview.Width * scale);
                    float rh = (float)(preview.ContentRectInPreview.Height * scale);
                    using (Pen cropPen = new Pen(OfficeBlue, 1.2f) { DashStyle = DashStyle.Dash })
                    {
                        g.DrawRectangle(cropPen, rx, ry, rw, rh);
                    }
                }
            }

            private static void DrawCheckerboard(Graphics g, Rectangle rect)
            {
                GraphicsState state = g.Save();
                try
                {
                    g.SetClip(rect);
                    const int cell = 10;
                    using (SolidBrush lightBrush = new SolidBrush(Color.White))
                    using (SolidBrush darkBrush = new SolidBrush(Color.FromArgb(224, 224, 224)))
                    {
                        g.FillRectangle(lightBrush, rect);
                        for (int y = rect.Top; y < rect.Bottom; y += cell)
                        {
                            int row = (y - rect.Top) / cell;
                            for (int x = rect.Left; x < rect.Right; x += cell)
                            {
                                int col = (x - rect.Left) / cell;
                                if (((row + col) & 1) == 1)
                                {
                                    g.FillRectangle(darkBrush, x, y, cell, cell);
                                }
                            }
                        }
                    }
                }
                finally
                {
                    g.Restore(state);
                }
            }
        }

        private sealed class TopBorderPanel : Panel
        {
            private readonly Color topBorderColor;

            public TopBorderPanel(Color borderColor)
            {
                topBorderColor = borderColor;
                SetStyle(
                    ControlStyles.UserPaint |
                    ControlStyles.AllPaintingInWmPaint |
                    ControlStyles.OptimizedDoubleBuffer |
                    ControlStyles.ResizeRedraw,
                    true);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                using (Pen borderPen = new Pen(topBorderColor, 1f))
                {
                    e.Graphics.DrawLine(borderPen, 0, 0, Width, 0);
                }
            }
        }

        #endregion
    }
}
