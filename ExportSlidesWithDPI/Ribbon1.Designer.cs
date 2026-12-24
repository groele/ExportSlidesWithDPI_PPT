namespace ExportSlidesWithDPIDoing
{
    partial class Ribbon1 : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// 必需的设计器变量。
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public Ribbon1()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        /// <summary>
        /// 清理所有正在使用的资源。
        /// </summary>
        /// <param name="disposing">如果应释放托管资源，为 true；否则为 false。</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                DisposeButtonIcons();
                if (components != null)
                {
                    components.Dispose();
                }
            }
            base.Dispose(disposing);
        }

        #region 组件设计器生成的代码

        /// <summary>
        /// 设计器支持所需的方法 - 不要修改
        /// 使用代码编辑器修改此方法的内容。
        /// </summary>
        private void InitializeComponent()
        {
            this.PicExport = this.Factory.CreateRibbonTab();
            this.group1 = this.Factory.CreateRibbonGroup();
            this.button5 = this.Factory.CreateRibbonButton();
            this.button2 = this.Factory.CreateRibbonButton();
            this.button6 = this.Factory.CreateRibbonButton();
            this.separator3 = this.Factory.CreateRibbonSeparator();
            this.buttonOpenFolder = this.Factory.CreateRibbonButton();
            this.buttonGroupExportPreview = this.Factory.CreateRibbonButton();
            this.buttonLocateExport = this.Factory.CreateRibbonButton();
            this.group2 = this.Factory.CreateRibbonGroup();
            this.boxOutput = this.Factory.CreateRibbonBox();
            this.scopeMenu = this.Factory.CreateRibbonDropDown();
            this.currentSlide = this.Factory.CreateRibbonButton();
            this.allSlides = this.Factory.CreateRibbonButton();
            this.chooseSlides = this.Factory.CreateRibbonButton();
            this.selectedShapes = this.Factory.CreateRibbonButton();
            this.comboBox2 = this.Factory.CreateRibbonComboBox();
            this.comboBox1 = this.Factory.CreateRibbonComboBox();
            this.formatMode = this.Factory.CreateRibbonDropDown();
            this.boxAssistChecks = this.Factory.CreateRibbonBox();
            this.fileCount = this.Factory.CreateRibbonLabel();
            this.vectorNote = this.Factory.CreateRibbonLabel();
            this.checkBoxGrayscale = this.Factory.CreateRibbonCheckBox();
            this.imageMode = this.Factory.CreateRibbonDropDown();
            this.formatNote = this.Factory.CreateRibbonLabel();
            this.checkBoxTransparent = this.Factory.CreateRibbonCheckBox();
            this.group6 = this.Factory.CreateRibbonGroup();
            this.buttonInspect = this.Factory.CreateRibbonButton();
            this.boxScopeCrop = this.Factory.CreateRibbonBox();
            this.comboCrop = this.Factory.CreateRibbonComboBox();
            this.marginRow = this.Factory.CreateRibbonBox();
            this.editBox2 = this.Factory.CreateRibbonComboBox();
            this.menuMarginUnit = this.Factory.CreateRibbonMenu();
            this.checkMarginUnitPx = this.Factory.CreateRibbonCheckBox();
            this.checkMarginUnitMm = this.Factory.CreateRibbonCheckBox();
            this.checkMarginUnitIn = this.Factory.CreateRibbonCheckBox();
            this.checkMarginUnitPt = this.Factory.CreateRibbonCheckBox();
            this.marginHint = this.Factory.CreateRibbonButton();
            this.groupLowFreq = this.Factory.CreateRibbonGroup();
            this.boxPrefs = this.Factory.CreateRibbonBox();
            this.buttonNamingRules = this.Factory.CreateRibbonButton();
            this.presets = this.Factory.CreateRibbonMenu();
            this.paperPreset = this.Factory.CreateRibbonButton();
            this.linePreset = this.Factory.CreateRibbonButton();
            this.alphaPreset = this.Factory.CreateRibbonButton();
            this.deckPreset = this.Factory.CreateRibbonButton();
            this.menuHelp = this.Factory.CreateRibbonMenu();
            this.button4 = this.Factory.CreateRibbonButton();
            this.button3 = this.Factory.CreateRibbonButton();
            this.buttonViewExportReport = this.Factory.CreateRibbonButton();
            this.separator1 = this.Factory.CreateRibbonSeparator();
            this.PicExport.SuspendLayout();
            this.group1.SuspendLayout();
            this.group2.SuspendLayout();
            this.boxOutput.SuspendLayout();
            this.boxAssistChecks.SuspendLayout();
            this.group6.SuspendLayout();
            this.boxScopeCrop.SuspendLayout();
            this.marginRow.SuspendLayout();
            this.groupLowFreq.SuspendLayout();
            this.boxPrefs.SuspendLayout();
            this.SuspendLayout();
            //
            // PicExport
            //
            this.PicExport.Groups.Add(this.group1);
            this.PicExport.Groups.Add(this.group2);
            this.PicExport.Groups.Add(this.group6);
            this.PicExport.Groups.Add(this.groupLowFreq);
            this.PicExport.Label = "幻灯片导出";
            this.PicExport.Name = "PicExport";
            //
            // group1
            //
            this.group1.Items.Add(this.button5);
            this.group1.Items.Add(this.button2);
            this.group1.Items.Add(this.button6);
            this.group1.Items.Add(this.separator3);
            this.group1.Items.Add(this.buttonOpenFolder);
            this.group1.Items.Add(this.buttonGroupExportPreview);
            this.group1.Items.Add(this.buttonLocateExport);
            this.group1.Label = "目录与导出";
            this.group1.Name = "group1";
            //
            // button5
            //
            this.button5.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.button5.Label = "选择目录";
            this.button5.Name = "button5";
            this.button5.ShowImage = true;
            this.button5.SuperTip = "选择默认导出文件夹。未设置时，「立即导出」会自动使用文稿旁 ExportedFigures。";
            //
            // button2
            //
            this.button2.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.button2.Label = "立即导出";
            this.button2.Name = "button2";
            this.button2.ShowImage = true;
            this.button2.SuperTip = "按当前设置导出。未设置目录时自动写入文稿旁 ExportedFigures，不弹窗打断。";
            //
            // button6
            //
            this.button6.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.button6.Label = "另存导出";
            this.button6.Name = "button6";
            this.button6.ShowImage = true;
            this.button6.SuperTip = "在「选择目录」指定的同一目录中命名并导出。未选择时与「立即导出」共用文稿旁 ExportedFigures。";
            //
            // separator3
            //
            this.separator3.Name = "separator3";
            //
            // buttonOpenFolder
            //
            this.buttonOpenFolder.Label = "打开目录";
            this.buttonOpenFolder.Name = "buttonOpenFolder";
            this.buttonOpenFolder.ShowImage = true;
            this.buttonOpenFolder.SuperTip = "在资源管理器中打开当前导出文件夹。";
            //
            // buttonGroupExportPreview
            //
            this.buttonGroupExportPreview.Label = "导出预览";
            this.buttonGroupExportPreview.Name = "buttonGroupExportPreview";
            this.buttonGroupExportPreview.ShowImage = true;
            this.buttonGroupExportPreview.SuperTip = "在写文件前预览最终裁剪边界、四周留白、透明背景、灰度效果及预计像素尺寸。";
            //
            // buttonLocateExport
            //
            this.buttonLocateExport.Enabled = false;
            this.buttonLocateExport.Label = "定位最近";
            this.buttonLocateExport.Name = "buttonLocateExport";
            this.buttonLocateExport.ShowImage = true;
            this.buttonLocateExport.SuperTip = "在资源管理器中选中最近导出的文件。";
            //
            // group2
            //
            this.group2.Items.Add(this.boxOutput);
            this.group2.Items.Add(this.separator1);
            this.group2.Items.Add(this.boxAssistChecks);
            this.group2.Label = "范围与格式";
            this.group2.Name = "group2";
            //
            // boxOutput
            //
            this.boxOutput.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxOutput.Items.Add(this.scopeMenu);
            this.boxOutput.Items.Add(this.comboBox2);
            this.boxOutput.Items.Add(this.comboBox1);
            this.boxOutput.Items.Add(this.formatMode);
            this.boxOutput.Name = "boxOutput";
            //
            // scopeMenu
            //
            this.scopeMenu.Buttons.Add(this.currentSlide);
            this.scopeMenu.Buttons.Add(this.allSlides);
            this.scopeMenu.Buttons.Add(this.chooseSlides);
            this.scopeMenu.Buttons.Add(this.selectedShapes);
            this.scopeMenu.Label = "范围";
            this.scopeMenu.Name = "scopeMenu";
            this.scopeMenu.ShowImage = true;
            this.scopeMenu.ShowItemImage = false;
            this.scopeMenu.SizeString = "WWWWWWWWWW";
            //
            // currentSlide
            //
            this.currentSlide.Label = "当前页";
            this.currentSlide.Name = "currentSlide";
            this.currentSlide.ShowImage = true;
            //
            // allSlides
            //
            this.allSlides.Label = "全部幻灯片";
            this.allSlides.Name = "allSlides";
            this.allSlides.ShowImage = true;
            //
            // chooseSlides
            //
            this.chooseSlides.Label = "指定页码…";
            this.chooseSlides.Name = "chooseSlides";
            this.chooseSlides.ShowImage = true;
            //
            // selectedShapes
            //
            this.selectedShapes.Label = "仅选中图形";
            this.selectedShapes.Name = "selectedShapes";
            this.selectedShapes.ShowImage = true;
            //
            // comboBox2
            //
            this.comboBox2.Label = "格式";
            this.comboBox2.Name = "comboBox2";
            this.comboBox2.ShowImage = true;
            this.comboBox2.SizeString = "WWWWWWWWWW";
            this.comboBox2.SuperTip = "选择导出文件格式。PDF、SVG、EMF、EPS 为矢量格式；TIF、PNG、JPG、BMP 为位图格式。";
            this.comboBox2.Text = null;
            //
            // comboBox1
            //
            this.comboBox1.Label = "精度";
            this.comboBox1.Name = "comboBox1";
            this.comboBox1.ShowImage = true;
            this.comboBox1.SizeString = "WWWWWWWWWW";
            this.comboBox1.SuperTip = "设置位图导出的分辨率（如 300 DPI、600 DPI）。选择矢量格式时无需设置分辨率。";
            this.comboBox1.Text = null;
            //
            // formatMode
            //
            this.formatMode.Label = "方式";
            this.formatMode.Name = "formatMode";
            this.formatMode.ShowImage = true;
            this.formatMode.ShowItemImage = false;
            this.formatMode.SizeString = "WWWWWWWWWW";
            //
            // boxAssistChecks
            //
            this.boxAssistChecks.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxAssistChecks.Items.Add(this.fileCount);
            this.boxAssistChecks.Items.Add(this.vectorNote);
            this.boxAssistChecks.Items.Add(this.checkBoxGrayscale);
            this.boxAssistChecks.Items.Add(this.imageMode);
            this.boxAssistChecks.Items.Add(this.formatNote);
            this.boxAssistChecks.Items.Add(this.checkBoxTransparent);
            this.boxAssistChecks.Name = "boxAssistChecks";
            //
            // fileCount
            //
            this.fileCount.Label = "预计 1 个文件";
            this.fileCount.Name = "fileCount";
            //
            // vectorNote
            //
            this.vectorNote.Label = "矢量输出";
            this.vectorNote.Name = "vectorNote";
            //
            // checkBoxGrayscale
            //
            this.checkBoxGrayscale.Label = "转为灰度";
            this.checkBoxGrayscale.Name = "checkBoxGrayscale";
            this.checkBoxGrayscale.SuperTip = "将导出的位图转换为黑白灰度图像。";
            //
            // imageMode
            //
            this.imageMode.Label = "图像选项";
            this.imageMode.Name = "imageMode";
            this.imageMode.ShowItemImage = false;
            this.imageMode.ShowLabel = false;
            this.imageMode.SizeString = "WWWWWW0";
            //
            // formatNote
            //
            this.formatNote.Label = "1 页";
            this.formatNote.Name = "formatNote";
            //
            // checkBoxTransparent
            //
            this.checkBoxTransparent.Label = "透明背景";
            this.checkBoxTransparent.Name = "checkBoxTransparent";
            this.checkBoxTransparent.SuperTip = "导出 PNG 图片时使用透明背景（开启黑白灰度时不可用）。";
            //
            // group6
            //
            this.group6.Items.Add(this.buttonInspect);
            this.group6.Items.Add(this.boxScopeCrop);
            this.group6.Label = "裁剪与尺寸";
            this.group6.Name = "group6";
            //
            // buttonInspect
            //
            this.buttonInspect.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.buttonInspect.Label = "尺寸检查";
            this.buttonInspect.Name = "buttonInspect";
            this.buttonInspect.ShowImage = true;
            this.buttonInspect.SuperTip = "检查当前选中图形或当前页内容的实际物理尺寸、最小字号及论文单双栏排版参考，支持全文批量检查。";
            //
            // boxScopeCrop
            //
            this.boxScopeCrop.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxScopeCrop.Items.Add(this.comboCrop);
            this.boxScopeCrop.Items.Add(this.marginRow);
            this.boxScopeCrop.Items.Add(this.marginHint);
            this.boxScopeCrop.Name = "boxScopeCrop";
            //
            // comboCrop
            //
            this.comboCrop.Label = "裁剪";
            this.comboCrop.Name = "comboCrop";
            this.comboCrop.ShowImage = true;
            this.comboCrop.SizeString = "WWWWWWWWWW";
            this.comboCrop.SuperTip = "选择「自动裁白边」去除内容四周的多余空白（矢量格式仍保持原生真矢量），或选择「保留原白边」按整页画布尺寸导出。";
            this.comboCrop.Text = "自动裁白边";
            //
            // marginRow
            //
            this.marginRow.Items.Add(this.editBox2);
            this.marginRow.Items.Add(this.menuMarginUnit);
            this.marginRow.Name = "marginRow";
            //
            // editBox2
            //
            this.editBox2.Label = "留白";
            this.editBox2.Name = "editBox2";
            this.editBox2.ShowImage = true;
            this.editBox2.SizeString = "WWWWWW0";
            this.editBox2.SuperTip = "直接输入留白数值（默认单位：像素，可在右侧单位菜单切换）。";
            this.editBox2.Text = "4";
            //
            // menuMarginUnit
            //
            this.menuMarginUnit.Items.Add(this.checkMarginUnitPx);
            this.menuMarginUnit.Items.Add(this.checkMarginUnitMm);
            this.menuMarginUnit.Items.Add(this.checkMarginUnitIn);
            this.menuMarginUnit.Items.Add(this.checkMarginUnitPt);
            this.menuMarginUnit.Label = "px";
            this.menuMarginUnit.Name = "menuMarginUnit";
            this.menuMarginUnit.ShowImage = false;
            this.menuMarginUnit.SuperTip = "选择「留白」的默认显示与输入单位。";
            //
            // checkMarginUnitPx
            //
            this.checkMarginUnitPx.Label = "像素 (px)";
            this.checkMarginUnitPx.Name = "checkMarginUnitPx";
            //
            // checkMarginUnitMm
            //
            this.checkMarginUnitMm.Label = "毫米 (mm)";
            this.checkMarginUnitMm.Name = "checkMarginUnitMm";
            //
            // checkMarginUnitIn
            //
            this.checkMarginUnitIn.Label = "英寸 (in)";
            this.checkMarginUnitIn.Name = "checkMarginUnitIn";
            //
            // checkMarginUnitPt
            //
            this.checkMarginUnitPt.Label = "磅 (pt)";
            this.checkMarginUnitPt.Name = "checkMarginUnitPt";
            //
            // marginHint
            //
            this.marginHint.Label = "每边留白";
            this.marginHint.Name = "marginHint";
            this.marginHint.ShowImage = true;
            this.marginHint.ScreenTip = "检查尺寸";
            this.marginHint.SuperTip = "显示每边留白的换算值。单击可检查导出尺寸。";
            //
            // groupLowFreq
            //
            this.groupLowFreq.Items.Add(this.presets);
            this.groupLowFreq.Items.Add(this.boxPrefs);
            this.groupLowFreq.Label = "偏好与帮助";
            this.groupLowFreq.Name = "groupLowFreq";
            //
            // boxPrefs
            //
            this.boxPrefs.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxPrefs.Items.Add(this.buttonNamingRules);
            this.boxPrefs.Items.Add(this.buttonViewExportReport);
            this.boxPrefs.Items.Add(this.menuHelp);
            this.boxPrefs.Name = "boxPrefs";
            //
            // buttonNamingRules
            //
            this.buttonNamingRules.Label = "命名规则";
            this.buttonNamingRules.Name = "buttonNamingRules";
            this.buttonNamingRules.ShowImage = true;
            this.buttonNamingRules.SuperTip = "设置 {文稿名}_{页码}_{格式}、Figure、Scheme 等模板、编号补零及同名文件覆盖策略。";
            //
            // presets
            //
            this.presets.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.presets.Items.Add(this.paperPreset);
            this.presets.Items.Add(this.linePreset);
            this.presets.Items.Add(this.alphaPreset);
            this.presets.Items.Add(this.deckPreset);
            this.presets.Label = "导出预设";
            this.presets.Name = "presets";
            this.presets.ShowImage = true;
            //
            // paperPreset
            //
            this.paperPreset.Label = "论文图件 · TIF 600 DPI · 每边 1 mm";
            this.paperPreset.Name = "paperPreset";
            this.paperPreset.ShowImage = true;
            //
            // linePreset
            //
            this.linePreset.Label = "黑白线图 · TIF 1200 DPI · 每边 1 mm";
            this.linePreset.Name = "linePreset";
            this.linePreset.ShowImage = true;
            //
            // alphaPreset
            //
            this.alphaPreset.Label = "透明插图 · PNG 300 DPI · 每边 10 px";
            this.alphaPreset.Name = "alphaPreset";
            this.alphaPreset.ShowImage = true;
            //
            // deckPreset
            //
            this.deckPreset.Label = "多页文稿 · 合并 PDF · 保留原白边";
            this.deckPreset.Name = "deckPreset";
            this.deckPreset.ShowImage = true;
            //
            // menuHelp
            //
            this.menuHelp.Items.Add(this.button4);
            this.menuHelp.Items.Add(this.button3);
            this.menuHelp.Label = "使用帮助";
            this.menuHelp.Name = "menuHelp";
            this.menuHelp.ShowImage = true;
            //
            // button4
            //
            this.button4.Label = "使用说明";
            this.button4.Name = "button4";
            this.button4.ShowImage = true;
            this.button4.SuperTip = "查看导出功能与操作说明。";
            //
            // button3
            //
            this.button3.Label = "关于插件";
            this.button3.Name = "button3";
            this.button3.ShowImage = true;
            this.button3.SuperTip = "查看版本与开发者信息。";
            //
            // buttonViewExportReport
            //
            this.buttonViewExportReport.Enabled = false;
            this.buttonViewExportReport.Label = "导出报告";
            this.buttonViewExportReport.Name = "buttonViewExportReport";
            this.buttonViewExportReport.ShowImage = true;
            this.buttonViewExportReport.SuperTip = "查看最近一次导出的逐页状态报告。裁切失败的页面会标明已保留原生矢量。";
            //
            // separator1
            //
            this.separator1.Name = "separator1";
            //
            // Ribbon1
            //
            this.Name = "Ribbon1";
            this.RibbonType = "Microsoft.PowerPoint.Presentation";
            this.Tabs.Add(this.PicExport);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon1_Load);
            this.PicExport.ResumeLayout(false);
            this.PicExport.PerformLayout();
            this.group1.ResumeLayout(false);
            this.group1.PerformLayout();
            this.group2.ResumeLayout(false);
            this.group2.PerformLayout();
            this.boxOutput.ResumeLayout(false);
            this.boxOutput.PerformLayout();
            this.boxAssistChecks.ResumeLayout(false);
            this.boxAssistChecks.PerformLayout();
            this.group6.ResumeLayout(false);
            this.group6.PerformLayout();
            this.boxScopeCrop.ResumeLayout(false);
            this.boxScopeCrop.PerformLayout();
            this.marginRow.ResumeLayout(false);
            this.marginRow.PerformLayout();
            this.groupLowFreq.ResumeLayout(false);
            this.groupLowFreq.PerformLayout();
            this.boxPrefs.ResumeLayout(false);
            this.boxPrefs.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonDropDown scopeMenu;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton currentSlide;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton allSlides;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton chooseSlides;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton selectedShapes;
        internal Microsoft.Office.Tools.Ribbon.RibbonDropDown formatMode;
        internal Microsoft.Office.Tools.Ribbon.RibbonLabel fileCount;
        internal Microsoft.Office.Tools.Ribbon.RibbonLabel vectorNote;
        internal Microsoft.Office.Tools.Ribbon.RibbonLabel formatNote;
        internal Microsoft.Office.Tools.Ribbon.RibbonDropDown imageMode;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox marginRow;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton marginHint;
        internal Microsoft.Office.Tools.Ribbon.RibbonMenu presets;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton paperPreset;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton linePreset;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton alphaPreset;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton deckPreset;
        internal Microsoft.Office.Tools.Ribbon.RibbonTab PicExport;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button5;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button2;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button6;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group2;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxOutput;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox comboBox2;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox comboBox1;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkBoxGrayscale;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group6;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxScopeCrop;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox comboCrop;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox editBox2;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkBoxTransparent;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxAssistChecks;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupLowFreq;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxPrefs;
        internal Microsoft.Office.Tools.Ribbon.RibbonMenu menuMarginUnit;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkMarginUnitPx;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkMarginUnitMm;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkMarginUnitIn;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkMarginUnitPt;
        internal Microsoft.Office.Tools.Ribbon.RibbonMenu menuHelp;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonInspect;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonOpenFolder;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonLocateExport;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonViewExportReport;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonGroupExportPreview;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonNamingRules;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button4;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button3;
        internal Microsoft.Office.Tools.Ribbon.RibbonSeparator separator3;
        internal Microsoft.Office.Tools.Ribbon.RibbonSeparator separator1;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon1 Ribbon1
        {
            get { return this.GetRibbon<Ribbon1>(); }
        }
    }
}
