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
            this.buttonOpenFolder = this.Factory.CreateRibbonButton();
            this.buttonGroupExportPreview = this.Factory.CreateRibbonButton();
            this.splitLocateExport = this.Factory.CreateRibbonSplitButton();
            this.buttonCopyExportPath = this.Factory.CreateRibbonButton();
            this.buttonCopyExportFile = this.Factory.CreateRibbonButton();
            this.buttonViewExportReport = this.Factory.CreateRibbonButton();
            this.groupSaveAs = this.Factory.CreateRibbonGroup();
            this.button6 = this.Factory.CreateRibbonButton();
            this.group2 = this.Factory.CreateRibbonGroup();
            this.boxOutput = this.Factory.CreateRibbonBox();
            this.comboBox2 = this.Factory.CreateRibbonComboBox();
            this.comboBox1 = this.Factory.CreateRibbonComboBox();
            this.editBox1 = this.Factory.CreateRibbonComboBox();
            this.group6 = this.Factory.CreateRibbonGroup();
            this.boxScopeCrop = this.Factory.CreateRibbonBox();
            this.comboScope = this.Factory.CreateRibbonComboBox();
            this.comboCrop = this.Factory.CreateRibbonComboBox();
            this.editBox2 = this.Factory.CreateRibbonComboBox();
            this.group5 = this.Factory.CreateRibbonGroup();
            this.buttonInspect = this.Factory.CreateRibbonButton();
            this.boxAssistChecks = this.Factory.CreateRibbonBox();
            this.checkBoxGrayscale = this.Factory.CreateRibbonCheckBox();
            this.checkBoxTransparent = this.Factory.CreateRibbonCheckBox();
            this.checkBoxSplitPdf = this.Factory.CreateRibbonCheckBox();
            this.groupLowFreq = this.Factory.CreateRibbonGroup();
            this.boxPrefs = this.Factory.CreateRibbonBox();
            this.buttonNamingRules = this.Factory.CreateRibbonButton();
            this.checkBoxTimestamp = this.Factory.CreateRibbonCheckBox();
            this.boxHelp = this.Factory.CreateRibbonBox();
            this.menuMarginUnit = this.Factory.CreateRibbonMenu();
            this.checkMarginUnitPx = this.Factory.CreateRibbonCheckBox();
            this.checkMarginUnitMm = this.Factory.CreateRibbonCheckBox();
            this.checkMarginUnitIn = this.Factory.CreateRibbonCheckBox();
            this.checkMarginUnitPt = this.Factory.CreateRibbonCheckBox();
            this.menuHelp = this.Factory.CreateRibbonMenu();
            this.button4 = this.Factory.CreateRibbonButton();
            this.button3 = this.Factory.CreateRibbonButton();
            this.PicExport.SuspendLayout();
            this.group1.SuspendLayout();
            this.groupSaveAs.SuspendLayout();
            this.group2.SuspendLayout();
            this.boxOutput.SuspendLayout();
            this.group6.SuspendLayout();
            this.boxScopeCrop.SuspendLayout();
            this.group5.SuspendLayout();
            this.boxAssistChecks.SuspendLayout();
            this.groupLowFreq.SuspendLayout();
            this.boxPrefs.SuspendLayout();
            this.boxHelp.SuspendLayout();
            this.SuspendLayout();
            // 
            // PicExport
            // 
            this.PicExport.Groups.Add(this.group1);
            this.PicExport.Groups.Add(this.groupSaveAs);
            this.PicExport.Groups.Add(this.group2);
            this.PicExport.Groups.Add(this.group6);
            this.PicExport.Groups.Add(this.group5);
            this.PicExport.Groups.Add(this.groupLowFreq);
            this.PicExport.Label = "幻灯片导出";
            this.PicExport.Name = "PicExport";
            // 
            // group1
            // 
            this.group1.Items.Add(this.button5);
            this.group1.Items.Add(this.button2);
            this.group1.Items.Add(this.buttonOpenFolder);
            this.group1.Items.Add(this.buttonGroupExportPreview);
            this.group1.Items.Add(this.splitLocateExport);
            this.group1.Label = "目录与导出";
            this.group1.Name = "group1";
            // 
            // button5
            // 
            this.button5.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.button5.Label = "选择文件夹";
            this.button5.Name = "button5";
            this.button5.ShowImage = true;
            this.button5.SuperTip = "选择默认导出文件夹。未设置时，「导出」会自动使用文稿旁 ExportedFigures。";
            // 
            // button2
            // 
            this.button2.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.button2.Label = "导出";
            this.button2.Name = "button2";
            this.button2.ShowImage = true;
            this.button2.SuperTip = "按当前设置导出。未设置目录时自动写入文稿旁 ExportedFigures，不弹窗打断。";
            // 
            // buttonOpenFolder
            // 
            this.buttonOpenFolder.Label = "打开目录";
            this.buttonOpenFolder.Name = "buttonOpenFolder";
            this.buttonOpenFolder.ShowImage = true;
            this.buttonOpenFolder.SuperTip = "在资源管理器中打开当前导出文件夹，并选中最近导出的文件。";
            // 
            // buttonGroupExportPreview
            // 
            this.buttonGroupExportPreview.Label = "导出预览";
            this.buttonGroupExportPreview.Name = "buttonGroupExportPreview";
            this.buttonGroupExportPreview.ShowImage = true;
            this.buttonGroupExportPreview.SuperTip = "在写文件前预览最终裁剪边界、四周留白、透明背景、灰度效果及预计像素尺寸。";
            // 
            // splitLocateExport
            // 
            this.splitLocateExport.Enabled = false;
            this.splitLocateExport.Items.Add(this.buttonCopyExportPath);
            this.splitLocateExport.Items.Add(this.buttonCopyExportFile);
            this.splitLocateExport.Items.Add(this.buttonViewExportReport);
            this.splitLocateExport.Label = "定位最近导出";
            this.splitLocateExport.Name = "splitLocateExport";
            this.splitLocateExport.SuperTip = "在资源管理器中选中最近导出的文件；点击右侧箭头可复制路径、复制文件或查看导出报告。";
            // 
            // buttonCopyExportPath
            // 
            this.buttonCopyExportPath.Label = "复制文件路径";
            this.buttonCopyExportPath.Name = "buttonCopyExportPath";
            this.buttonCopyExportPath.ShowImage = true;
            this.buttonCopyExportPath.SuperTip = "将最近导出文件的完整路径复制到剪贴板。";
            // 
            // buttonCopyExportFile
            // 
            this.buttonCopyExportFile.Label = "复制文件";
            this.buttonCopyExportFile.Name = "buttonCopyExportFile";
            this.buttonCopyExportFile.ShowImage = true;
            this.buttonCopyExportFile.SuperTip = "将最近导出的文件复制到剪贴板，可直接粘贴到文件夹或聊天窗口。";
            // 
            // buttonViewExportReport
            // 
            this.buttonViewExportReport.Label = "查看导出报告";
            this.buttonViewExportReport.Name = "buttonViewExportReport";
            this.buttonViewExportReport.ShowImage = true;
            this.buttonViewExportReport.SuperTip = "查看最近一次导出的逐页状态报告。裁切失败的页面会标明已保留原生矢量。";
            // 
            // groupSaveAs
            // 
            this.groupSaveAs.Items.Add(this.button6);
            this.groupSaveAs.Label = "指定路径";
            this.groupSaveAs.Name = "groupSaveAs";
            // 
            // button6
            // 
            this.button6.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.button6.Label = "另存为";
            this.button6.Name = "button6";
            this.button6.ShowImage = true;
            this.button6.SuperTip = "在「选择文件夹」指定的同一目录中命名并导出。未选择时与「导出」共用文稿旁 ExportedFigures。";
            // 
            // group2
            // 
            this.group2.Items.Add(this.boxOutput);
            this.group2.Label = "输出参数";
            this.group2.Name = "group2";
            // 
            // boxOutput
            // 
            this.boxOutput.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxOutput.Items.Add(this.comboBox2);
            this.boxOutput.Items.Add(this.comboBox1);
            this.boxOutput.Items.Add(this.editBox1);
            this.boxOutput.Name = "boxOutput";
            // 
            // comboBox2
            // 
            this.comboBox2.Label = "导出格式";
            this.comboBox2.Name = "comboBox2";
            this.comboBox2.SizeString = "WWWWWWWW";
            this.comboBox2.SuperTip = "选择导出文件格式。PDF、SVG、EMF、EPS 为矢量格式；TIF、PNG、JPG、BMP 为位图格式。";
            this.comboBox2.Text = null;
            // 
            // comboBox1
            // 
            this.comboBox1.Label = "位图精度";
            this.comboBox1.Name = "comboBox1";
            this.comboBox1.SizeString = "WWWWWWWW";
            this.comboBox1.SuperTip = "设置位图导出的分辨率（如 300 DPI、600 DPI）。选择矢量格式时无需设置分辨率。";
            this.comboBox1.Text = null;
            // 
            // editBox1
            // 
            this.editBox1.Label = "页码范围";
            this.editBox1.Name = "editBox1";
            this.editBox1.SizeString = "WWWWWWWW";
            this.editBox1.SuperTip = "输入要导出的页码：0 表示当前页，all 表示全部页，或输入如 1-3,5。";
            this.editBox1.Text = null;
            // 
            // group6
            // 
            this.group6.Items.Add(this.boxScopeCrop);
            this.group6.Label = "范围与裁剪";
            this.group6.Name = "group6";
            // 
            // boxScopeCrop
            // 
            this.boxScopeCrop.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxScopeCrop.Items.Add(this.comboScope);
            this.boxScopeCrop.Items.Add(this.comboCrop);
            this.boxScopeCrop.Items.Add(this.editBox2);
            this.boxScopeCrop.Name = "boxScopeCrop";
            // 
            // comboScope
            // 
            this.comboScope.Label = "导出对象";
            this.comboScope.Name = "comboScope";
            this.comboScope.SizeString = "WWWWWWWW";
            this.comboScope.SuperTip = "选择「按页码范围」导出设定的幻灯片页码，或选择「仅选中图形」只导出当前页选中的图形对象（自动忽略周边草稿）。";
            this.comboScope.Text = "按页码范围";
            // 
            // comboCrop
            // 
            this.comboCrop.Label = "白边裁剪";
            this.comboCrop.Name = "comboCrop";
            this.comboCrop.SizeString = "WWWWWWWW";
            this.comboCrop.SuperTip = "选择「自动裁白边」去除内容四周的多余空白（矢量格式仍保持原生真矢量），或选择「保留原白边」按整页画布尺寸导出。";
            this.comboCrop.Text = "自动裁白边";
            // 
            // editBox2
            // 
            this.editBox2.Label = "四周留白";
            this.editBox2.Name = "editBox2";
            this.editBox2.SizeString = "WWWWWWWW";
            this.editBox2.SuperTip = "直接输入留白数值（默认单位：像素，可在「偏好与帮助 -> 留白单位」切换）。";
            this.editBox2.Text = "4";
            // 
            // group5
            // 
            this.group5.Items.Add(this.buttonInspect);
            this.group5.Items.Add(this.boxAssistChecks);
            this.group5.Label = "辅助工具";
            this.group5.Name = "group5";
            // 
            // buttonInspect
            // 
            this.buttonInspect.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.buttonInspect.Label = "尺寸检查";
            this.buttonInspect.Name = "buttonInspect";
            this.buttonInspect.ShowImage = true;
            this.buttonInspect.SuperTip = "检查当前选中图形或当前页内容的实际物理尺寸、最小字号及论文单双栏排版参考，支持全文批量检查。";
            // 
            // boxAssistChecks
            // 
            this.boxAssistChecks.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxAssistChecks.Items.Add(this.checkBoxGrayscale);
            this.boxAssistChecks.Items.Add(this.checkBoxTransparent);
            this.boxAssistChecks.Items.Add(this.checkBoxSplitPdf);
            this.boxAssistChecks.Name = "boxAssistChecks";
            // 
            // checkBoxGrayscale
            // 
            this.checkBoxGrayscale.Label = "转为灰度";
            this.checkBoxGrayscale.Name = "checkBoxGrayscale";
            this.checkBoxGrayscale.SuperTip = "将导出的位图转换为黑白灰度图像。";
            // 
            // checkBoxTransparent
            // 
            this.checkBoxTransparent.Label = "使用透明背景";
            this.checkBoxTransparent.Name = "checkBoxTransparent";
            this.checkBoxTransparent.SuperTip = "导出 PNG 图片时使用透明背景（开启黑白灰度时不可用）。";
            // 
            // checkBoxSplitPdf
            // 
            this.checkBoxSplitPdf.Label = "PDF 按页拆分";
            this.checkBoxSplitPdf.Name = "checkBoxSplitPdf";
            this.checkBoxSplitPdf.SuperTip = "导出多页 PDF 时每页保存为独立文件；取消勾选则合并为一个 PDF。";
            // 
            // groupLowFreq
            // 
            this.groupLowFreq.Items.Add(this.boxPrefs);
            this.groupLowFreq.Items.Add(this.boxHelp);
            this.groupLowFreq.Label = "偏好与帮助";
            this.groupLowFreq.Name = "groupLowFreq";
            // 
            // boxPrefs
            // 
            this.boxPrefs.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxPrefs.Items.Add(this.buttonNamingRules);
            this.boxPrefs.Items.Add(this.checkBoxTimestamp);
            this.boxPrefs.Name = "boxPrefs";
            // 
            // buttonNamingRules
            // 
            this.buttonNamingRules.Label = "命名规则";
            this.buttonNamingRules.Name = "buttonNamingRules";
            this.buttonNamingRules.ShowImage = true;
            this.buttonNamingRules.SuperTip = "设置 {文稿名}_{页码}_{格式}、Figure、Scheme 等模板、编号补零及同名文件覆盖策略。";
            // 
            // checkBoxTimestamp
            // 
            this.checkBoxTimestamp.Label = "文件名追加时间戳";
            this.checkBoxTimestamp.Name = "checkBoxTimestamp";
            this.checkBoxTimestamp.SuperTip = "自动导出时在文件名末尾追加 yyyyMMddHHmmssfff，避免覆盖同名旧图。模板里已有 {时间戳} 或 {timestamp} 时不再追加。";
            // 
            // boxHelp
            // 
            this.boxHelp.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.boxHelp.Items.Add(this.menuMarginUnit);
            this.boxHelp.Items.Add(this.menuHelp);
            this.boxHelp.Name = "boxHelp";
            // 
            // menuMarginUnit
            // 
            this.menuMarginUnit.Items.Add(this.checkMarginUnitPx);
            this.menuMarginUnit.Items.Add(this.checkMarginUnitMm);
            this.menuMarginUnit.Items.Add(this.checkMarginUnitIn);
            this.menuMarginUnit.Items.Add(this.checkMarginUnitPt);
            this.menuMarginUnit.Label = "留白单位";
            this.menuMarginUnit.Name = "menuMarginUnit";
            this.menuMarginUnit.ShowImage = true;
            this.menuMarginUnit.SuperTip = "选择「四周留白」的默认显示与输入单位。";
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
            // menuHelp
            // 
            this.menuHelp.Items.Add(this.button4);
            this.menuHelp.Items.Add(this.button3);
            this.menuHelp.Label = "帮助";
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
            this.groupSaveAs.ResumeLayout(false);
            this.groupSaveAs.PerformLayout();
            this.group2.ResumeLayout(false);
            this.group2.PerformLayout();
            this.boxOutput.ResumeLayout(false);
            this.boxOutput.PerformLayout();
            this.group6.ResumeLayout(false);
            this.group6.PerformLayout();
            this.boxScopeCrop.ResumeLayout(false);
            this.boxScopeCrop.PerformLayout();
            this.group5.ResumeLayout(false);
            this.group5.PerformLayout();
            this.boxAssistChecks.ResumeLayout(false);
            this.boxAssistChecks.PerformLayout();
            this.groupLowFreq.ResumeLayout(false);
            this.groupLowFreq.PerformLayout();
            this.boxPrefs.ResumeLayout(false);
            this.boxPrefs.PerformLayout();
            this.boxHelp.ResumeLayout(false);
            this.boxHelp.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab PicExport;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupSaveAs;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button5;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button2;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button6;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group2;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxOutput;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox comboBox2;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox comboBox1;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkBoxGrayscale;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkBoxTimestamp;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox editBox1;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkBoxSplitPdf;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group6;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxScopeCrop;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox comboScope;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox comboCrop;
        internal Microsoft.Office.Tools.Ribbon.RibbonComboBox editBox2;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkBoxTransparent;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group5;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxAssistChecks;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupLowFreq;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxPrefs;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox boxHelp;
        internal Microsoft.Office.Tools.Ribbon.RibbonMenu menuMarginUnit;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkMarginUnitPx;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkMarginUnitMm;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkMarginUnitIn;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox checkMarginUnitPt;
        internal Microsoft.Office.Tools.Ribbon.RibbonMenu menuHelp;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonInspect;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonOpenFolder;
        internal Microsoft.Office.Tools.Ribbon.RibbonSplitButton splitLocateExport;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonCopyExportPath;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonCopyExportFile;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonViewExportReport;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonGroupExportPreview;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonNamingRules;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button4;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button3;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon1 Ribbon1
        {
            get { return this.GetRibbon<Ribbon1>(); }
        }
    }
}
