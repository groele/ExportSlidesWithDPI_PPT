using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using ExportSlidesWithDPIDoing.Models;
using ExportSlidesWithDPIDoing.Services;

namespace ExportSlidesWithDPIDoing.UI
{
    internal sealed class ExportPreviewDialog : ExportDialog
    {
        private List<int> pages;
        private readonly ExportOptions options;
        private readonly Func<int, int, ExportPreviewResult> render;
        private readonly Func<IList<int>, List<int>> adjust;
        private readonly Panel canvas, line;
        private readonly Label directory;
        private readonly Label pageTitle, counter, totals, range, fileLabel, file;
        private readonly Label[] keys = new Label[7], values = new Label[7];
        private readonly Button next, previous, export, modify;
        private readonly ToolTip tips = new ToolTip();
        private int index;
        private bool renderStopped;
        private ExportPreviewResult current;

        public ExportPreviewDialog(List<int> selected, ExportOptions settings, string folder,
            Func<int, int, ExportPreviewResult> renderer, Func<IList<int>, List<int>> edit)
            : base("导出预览", 862, 480, 692, 442)
        {
            pages = selected; options = settings; render = renderer; adjust = edit;
            SuspendLayout();
            int w = (int)(ClientSize.Width / ScaleFactor), h = (int)(ClientSize.Height / ScaleFactor), split = w - 272;
            const AnchorStyles right = AnchorStyles.Top | AnchorStyles.Right;
            const AnchorStyles bottom = AnchorStyles.Bottom | AnchorStyles.Left;
            var stage = Add(new Panel { BackColor = Tint }, 0, 0, split, h - 56, bottom | right);
            pageTitle = Caption("", 18, 12, 190, 26, true);
            counter = Caption("", split - 116, 12, 98, 26);
            counter.Anchor = right;
            counter.TextAlign = ContentAlignment.MiddleRight;
            pageTitle.BackColor = counter.BackColor = Tint;
            canvas = Add(new Panel { BackColor = Tint }, 16, 46, split - 32, h - 160, bottom | right);
            previous = ActionButton("上一张", 18, h - 101, 64, () => Navigate(index - 1));
            next = ActionButton("下一张", 90, h - 101, 64, () => Navigate(index + 1));
            next.AccessibleName = "下一张"; previous.AccessibleName = "上一张";
            previous.Anchor = next.Anchor = bottom;
            var hint = Caption("← → 翻页", 164, h - 100, 100, 30);
            hint.BackColor = Tint; hint.Anchor = bottom;
            modify = ActionButton("调整页码", split - 108, h - 99, 94, ChangePages, link:true);
            modify.Visible = !settings.ExportSelectionOnly;
            modify.BackColor = Tint;
            modify.Anchor = AnchorStyles.Right | AnchorStyles.Bottom;
            int x = split + 16;
            totals = Caption("", x, 13, 240, 26, true);
            range = Caption("", x, 42, 240, 26);
            totals.Anchor = range.Anchor = right;
            for (int i = 0; i < keys.Length; i++)
            {
                keys[i] = Caption("", x, 79 + i * 27, 68, 26);
                values[i] = Caption("", x + 68, 79 + i * 27, 170, 26);
                values[i].TextAlign = ContentAlignment.MiddleRight;
                values[i].ForeColor = Ink;
                keys[i].Anchor = values[i].Anchor = right;
            }
            line = Add(new Panel { BackColor = Color.FromArgb(211, 222, 232) }, x, 277, 238, 1, right);
            line.TabStop = false;
            fileLabel = Caption("", x, 287, 238, 26);
            file = Caption("", x, 313, 238, 26, true);
            directory = Caption("目录    " + folder, x, 347, 238, 26);
            directory.Anchor = fileLabel.Anchor = file.Anchor = right;
            tips.SetToolTip(directory, folder);
            export = ActionButton("立即导出", 0, 0, 100, () => DialogResult = DialogResult.OK, true);
            Footer("尺寸为预估值，文件名以写入结果为准", export);
            stage.SendToBack();
            ResumeLayout();
            try { Navigate(0); }
            catch { Dispose(); throw; }
        }

        private void StopRendering()
        {
            renderStopped = true;
            previous.Enabled = next.Enabled = modify.Enabled = export.Enabled = false;
        }

        private void ChangePages()
        {
            if (renderStopped) return;
            try
            {
                var changed = adjust(pages);
                if (changed == null) return;
                int prior = pages[index];
                pages = changed;
                Navigate(Math.Max(0, pages.IndexOf(prior)));
            }
            catch (Exception ex)
            {
                if (OutputFileService.ShouldAbortBatch(ex)) StopRendering();
                MessageBox.Show(this, ex.Message, "调整页码", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void Navigate(int target)
        {
            if (renderStopped || target < 0 || target >= pages.Count) return;
            index = target;
            previous.Enabled = index > 0; next.Enabled = index + 1 < pages.Count;
            export.Enabled = false;
            int n = pages[index];
            pageTitle.Text = "第 " + n + " 页" + (options.ExportSelectionOnly ? " · 选中图形" : "");
            counter.Text = (index + 1) + " / " + pages.Count;
            totals.Text = pages.Count + " 页 · " + PageSelection.FileCount(options, pages.Count) + " 个文件";
            range.Text = PageSelection.Describe(pages);
            tips.SetToolTip(range, PageSelection.Compact(pages));
            while (canvas.Controls.Count > 0) canvas.Controls[0].Dispose();
            if (current != null) { current.Dispose(); current = null; }
            for (int i = 0; i < keys.Length; i++) keys[i].Text = values[i].Text = "";
            file.Text = fileLabel.Text = "";
            try
            {
                UseWaitCursor = true;
                current = render(n, index);
                var p = current;
                canvas.Controls.Add(new OfficeDialogs.PreviewCanvasPanel(p) { Dock = DockStyle.Fill, BackColor = Tint });
                int row = 0;
                Action<string, string> add = (key, value) =>
                {
                    keys[row].Text = key; values[row].Text = value;
                    tips.SetToolTip(values[row], value); row++;
                };
                add("格式", p.Format);
                if (!p.IsVectorFormat)
                {
                    add("精度", p.TargetDpi + " DPI");
                    add("像素", p.ExpectedPixelWidth + " × " + p.ExpectedPixelHeight + " px");
                }
                add("预计尺寸", string.Format("{0:0.#} × {1:0.#} mm", p.ExpectedWidthMm, p.ExpectedHeightMm));
                if (!p.IsVectorFormat)
                    add("色彩", p.Grayscale ? (p.Format == "JPG" ? "灰度（RGB 编码）" : "8 位灰度") :
                        p.TransparentBackground ? "RGBA · 透明" : "RGB 彩色");
                add("留白", p.Format == "EMF" ? "不追加留白" : !p.CropWhiteSpace ? "保留原画布" :
                    Ribbon1.FormatMarginEntry(options.MarginPixels, options.MarginReferenceDpi, options.MarginUnit) +
                    " " + SettingsService.FormatMarginUnit(options.MarginUnit) + " / 边");
                switch (p.Format)
                {
                    case "TIF": add("压缩", options.TiffLzw ? "LZW 压缩" : "不压缩"); break;
                    case "JPG": add("质量", options.JpegQuality + "%"); break;
                    case "PDF": add("方式", pages.Count == 1 ? "单页 PDF" : options.PdfSplitPerSlide ? "逐页拆分" : "合并 PDF"); break;
                    case "EPS": add("引擎", options.EpsEngine); break;
                    case "SVG": add("字体", options.SvgOutline ? "文字转轮廓" : "本地字体"); break;
                    case "EMF": add("边界", p.CropWhiteSpace ? "按内容裁剪" : "整页画布"); break;
                }
                // Vector formats use fewer rows. Keep the file information next to
                // the populated rows rather than leaving an empty block in between.
                int rule = 88 + row * 27;
                line.Top = U(rule);
                fileLabel.Top = U(rule + 10);
                file.Top = U(rule + 36);
                directory.Top = U(rule + 70);
                fileLabel.Text = p.Format == "PDF" && !options.PdfSplitPerSlide && pages.Count > 1 ? "合并文件名" : "第 " + n + " 页文件名";
                file.Text = p.OutputFileName;
                tips.SetToolTip(file, file.Text);
                export.Enabled = true;
            }
            catch (Exception ex)
            {
                if (options.ExportSelectionOnly) throw;
                if (OutputFileService.ShouldAbortBatch(ex))
                {
                    // Keyboard navigation and page adjustment also call Navigate directly.
                    StopRendering();
                    MessageBox.Show(this, ex.Message, "导出预览", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                canvas.Controls.Add(new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter,
                    Text = "无法预览第 " + n + " 页\n" + ex.Message, ForeColor = Accent });
            }
            finally { UseWaitCursor = false; }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Left || keyData == Keys.Right) { Navigate(index + (keyData == Keys.Left ? -1 : 1)); return true; }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { tips.Dispose(); if (current != null) { current.Dispose(); current = null; } }
            base.Dispose(disposing);
        }
    }
}
