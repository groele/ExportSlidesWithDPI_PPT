using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;
using ExportSlidesWithDPIDoing.Services;

namespace ExportSlidesWithDPIDoing.UI
{
    internal class ExportDialog : Form
    {
        protected static readonly Color Ink = Color.FromArgb(28, 48, 71), Accent = Color.FromArgb(193, 62, 24),
            Blue = Color.FromArgb(18, 88, 154), Muted = Color.FromArgb(86, 105, 124), Tint = Color.FromArgb(242, 246, 250);
        private readonly Font normal = new Font("Microsoft YaHei UI", 9f);
        protected readonly Font BoldFont = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);
        protected readonly float ScaleFactor;
        protected int U(int n) { return (int)Math.Round(n * ScaleFactor); }

        protected ExportDialog(string title, int width, int height, int minWidth, int minHeight)
        {
            using (var g = CreateGraphics()) ScaleFactor = g.DpiX / 96f;
            Font = normal;
            AutoScaleMode = AutoScaleMode.None;
            Text = title; StartPosition = FormStartPosition.CenterScreen; ShowIcon = false;
            BackColor = Color.White; ForeColor = Ink;
            MinimizeBox = false; MaximizeBox = true; ShowInTaskbar = false;
            var area = Screen.FromPoint(Cursor.Position).WorkingArea;
            ClientSize = new Size(Math.Min(U(width), area.Width - U(26)), Math.Min(U(height), area.Height - U(54)));
            MinimumSize = SizeFromClientSize(new Size(Math.Min(U(minWidth), ClientSize.Width), Math.Min(U(minHeight), ClientSize.Height)));
            DoubleBuffered = true;
        }

        protected T Add<T>(T control, int x, int y, int w, int h, AnchorStyles anchor = AnchorStyles.Top | AnchorStyles.Left) where T : Control
        {
            control.SetBounds(U(x), U(y), U(w), U(h));
            control.Anchor = anchor;
            Controls.Add(control);
            return control;
        }

        protected Label Caption(string text, int x, int y, int w, int h, bool bold = false)
        {
            return Add(new Label { Text = text, TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true,
                UseMnemonic = false, Font = bold ? BoldFont : Font, ForeColor = bold ? Ink : Muted }, x, y, w, h);
        }

        protected Button ActionButton(string text, int x, int y, int w, Action action, bool primary = false, bool link = false)
        {
            var button = Add(new Button { Text = text, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand,
                Font = primary ? BoldFont : Font, ForeColor = primary ? Color.White : link ? Blue : Ink,
                BackColor = primary ? Accent : Color.White, UseVisualStyleBackColor = false }, x, y, w, link ? 26 : 32);
            button.FlatAppearance.BorderSize = link || primary ? 0 : 1;
            button.FlatAppearance.BorderColor = Color.FromArgb(190, 205, 220);
            button.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(163, 48, 15) : Tint;
            button.Click += (s, e) => action();
            return button;
        }

        protected void Footer(string note, Button ok)
        {
            int w = (int)(ClientSize.Width / ScaleFactor), h = (int)(ClientSize.Height / ScaleFactor);
            var background = Add(new Panel { BackColor = Tint }, 0, h - 56, w, 56,
                AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom);
            var hint = Caption(note, 18, h - 45, w - 247, 32);
            hint.BackColor = Tint;
            hint.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            var cancel = ActionButton("取消", w - 202, h - 44, 74, () => DialogResult = DialogResult.Cancel);
            ok.SetBounds(ClientSize.Width - U(118), ClientSize.Height - U(44), U(100), U(32));
            cancel.Anchor = ok.Anchor = AnchorStyles.Right | AnchorStyles.Bottom;
            background.SendToBack();
            ok.BringToFront();
            CancelButton = cancel; AcceptButton = ok;
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing) { normal.Dispose(); BoldFont.Dispose(); }
        }
    }

    // Draw only visible cells. Office COM stays on the UI thread, at most one export per tick.
    internal sealed class SlideGrid : ScrollableControl
    {
        private readonly Func<int, Bitmap> load;
        private readonly HashSet<int> hidden;
        private readonly Timer timer = new Timer { Interval = 35 };
        private readonly Dictionary<int, Bitmap> cache = new Dictionary<int, Bitmap>();
        private readonly Queue<int> order = new Queue<int>();
        private HashSet<int> selected = new HashSet<int>();
        private int[] pages = new int[0];
        private readonly float factor;
        private readonly bool chips;
        private readonly int maxColumns;
        private int focusPage;
        private bool loadingStopped;
        private int U(int n) { return (int)Math.Round(n * factor); }
        private int Columns { get { return Math.Min(maxColumns, Math.Max(1, ClientSize.Width / U(chips ? 86 : 144))); } }
        private int CellWidth { get { return Math.Min(chips ? U(98) : U(238), ClientSize.Width / Columns); } }
        private int RowHeight { get { return chips ? U(34) : (CellWidth - U(10)) * 9 / 16 + U(29); } }
        private int First { get { return -AutoScrollPosition.Y / Math.Max(1, RowHeight) * Columns; } }
        private int End { get { return Math.Min(pages.Length, First + (ClientSize.Height / Math.Max(1, RowHeight) + 2) * Columns); } }
        public Action<int, bool> Choose;

        public SlideGrid(float scale, HashSet<int> hiddenPages, Func<int, Bitmap> loader, int total = int.MaxValue)
        {
            factor = scale; hidden = hiddenPages; load = loader; chips = load == null;
            // Short decks use three wider thumbnails per row. Filtering does not resize them.
            maxColumns = !chips && total <= 3 ? 3 : int.MaxValue;
            AutoScroll = true; DoubleBuffered = true; TabStop = true;
            BackColor = Color.White; Cursor = Cursors.Hand;
            AccessibleName = chips ? "已选页码，点击移除" : "幻灯片缩略图，按空格选择";
            SetStyle(ControlStyles.Selectable | ControlStyles.ResizeRedraw, true);
            timer.Tick += LoadOne;
            Resize += (s, e) =>
            {
                Reflow();
                if (Focused && focusPage != 0) Locate(focusPage);
            };
            Scroll += (s, e) => Request();
        }

        public void Display(int[] visible, int[] picked)
        {
            pages = visible; selected = new HashSet<int>(picked);
            if (Array.IndexOf(pages, focusPage) < 0) focusPage = pages.FirstOrDefault();
            Reflow();
        }
        private void Reflow()
        {
            AutoScrollMinSize = new Size(0, ((pages.Length + Columns - 1) / Columns) * RowHeight);
            Request();
        }
        private void Request() { Invalidate(); if (!chips && !IsDisposed && !loadingStopped) timer.Start(); }
        protected override void OnMouseWheel(MouseEventArgs e) { base.OnMouseWheel(e); Request(); }
        private void LoadOne(object sender, EventArgs e)
        {
            timer.Stop();
            if (loadingStopped || !Visible || IsDisposed) return;
            for (int i = First; i < End; i++)
            {
                int page = pages[i];
                if (cache.ContainsKey(page)) continue;
                Bitmap bmp = null;
                try { bmp = load(page); }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(ex);
                    if (OutputFileService.ShouldAbortBatch(ex))
                    {
                        loadingStopped = true;
                        Invalidate();
                        return;
                    }
                }
                if (IsDisposed) { if (bmp != null) bmp.Dispose(); return; }
                cache[page] = bmp;
                order.Enqueue(page);
                while (order.Count > Math.Max(48, End - First + 8))
                {
                    int old = order.Dequeue();
                    if (cache[old] != null) cache[old].Dispose();
                    cache.Remove(old);
                }
                Request();
                return;
            }
        }
        public void Locate(int page)
        {
            int i = Array.IndexOf(pages, page);
            if (i < 0) return;
            focusPage = page;
            int row = i / Columns * RowHeight;
            if (row + AutoScrollPosition.Y < 0 || row + RowHeight + AutoScrollPosition.Y > ClientSize.Height)
                AutoScrollPosition = new Point(0, Math.Max(0, row - (ClientSize.Height - RowHeight) / 2));
            Focus(); Request();
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            int col = e.X / Math.Max(1, CellWidth);
            int i = (e.Y - AutoScrollPosition.Y) / Math.Max(1, RowHeight) * Columns + col;
            if (col >= Columns || i < 0 || i >= pages.Length) return;
            Focus(); focusPage = pages[i]; Choose(focusPage, (ModifierKeys & Keys.Shift) != 0);
        }
        protected override bool IsInputKey(Keys keyData)
        {
            Keys k = keyData & Keys.KeyCode;
            return (k >= Keys.Left && k <= Keys.Down) || base.IsInputKey(keyData);
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (pages.Length == 0) return;
            int move = e.KeyCode == Keys.Left ? -1 : e.KeyCode == Keys.Right ? 1 :
                e.KeyCode == Keys.Up ? -Columns : e.KeyCode == Keys.Down ? Columns : 0;
            if (move != 0) Locate(pages[Math.Max(0, Math.Min(pages.Length - 1, Array.IndexOf(pages, focusPage) + move))]);
            if (e.KeyCode == Keys.Space) { e.SuppressKeyPress = true; Choose(focusPage, e.Shift); }
            base.OnKeyDown(e);
        }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            var accent = Color.FromArgb(198, 62, 22);
            var blue = Color.FromArgb(26, 87, 148);
            const TextFormatFlags flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis;
            if (pages.Length == 0)
                TextRenderer.DrawText(g, chips ? "尚未选择" : "没有已选页，请取消“仅看已选”或在上方输入页码。", Font, ClientRectangle, Color.SlateGray, flags);
            for (int i = First; i < End; i++)
            {
                int page = pages[i];
                bool picked = selected.Contains(page);
                var rect = new Rectangle(i % Columns * CellWidth + U(4), i / Columns * RowHeight + AutoScrollPosition.Y + U(3),
                    Math.Max(1, CellWidth - U(10)), Math.Max(1, RowHeight - U(chips ? 7 : 29)));
                if (chips)
                {
                    using (var brush = new SolidBrush(Color.FromArgb(236, 243, 251))) g.FillRectangle(brush, rect);
                    TextRenderer.DrawText(g, "第 " + page + " 页 ×", Font, rect, blue, flags);
                }
                else
                {
                    Bitmap bmp;
                    bool ready = cache.TryGetValue(page, out bmp);
                    if (bmp != null)
                    {
                        double ratio = Math.Min((double)rect.Width / bmp.Width, (double)rect.Height / bmp.Height);
                        int w = (int)(bmp.Width * ratio), h = (int)(bmp.Height * ratio);
                        g.DrawImage(bmp, rect.X + (rect.Width - w) / 2, rect.Y + (rect.Height - h) / 2, w, h);
                    }
                    else TextRenderer.DrawText(g, ready || loadingStopped ? "缩略图不可用" : "第 " + page + " 页", Font, rect, Color.SlateGray, flags);
                    using (var pen = new Pen(picked ? accent : Color.FromArgb(195, 209, 223), picked ? U(2) : 1)) g.DrawRectangle(pen, rect);
                    if (picked)
                    {
                        var mark = new Rectangle(rect.Right - U(19), rect.Top, U(19), U(18));
                        using (var brush = new SolidBrush(accent)) g.FillRectangle(brush, mark);
                        TextRenderer.DrawText(g, "✓", Font, mark, Color.White, flags);
                    }
                    TextRenderer.DrawText(g, page + (hidden.Contains(page) ? "  隐藏" : ""), Font,
                        new Rectangle(rect.Left, rect.Bottom + 1, rect.Width, U(22)), picked ? accent : ForeColor, flags);
                }
                if (Focused && focusPage == page) ControlPaint.DrawFocusRectangle(g, Rectangle.Inflate(rect, 3, 3));
            }
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                timer.Dispose();
                foreach (var bmp in cache.Values) if (bmp != null) bmp.Dispose();
                cache.Clear();
            }
            base.Dispose(disposing);
        }
    }

    internal sealed class PagePicker : ExportDialog
    {
        private readonly PageSelection draft;
        private readonly int[] all;
        private readonly HashSet<int> hidden;
        private readonly TextBox input, jump;
        private readonly CheckBox only;
        private readonly Label advice, count, removeHint;
        private readonly SlideGrid grid, tokens;
        private readonly Button apply;
        private bool syncing;
        public string Result { get { return draft.Text; } }

        public PagePicker(int total, IList<int> initial, HashSet<int> hiddenPages, Func<int, Bitmap> loader)
            : base("指定页码     共 " + total + " 页", 680, total <= 3 ? 452 : total == 4 ? 424 : 542, 612, 420)
        {
            SuspendLayout();
            int w = (int)(ClientSize.Width / ScaleFactor), h = (int)(ClientSize.Height / ScaleFactor);
            const AnchorStyles wide = AnchorStyles.Left | AnchorStyles.Right;
            const AnchorStyles right = AnchorStyles.Top | AnchorStyles.Right;
            draft = new PageSelection(total, initial);
            all = Enumerable.Range(1, total).ToArray(); hidden = hiddenPages;
            string single = Math.Min(total, 3).ToString();
            string span = total >= 5 ? "2-5" : "1-" + total;
            string mixed = total >= 5 ? "1,3-5" : total == 4 ? "1,3-4" : "1,3";
            string example = total < 2 ? single : total == 2 ? span : mixed;
            Caption("页码", 18, 13, 38, 30, true);
            input = Add(new TextBox { AccessibleName = "页码，例如 " + example, MaxLength = 32767 }, 60, 17, w - 168, 28, wide | AnchorStyles.Top);
            ActionButton("恢复原选择", w - 103, 15, 92, () => { draft.Restore(); Sync(); }, link:true).Anchor = right;
            Caption("填写示例", 18, 48, 58, 26);
            Example("单页  " + single, single, 78, 68);
            if (total >= 2) Example("连续  " + span, span, 152, 82);
            if (total >= 3) Example((total == 3 ? "间隔  " : "混合  ") + mixed, mixed, 240, 94);
            var syntax = Caption("逗号表示“和”，短横线表示“到”", w - 260, 48, 242, 26);
            syntax.Anchor = right;
            syntax.TextAlign = ContentAlignment.MiddleRight;
            Add(new Panel { BackColor = Color.FromArgb(219, 228, 236) }, 18, 106, w - 36, 1, wide | AnchorStyles.Top);
            advice = Caption("", 18, 78, w - 34, 25);
            advice.Anchor = wide | AnchorStyles.Top;
            ActionButton("全选", 12, 113, 43, () => { draft.All(); Sync(); }, link:true);
            ActionButton("反选", 55, 113, 43, () => { draft.Invert(); Sync(); }, link:true);
            ActionButton("清空", 98, 113, 43, () => { draft.Clear(); Sync(); }, link:true);
            only = Add(new CheckBox { Text = "仅看已选" }, 152, 113, 105, 26);
            Caption("跳至", w - 156, 113, 36, 26).Anchor = right;
            jump = Add(new TextBox { Text = initial.FirstOrDefault().ToString(), AccessibleName = "定位页码" }, w - 118, 114, 54, 26, right);
            ActionButton("定位", w - 60, 112, 46, Jump, link:true).Anchor = right;
            grid = Add(new SlideGrid(ScaleFactor, hidden, loader, total), 14, 147, w - 28, h - 300, wide | AnchorStyles.Top | AnchorStyles.Bottom);
            count = Caption("", 18, h - 144, w - 192, 26, true);
            count.Anchor = wide | AnchorStyles.Bottom;
            removeHint = Caption("点击 × 移除单页", w - 142, h - 144, 126, 26);
            removeHint.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            removeHint.TextAlign = ContentAlignment.MiddleRight;
            tokens = Add(new SlideGrid(ScaleFactor, hidden, null), 14, h - 117, w - 28, 53, wide | AnchorStyles.Bottom);
            apply = ActionButton("选定页码", 0, 0, 100, () => { if (draft.CanApply) DialogResult = DialogResult.OK; }, true);
            Footer("按住 Shift 可连续选页", apply);
            grid.Choose = (page, shift) => { draft.Toggle(page, shift); Sync(); };
            tokens.Choose = (page, shift) => { draft.Remove(page); Sync(); };
            input.TextChanged += (s, e) => { if (!syncing) { draft.Edit(input.Text); Sync(false); } };
            only.CheckedChanged += (s, e) => Sync(false);

            Shown += (s, e) => { if (draft.Pages.Length != 0) grid.Locate(draft.Pages[0]); input.Focus(); input.SelectAll(); };
            Sync();
            ResumeLayout();
            ClientSizeChanged += (s, e) => LayoutSelection(draft.Pages.Length);
        }

        private void Example(string title, string value, int left, int width)
        {
            var b = ActionButton(title, left, 48, width, () => { input.Text = value; input.Focus(); input.SelectAll(); }, link:true);
            b.BackColor = Tint;
        }
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Enter && jump.Focused) { Jump(); return true; }
            return base.ProcessCmdKey(ref msg, keyData);
        }
        private void Jump()
        {
            int page;
            if (!int.TryParse(jump.Text, out page) || page < 1 || page > all.Length)
            {
                jump.SelectAll(); jump.Focus(); advice.ForeColor = Accent;
                advice.Text = "定位页码应在 1 至 " + all.Length + " 之间。"; return;
            }
            if (only.Checked && !draft.Pages.Contains(page)) only.Checked = false;
            Sync(false); grid.Locate(page);
        }
        private void Sync(bool updateInput = true)
        {
            if (updateInput)
            {
                syncing = true;
                input.Text = draft.Text;
                syncing = false;
            }
            advice.Text = draft.Feedback;
            advice.ForeColor = !draft.CanApply && input.Text.Trim().Length > 0 ? Accent : Muted;
            int n = draft.Pages.Length, hiddenCount = draft.Pages.Count(hidden.Contains);
            LayoutSelection(n);
            count.Text = (draft.CanApply || n == 0 ? "已选 " : "暂存 ") + n + " 页" + (hiddenCount == 0 ? "" : "     含 " + hiddenCount + " 张隐藏页");
            apply.Text = draft.CanApply ? "选定 " + n + " 页" : "选定页码";
            apply.Enabled = draft.CanApply;
            grid.Display(only.Checked ? draft.Pages : all, draft.Pages);
            tokens.Display(draft.Pages, draft.Pages);
        }

        private void LayoutSelection(int n)
        {
            int extra = n > Math.Max(1, tokens.ClientSize.Width / U(86)) ? U(18) : 0;
            tokens.Height = U(53) + extra;
            tokens.Top = ClientSize.Height - U(117) - extra;
            count.Top = removeHint.Top = ClientSize.Height - U(144) - extra;
            grid.Height = Math.Max(U(80), ClientSize.Height - U(300) - extra);
        }
    }
}
