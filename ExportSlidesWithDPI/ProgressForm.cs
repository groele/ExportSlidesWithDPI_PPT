using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;
using ExportSlidesWithDPIDoing.UI;

namespace ExportSlidesWithDPIDoing
{
    public class ProgressForm : Form
    {
        private static readonly Color AccentRed = Color.FromArgb(196, 62, 28);         // #C43E1C
        private static readonly Color AccentRedLight = Color.FromArgb(216, 75, 40);    // #D84B28
        private static readonly Color EmeraldGreen = Color.FromArgb(16, 124, 65);      // #107C41
        private static readonly Color EmeraldGreenLight = Color.FromArgb(24, 150, 80); // #189650
        private static readonly Color TitleColor = Color.FromArgb(32, 31, 30);         // #201F1E
        private static readonly Color SecondaryTextColor = Color.FromArgb(96, 94, 92); // #605E5C
        private static readonly Color TrackFillColor = Color.FromArgb(243, 242, 241);  // #F3F2F1
        private static readonly Color TrackBorderColor = Color.FromArgb(225, 223, 221);// #E1DFDD

        private Font baseFont;
        private Font titleFont;
        private Font percentFont;
        private Bitmap headerIcon;

        private FluentSmoothProgressBar smoothBar;
        private Label titleLabel;
        private Label percentLabel;
        private Label statusLabel;

        private int totalSlides;
        private int currentProgress;
        private bool forceClose;

        public bool CancelRequested { get; private set; }

        public void ForceClose()
        {
            forceClose = true;
            Close();
        }

        public void ResetProgress()
        {
            if (IsDisposed)
                return;
            currentProgress = 0;
            if (smoothBar != null)
                smoothBar.ProgressFraction = 0f;
            if (percentLabel != null)
            {
                percentLabel.Text = "0%";
                percentLabel.ForeColor = AccentRed;
            }
            if (titleLabel != null)
                titleLabel.Text = "裁切未完成，改为导出未裁切矢量...";
            if (statusLabel != null)
                statusLabel.Text = "正在重新导出...";
            Refresh();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!forceClose && e.CloseReason == CloseReason.UserClosing)
            {
                CancelRequested = true;
                e.Cancel = true;
                Hide();
                return;
            }

            base.OnFormClosing(e);
        }

        public int TotalSlides
        {
            get { return totalSlides; }
            set
            {
                totalSlides = Math.Max(0, value);
                if (!IsDisposed && currentProgress == 0 && statusLabel != null)
                {
                    statusLabel.Text = totalSlides > 0
                        ? string.Format(CultureInfo.InvariantCulture, "正在准备导出（共 {0} 页）...", totalSlides)
                        : "准备导出...";
                }
            }
        }

        public ProgressForm()
        {
            InitializeComponents();
        }

        private void InitializeComponents()
        {
            baseFont = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            titleFont = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold, GraphicsUnit.Point);
            percentFont = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold, GraphicsUnit.Point);
            headerIcon = FluentIconRenderer.CreateExportIcon();

            AutoScaleMode = AutoScaleMode.None;
            Text = "导出进度";
            BackColor = Color.White;
            Font = baseFont;
            FormBorderStyle = FormBorderStyle.FixedToolWindow;
            StartPosition = FormStartPosition.Manual;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowIcon = false;
            ShowInTaskbar = false;
            TopMost = true;

            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.UserPaint,
                true);

            float dpi = 1.0f;
            using (Graphics g = CreateGraphics())
            {
                dpi = g.DpiX > 0f ? (g.DpiX / 96f) : 1.0f;
            }

            int clientWidth = S(420, dpi);
            int padX = S(22, dpi);
            int contentWidth = clientWidth - padX * 2;
            int accentHeight = Math.Max(4, S(4, dpi));

            Panel accentBar = new Panel
            {
                Location = new Point(0, 0),
                Size = new Size(clientWidth, accentHeight),
                BackColor = AccentRed,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            Controls.Add(accentBar);

            int headerTop = accentHeight + S(16, dpi);
            int iconSize = S(28, dpi);

            ProgressIconBox iconBox = new ProgressIconBox(headerIcon)
            {
                Location = new Point(padX, headerTop),
                Size = new Size(iconSize, iconSize)
            };
            Controls.Add(iconBox);

            int percentWidth = S(64, dpi);
            int titleX = padX + iconSize + S(10, dpi);
            int titleWidth = Math.Max(S(120, dpi), contentWidth - iconSize - S(10, dpi) - percentWidth);
            int headerLineHeight = Math.Max(iconSize, TextRenderer.MeasureText("正在导出", titleFont).Height + S(2, dpi));

            titleLabel = new Label
            {
                Location = new Point(titleX, headerTop),
                Size = new Size(titleWidth, headerLineHeight),
                Font = titleFont,
                ForeColor = TitleColor,
                BackColor = Color.White,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "正在导出科研图件..."
            };
            Controls.Add(titleLabel);

            percentLabel = new Label
            {
                Location = new Point(padX + contentWidth - percentWidth, headerTop),
                Size = new Size(percentWidth, headerLineHeight),
                Font = percentFont,
                ForeColor = AccentRed,
                BackColor = Color.White,
                TextAlign = ContentAlignment.MiddleRight,
                Text = "0%"
            };
            Controls.Add(percentLabel);

            int barTop = headerTop + headerLineHeight + S(14, dpi);
            int barHeight = Math.Max(8, S(10, dpi));

            smoothBar = new FluentSmoothProgressBar
            {
                Location = new Point(padX, barTop),
                Size = new Size(contentWidth, barHeight)
            };
            Controls.Add(smoothBar);

            int statusTop = smoothBar.Bottom + S(10, dpi);
            int statusHeight = Math.Max(S(22, dpi), TextRenderer.MeasureText("准备导出", baseFont).Height + S(4, dpi));

            statusLabel = new Label
            {
                Location = new Point(padX, statusTop),
                Size = new Size(contentWidth, statusHeight),
                Font = baseFont,
                ForeColor = SecondaryTextColor,
                BackColor = Color.White,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "准备导出..."
            };
            Controls.Add(statusLabel);

            ClientSize = new Size(clientWidth, statusLabel.Bottom + S(18, dpi));
            PlaceBottomRight();
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            PlaceBottomRight();
            Refresh();
        }

        /// <summary>
        /// Dock near the bottom-right of the working area so the slide canvas stays visible.
        /// </summary>
        private void PlaceBottomRight()
        {
            Rectangle wa = Screen.FromPoint(Cursor.Position).WorkingArea;
            int margin = 16;
            Location = new Point(
                wa.Right - Width - margin,
                wa.Bottom - Height - margin);
        }

        /// <summary>
        /// Flash a completed state before the host closes the form.
        /// </summary>
        public void ShowCompleted(string message)
        {
            if (IsDisposed)
                return;

            if (InvokeRequired)
            {
                BeginInvoke(new Action<string>(ShowCompleted), message);
                return;
            }

            titleLabel.Text = "导出完成";
            percentLabel.Text = "100%";
            percentLabel.ForeColor = EmeraldGreen;
            statusLabel.Text = string.IsNullOrEmpty(message) ? "已写入输出目录" : message;
            if (smoothBar != null)
                smoothBar.ProgressFraction = 1f;
            Refresh();
        }

        public void UpdateProgress()
        {
            if (IsDisposed || totalSlides <= 0)
                return;

            currentProgress++;
            int safeCurrent = Math.Min(currentProgress, totalSlides);
            float fraction = Math.Max(0f, Math.Min(1f, (float)safeCurrent / totalSlides));
            int percentage = Math.Min(100, (int)Math.Round(fraction * 100f));

            smoothBar.ProgressFraction = fraction;
            percentLabel.Text = string.Format(CultureInfo.InvariantCulture, "{0}%", percentage);
            percentLabel.ForeColor = (percentage >= 100) ? EmeraldGreen : AccentRed;

            if (percentage >= 100)
            {
                titleLabel.Text = "导出完成，正在收尾...";
                statusLabel.Text = string.Format(
                    CultureInfo.InvariantCulture,
                    "已完成 {0}/{1} ({2}%)",
                    safeCurrent,
                    totalSlides,
                    percentage);
            }
            else
            {
                titleLabel.Text = "正在导出科研图件...";
                statusLabel.Text = string.Format(
                    CultureInfo.InvariantCulture,
                    "正在导出... {0}/{1} ({2}%)",
                    safeCurrent,
                    totalSlides,
                    percentage);
            }

            Refresh();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (headerIcon != null)
                {
                    headerIcon.Dispose();
                    headerIcon = null;
                }
                if (baseFont != null)
                {
                    baseFont.Dispose();
                    baseFont = null;
                }
                if (titleFont != null)
                {
                    titleFont.Dispose();
                    titleFont = null;
                }
                if (percentFont != null)
                {
                    percentFont.Dispose();
                    percentFont = null;
                }
            }
            base.Dispose(disposing);
        }

        private static int S(int logicalPixels, float dpiScale)
        {
            return (int)Math.Round(logicalPixels * dpiScale);
        }

        private sealed class ProgressIconBox : Control
        {
            private readonly Bitmap icon;

            public ProgressIconBox(Bitmap bitmap)
            {
                icon = bitmap;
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
                if (icon == null)
                    return;

                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                e.Graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                e.Graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                e.Graphics.DrawImage(icon, new Rectangle(0, 0, Width, Height));
            }
        }

        private sealed class FluentSmoothProgressBar : Control
        {
            private float progressFraction;

            public float ProgressFraction
            {
                get { return progressFraction; }
                set
                {
                    float clamped = Math.Max(0f, Math.Min(1f, value));
                    if (Math.Abs(progressFraction - clamped) > 0.0005f)
                    {
                        progressFraction = clamped;
                        Invalidate();
                    }
                }
            }

            public FluentSmoothProgressBar()
            {
                SetStyle(
                    ControlStyles.UserPaint |
                    ControlStyles.AllPaintingInWmPaint |
                    ControlStyles.OptimizedDoubleBuffer |
                    ControlStyles.ResizeRedraw,
                    true);
                BackColor = Color.White;
                TabStop = false;
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                if (Width <= 2 || Height <= 2)
                    return;

                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;

                RectangleF trackBounds = new RectangleF(0.5f, 0.5f, Width - 1.0f, Height - 1.0f);
                float radius = trackBounds.Height * 0.5f;

                using (GraphicsPath trackPath = CreatePillPath(trackBounds, radius))
                {
                    using (SolidBrush trackBrush = new SolidBrush(TrackFillColor))
                    {
                        g.FillPath(trackBrush, trackPath);
                    }

                    if (progressFraction > 0.001f)
                    {
                        float rawFillWidth = trackBounds.Width * progressFraction;
                        float drawWidth = Math.Max(trackBounds.Height * 0.65f, rawFillWidth);
                        RectangleF fillBounds = new RectangleF(trackBounds.X, trackBounds.Y, Math.Min(trackBounds.Width, drawWidth), trackBounds.Height);

                        bool isComplete = progressFraction >= 0.999f;
                        Color c1 = isComplete ? EmeraldGreen : AccentRed;
                        Color c2 = isComplete ? EmeraldGreenLight : AccentRedLight;

                        GraphicsState state = g.Save();
                        try
                        {
                            g.SetClip(trackPath);
                            using (GraphicsPath fillPath = CreatePillPath(fillBounds, radius))
                            using (LinearGradientBrush fillBrush = new LinearGradientBrush(
                                fillBounds,
                                c1,
                                c2,
                                LinearGradientMode.Horizontal))
                            {
                                fillBrush.WrapMode = WrapMode.TileFlipXY;
                                g.FillPath(fillBrush, fillPath);
                            }
                        }
                        finally
                        {
                            g.Restore(state);
                        }
                    }

                    using (Pen borderPen = new Pen(TrackBorderColor, 1.0f))
                    {
                        g.DrawPath(borderPen, trackPath);
                    }
                }
            }

            private static GraphicsPath CreatePillPath(RectangleF bounds, float radius)
            {
                GraphicsPath path = new GraphicsPath();
                float diameter = Math.Min(radius * 2f, Math.Min(bounds.Width, bounds.Height));
                if (diameter <= 0.5f)
                {
                    path.AddRectangle(bounds);
                    path.CloseFigure();
                    return path;
                }

                RectangleF arc = new RectangleF(bounds.Location, new SizeF(diameter, diameter));
                path.AddArc(arc, 180f, 90f);
                arc.X = bounds.Right - diameter;
                path.AddArc(arc, 270f, 90f);
                arc.Y = bounds.Bottom - diameter;
                path.AddArc(arc, 0f, 90f);
                arc.X = bounds.Left;
                path.AddArc(arc, 90f, 90f);
                path.CloseFigure();
                return path;
            }
        }
    }
}
