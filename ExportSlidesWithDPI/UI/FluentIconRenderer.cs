using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;

namespace ExportSlidesWithDPIDoing.UI
{
    /// <summary>
    /// Pure GDI+ Office 365 Fluent-style icon generator returning crisp 32bpp ARGB transparent Bitmaps.
    /// </summary>
    public static class FluentIconRenderer
    {
        private static readonly Color PowerPointAccent = Color.FromArgb(196, 62, 28);     // #C43E1C
        private static readonly Color PowerPointSoftFill = Color.FromArgb(252, 236, 232); // #FCECE8
        private static readonly Color PowerPointSoftBar = Color.FromArgb(230, 142, 118);  // #E68E76
        private static readonly Color OfficeBlue = Color.FromArgb(43, 87, 154);           // #2B579A
        private static readonly Color OfficeBlueSoftFill = Color.FromArgb(239, 244, 250); // #EFF4FA
        private static readonly Color FolderGoldDark = Color.FromArgb(232, 163, 37);      // #E8A325
        private static readonly Color FolderGoldLight = Color.FromArgb(245, 186, 69);     // #F5BA45
        private static readonly Color FolderGoldTop = Color.FromArgb(250, 208, 97);       // #FAD061
        private static readonly Color FolderBorder = Color.FromArgb(198, 133, 18);        // #C68512
        private static readonly Color EmeraldGreen = Color.FromArgb(16, 124, 65);         // #107C41
        private static readonly Color EmeraldSoftFill = Color.FromArgb(235, 247, 240);    // #EBF7F0
        private static readonly Color NeutralSlate = Color.FromArgb(72, 70, 68);          // #484644
        private static readonly Color FrameBorder = Color.FromArgb(96, 94, 92);           // #605E5C
        private static readonly Color SubtleLine = Color.FromArgb(200, 198, 196);         // #C8C6C4
        private static readonly Color SoftNeutralFill = Color.FromArgb(243, 242, 241);    // #F3F2F1

        /// <summary>
        /// 64x64: Crisp white slide rectangle with subtle border + #C43E1C bold downward/outward export arrow badge in bottom-right.
        /// </summary>
        public static Bitmap CreateExportIcon()
        {
            Bitmap bmp = CreateCanvas(64);
            try
            {
                using (Graphics g = CreateHighQualityGraphics(bmp))
                {
                    RectangleF shadowRect = new RectangleF(7f, 11.5f, 44f, 34f);
                    using (GraphicsPath shadowPath = CreateRoundedRect(shadowRect, 4.5f))
                    using (SolidBrush shadowBrush = new SolidBrush(Color.FromArgb(20, 0, 0, 0)))
                    {
                        g.FillPath(shadowBrush, shadowPath);
                    }

                    RectangleF slideRect = new RectangleF(6f, 9.5f, 44f, 34f);
                    using (GraphicsPath slidePath = CreateRoundedRect(slideRect, 4.5f))
                    {
                        using (SolidBrush whiteBrush = new SolidBrush(Color.White))
                        {
                            g.FillPath(whiteBrush, slidePath);
                        }

                        GraphicsState state = g.Save();
                        try
                        {
                            g.SetClip(slidePath);
                            using (SolidBrush headerBrush = new SolidBrush(PowerPointSoftFill))
                            {
                                g.FillRectangle(headerBrush, 6f, 9.5f, 44f, 8.5f);
                            }
                            using (Pen headerLinePen = CreateRoundedPen( Color.FromArgb(242, 205, 195), 1.4f))
                            {
                                g.DrawLine(headerLinePen, 6f, 18f, 50f, 18f);
                            }
                        }
                        finally
                        {
                            g.Restore(state);
                        }

                        // Mini scientific figure bars & lines inside slide
                        using (SolidBrush bar1 = new SolidBrush(PowerPointSoftBar))
                        using (SolidBrush bar2 = new SolidBrush(Color.FromArgb(215, 96, 66)))
                        {
                            g.FillRectangle(bar1, 12.5f, 29f, 4.2f, 8.5f);
                            g.FillRectangle(bar2, 19.0f, 24f, 4.2f, 13.5f);
                            g.FillRectangle(bar1, 25.5f, 26.5f, 4.2f, 11f);
                        }

                        using (Pen contentPen = CreateRoundedPen(SubtleLine, 2.0f))
                        {
                            g.DrawLine(contentPen, 33.5f, 24.5f, 43.5f, 24.5f);
                            g.DrawLine(contentPen, 33.5f, 30.0f, 41.0f, 30.0f);
                        }

                        using (Pen borderPen = CreateRoundedPen(FrameBorder, 2.2f))
                        {
                            g.DrawPath(borderPen, slidePath);
                        }

                        // Mask slide border cleanly under badge without spilling white outside slidePath
                        GraphicsState badgeCutState = g.Save();
                        try
                        {
                            g.SetClip(slidePath);
                            using (SolidBrush innerHaloBrush = new SolidBrush(Color.White))
                            {
                                g.FillEllipse(innerHaloBrush, 31.5f, 31.0f, 30.0f, 30.0f);
                            }
                        }
                        finally
                        {
                            g.Restore(badgeCutState);
                        }
                    }

                    using (SolidBrush badgeBrush = new SolidBrush(PowerPointAccent))
                    {
                        g.FillEllipse(badgeBrush, 34.0f, 33.5f, 25.0f, 25.0f);
                    }

                    using (Pen arrowPen = CreateRoundedPen(Color.White, 2.5f))
                    {
                        g.DrawLine(arrowPen, 46.5f, 38.5f, 46.5f, 48.8f);
                        PointF[] chevron = new PointF[]
                        {
                            new PointF(42.2f, 44.8f),
                            new PointF(46.5f, 49.2f),
                            new PointF(50.8f, 44.8f)
                        };
                        g.DrawLines(arrowPen, chevron);
                    }

                    using (Pen trayPen = CreateRoundedPen(Color.White, 2.2f))
                    {
                        g.DrawLine(trayPen, 41.8f, 53.0f, 51.2f, 53.0f);
                    }
                }
                return bmp;
            }
            catch
            {
                bmp.Dispose();
                throw;
            }
        }

        /// <summary>
        /// 64x64: Clean document/slide page with #2B579A save/pen badge.
        /// </summary>
        public static Bitmap CreateSaveAsIcon()
        {
            Bitmap bmp = CreateCanvas(64);
            try
            {
                using (Graphics g = CreateHighQualityGraphics(bmp))
                {
                    using (GraphicsPath shadowPath = CreateFoldedPagePath(10f, 7.5f, 36f, 46f, 10.5f))
                    using (SolidBrush shadowBrush = new SolidBrush(Color.FromArgb(18, 0, 0, 0)))
                    {
                        g.FillPath(shadowBrush, shadowPath);
                    }

                    using (GraphicsPath pagePath = CreateFoldedPagePath(8.5f, 6f, 36f, 46f, 10.5f))
                    {
                        using (SolidBrush whiteBrush = new SolidBrush(Color.White))
                        {
                            g.FillPath(whiteBrush, pagePath);
                        }

                        // Folded corner flap
                        PointF[] flap = new PointF[]
                        {
                            new PointF(34f, 6f),
                            new PointF(34f, 16.5f),
                            new PointF(44.5f, 16.5f)
                        };
                        using (SolidBrush flapBrush = new SolidBrush(OfficeBlueSoftFill))
                        {
                            g.FillPolygon(flapBrush, flap);
                        }

                        // Subtle content lines inside document page
                        using (Pen accentLinePen = CreateRoundedPen(Color.FromArgb(170, 43, 87, 154), 2.2f))
                        using (Pen neutralLinePen = CreateRoundedPen(SubtleLine, 2.0f))
                        {
                            g.DrawLine(accentLinePen, 15f, 22f, 29f, 22f);
                            g.DrawLine(neutralLinePen, 15f, 29f, 36f, 29f);
                            g.DrawLine(neutralLinePen, 15f, 36f, 30f, 36f);
                            g.DrawLine(neutralLinePen, 15f, 43f, 25f, 43f);
                        }

                        using (Pen flapPen = CreateRoundedPen(FrameBorder, 2.0f))
                        {
                            g.DrawLines(flapPen, flap);
                        }

                        using (Pen borderPen = CreateRoundedPen(FrameBorder, 2.2f))
                        {
                            g.DrawPath(borderPen, pagePath);
                        }

                        // Mask page border cleanly under badge without spilling white outside pagePath
                        GraphicsState badgeCutState = g.Save();
                        try
                        {
                            g.SetClip(pagePath);
                            using (SolidBrush innerHaloBrush = new SolidBrush(Color.White))
                            {
                                g.FillEllipse(innerHaloBrush, 31.5f, 31.0f, 30.0f, 30.0f);
                            }
                        }
                        finally
                        {
                            g.Restore(badgeCutState);
                        }
                    }

                    using (SolidBrush badgeBrush = new SolidBrush(OfficeBlue))
                    {
                        g.FillEllipse(badgeBrush, 34.0f, 33.5f, 25.0f, 25.0f);
                    }

                    // Crisp white stylus/pen glyph + save underline inside badge
                    using (Pen penGlyph = CreateRoundedPen(Color.White, 2.1f))
                    {
                        PointF[] penBody = new PointF[]
                        {
                            new PointF(49.2f, 39.2f),
                            new PointF(52.4f, 42.4f),
                            new PointF(44.2f, 50.6f),
                            new PointF(40.2f, 51.4f),
                            new PointF(41.0f, 47.4f),
                            new PointF(49.2f, 39.2f)
                        };
                        g.DrawLines(penGlyph, penBody);
                        g.DrawLine(penGlyph, 47.2f, 41.2f, 50.4f, 44.4f);
                        g.DrawLine(penGlyph, 46.8f, 52.2f, 52.5f, 52.2f);
                    }
                }
                return bmp;
            }
            catch
            {
                bmp.Dispose();
                throw;
            }
        }

        /// <summary>
        /// 64x64: Clean Fluent #E8A325 / #F5BA45 folder tab &amp; body.
        /// </summary>
        public static Bitmap CreateFolderIcon()
        {
            Bitmap bmp = CreateCanvas(64);
            try
            {
                using (Graphics g = CreateHighQualityGraphics(bmp))
                {
                    RectangleF shadowRect = new RectangleF(7f, 16f, 51f, 37f);
                    using (GraphicsPath shadowPath = CreateRoundedRect(shadowRect, 4.5f))
                    using (SolidBrush shadowBrush = new SolidBrush(Color.FromArgb(20, 0, 0, 0)))
                    {
                        g.FillPath(shadowBrush, shadowPath);
                    }

                    // Back folder plate with top-left tab
                    using (GraphicsPath backPath = CreateFolderBackPath(6f, 12.5f, 52f, 39f, 19f, 5.5f, 4.5f))
                    {
                        using (SolidBrush backBrush = new SolidBrush(FolderGoldDark))
                        {
                            g.FillPath(backBrush, backPath);
                        }
                        using (Pen backPen = CreateRoundedPen(FolderBorder, 1.8f))
                        {
                            g.DrawPath(backPen, backPath);
                        }
                    }

                    // Crisp white paper sheet peeking above front pocket
                    RectangleF sheetRect = new RectangleF(11f, 19.5f, 42f, 12f);
                    using (GraphicsPath sheetPath = CreateRoundedRect(sheetRect, 2.5f))
                    using (SolidBrush sheetBrush = new SolidBrush(Color.White))
                    using (Pen sheetPen = CreateRoundedPen(Color.FromArgb(225, 223, 221), 1.3f))
                    {
                        g.FillPath(sheetBrush, sheetPath);
                        g.DrawPath(sheetPen, sheetPath);
                    }

                    // Front folder pocket body
                    RectangleF frontRect = new RectangleF(6f, 24f, 52f, 28f);
                    using (GraphicsPath frontPath = CreateRoundedRect(frontRect, 4.5f))
                    {
                        using (LinearGradientBrush frontBrush = new LinearGradientBrush(
                            frontRect,
                            FolderGoldTop,
                            FolderGoldDark,
                            LinearGradientMode.Vertical))
                        {
                            frontBrush.WrapMode = WrapMode.TileFlipXY;
                            ColorBlend blend = new ColorBlend(3);
                            blend.Colors = new Color[] { FolderGoldTop, FolderGoldLight, FolderGoldDark };
                            blend.Positions = new float[] { 0f, 0.45f, 1f };
                            frontBrush.InterpolationColors = blend;
                            g.FillPath(frontBrush, frontPath);
                        }

                        using (Pen highlightPen = CreateRoundedPen(Color.FromArgb(135, 255, 255, 255), 1.5f))
                        {
                            g.DrawLine(highlightPen, 10.5f, 25.8f, 53.5f, 25.8f);
                        }

                        using (Pen frontPen = CreateRoundedPen(FolderBorder, 2.0f))
                        {
                            g.DrawPath(frontPen, frontPath);
                        }
                    }
                }
                return bmp;
            }
            catch
            {
                bmp.Dispose();
                throw;
            }
        }

        /// <summary>
        /// 64x64: Clean slide bounding frame with #107C41 measurement ticks / dimension arrows.
        /// </summary>
        public static Bitmap CreateInspectRulerIcon()
        {
            Bitmap bmp = CreateCanvas(64);
            try
            {
                using (Graphics g = CreateHighQualityGraphics(bmp))
                {
                    // Slide bounding frame
                    RectangleF frameRect = new RectangleF(17.5f, 9f, 39.5f, 31.5f);
                    using (GraphicsPath framePath = CreateRoundedRect(frameRect, 3.8f))
                    {
                        using (SolidBrush whiteBrush = new SolidBrush(Color.White))
                        {
                            g.FillPath(whiteBrush, framePath);
                        }

                        // Soft inner figure bounding box
                        RectangleF innerBox = new RectangleF(23.5f, 14.8f, 27.5f, 19.8f);
                        using (SolidBrush innerBrush = new SolidBrush(EmeraldSoftFill))
                        {
                            g.FillRectangle(innerBrush, innerBox);
                        }

                        using (Pen innerDashPen = new Pen(Color.FromArgb(140, 16, 124, 65), 1.4f))
                        {
                            innerDashPen.DashStyle = DashStyle.Dash;
                            innerDashPen.DashPattern = new float[] { 2.5f, 2.0f };
                            g.DrawRectangle(innerDashPen, innerBox.X, innerBox.Y, innerBox.Width, innerBox.Height);
                        }

                        // Corner crop L-ticks inside bounding box
                        using (Pen cornerPen = CreateRoundedPen(EmeraldGreen, 2.0f))
                        {
                            float cl = 4.2f;
                            g.DrawLines(cornerPen, new PointF[] { new PointF(innerBox.Left, innerBox.Top + cl), new PointF(innerBox.Left, innerBox.Top), new PointF(innerBox.Left + cl, innerBox.Top) });
                            g.DrawLines(cornerPen, new PointF[] { new PointF(innerBox.Right - cl, innerBox.Top), new PointF(innerBox.Right, innerBox.Top), new PointF(innerBox.Right, innerBox.Top + cl) });
                            g.DrawLines(cornerPen, new PointF[] { new PointF(innerBox.Left, innerBox.Bottom - cl), new PointF(innerBox.Left, innerBox.Bottom), new PointF(innerBox.Left + cl, innerBox.Bottom) });
                            g.DrawLines(cornerPen, new PointF[] { new PointF(innerBox.Right - cl, innerBox.Bottom), new PointF(innerBox.Right, innerBox.Bottom), new PointF(innerBox.Right, innerBox.Bottom - cl) });
                        }

                        using (Pen borderPen = CreateRoundedPen(NeutralSlate, 2.2f))
                        {
                            g.DrawPath(borderPen, framePath);
                        }
                    }

                    // #107C41 Horizontal dimension arrow & end ticks below frame
                    using (Pen dimPen = CreateRoundedPen(EmeraldGreen, 2.2f))
                    using (Pen tickPen = CreateRoundedPen(EmeraldGreen, 2.0f))
                    {
                        float hy = 50.5f;
                        float hx1 = 17.5f;
                        float hx2 = 57.0f;

                        g.DrawLine(tickPen, hx1, hy - 4.5f, hx1, hy + 4.5f);
                        g.DrawLine(tickPen, hx2, hy - 4.5f, hx2, hy + 4.5f);
                        g.DrawLine(dimPen, hx1 + 1.8f, hy, hx2 - 1.8f, hy);

                        g.DrawLines(dimPen, new PointF[]
                        {
                            new PointF(hx1 + 5.2f, hy - 3.4f),
                            new PointF(hx1 + 1.5f, hy),
                            new PointF(hx1 + 5.2f, hy + 3.4f)
                        });
                        g.DrawLines(dimPen, new PointF[]
                        {
                            new PointF(hx2 - 5.2f, hy - 3.4f),
                            new PointF(hx2 - 1.5f, hy),
                            new PointF(hx2 - 5.2f, hy + 3.4f)
                        });

                        // #107C41 Vertical dimension arrow & end ticks on left of frame
                        float vx = 8.5f;
                        float vy1 = 9.0f;
                        float vy2 = 40.5f;

                        g.DrawLine(tickPen, vx - 4.0f, vy1, vx + 4.0f, vy1);
                        g.DrawLine(tickPen, vx - 4.0f, vy2, vx + 4.0f, vy2);
                        g.DrawLine(dimPen, vx, vy1 + 1.8f, vx, vy2 - 1.8f);

                        g.DrawLines(dimPen, new PointF[]
                        {
                            new PointF(vx - 3.2f, vy1 + 5.0f),
                            new PointF(vx, vy1 + 1.4f),
                            new PointF(vx + 3.2f, vy1 + 5.0f)
                        });
                        g.DrawLines(dimPen, new PointF[]
                        {
                            new PointF(vx - 3.2f, vy2 - 5.0f),
                            new PointF(vx, vy2 - 1.4f),
                            new PointF(vx + 3.2f, vy2 - 5.0f)
                        });
                    }
                }
                return bmp;
            }
            catch
            {
                bmp.Dispose();
                throw;
            }
        }

        /// <summary>
        /// 32x32: Compact #E8A325 folder with small outward arrow.
        /// </summary>
        public static Bitmap CreateOpenFolderIcon()
        {
            Bitmap bmp = CreateCanvas(32);
            try
            {
                using (Graphics g = CreateHighQualityGraphics(bmp))
                {
                    using (GraphicsPath backPath = CreateFolderBackPath(3.0f, 6.2f, 23.5f, 19.0f, 9.0f, 2.8f, 2.4f))
                    {
                        using (SolidBrush backBrush = new SolidBrush(FolderGoldDark))
                        {
                            g.FillPath(backBrush, backPath);
                        }
                        using (Pen backPen = CreateRoundedPen(FolderBorder, 1.4f))
                        {
                            g.DrawPath(backPen, backPath);
                        }
                    }

                    PointF arrowStart = new PointF(18.2f, 26.2f);
                    PointF arrowTip = new PointF(27.8f, 16.6f);
                    PointF[] arrowHead = new PointF[]
                    {
                        new PointF(22.0f, 16.6f),
                        arrowTip,
                        new PointF(27.8f, 22.4f)
                    };

                    RectangleF frontRect = new RectangleF(3.0f, 11.8f, 23.5f, 13.8f);
                    using (GraphicsPath frontPath = CreateRoundedRect(frontRect, 2.4f))
                    {
                        using (LinearGradientBrush frontBrush = new LinearGradientBrush(
                            frontRect,
                            FolderGoldTop,
                            FolderGoldDark,
                            LinearGradientMode.Vertical))
                        {
                            frontBrush.WrapMode = WrapMode.TileFlipXY;
                            g.FillPath(frontBrush, frontPath);
                        }
                        using (Pen frontPen = CreateRoundedPen(FolderBorder, 1.5f))
                        {
                            g.DrawPath(frontPen, frontPath);
                        }

                        // Clip halo strictly to folder body so no white spills onto gray Ribbon background
                        GraphicsState clipState = g.Save();
                        try
                        {
                            g.SetClip(frontPath);
                            using (Pen innerHaloPen = CreateRoundedPen(Color.FromArgb(253, 244, 220), 4.4f))
                            {
                                g.DrawLine(innerHaloPen, arrowStart, arrowTip);
                                g.DrawLines(innerHaloPen, arrowHead);
                            }
                        }
                        finally
                        {
                            g.Restore(clipState);
                        }
                    }

                    using (Pen arrowPen = CreateRoundedPen(NeutralSlate, 2.1f))
                    {
                        g.DrawLine(arrowPen, arrowStart, arrowTip);
                        g.DrawLines(arrowPen, arrowHead);
                    }
                }
                return bmp;
            }
            catch
            {
                bmp.Dispose();
                throw;
            }
        }

        /// <summary>
        /// 32x32: Compact #2B579A open book / document lines icon.
        /// </summary>
        public static Bitmap CreateGuideIcon()
        {
            Bitmap bmp = CreateCanvas(32);
            try
            {
                using (Graphics g = CreateHighQualityGraphics(bmp))
                {
                    PointF[] leftPage = new PointF[]
                    {
                        new PointF(3.5f, 6.5f),
                        new PointF(16.0f, 8.8f),
                        new PointF(16.0f, 25.8f),
                        new PointF(3.5f, 23.5f)
                    };

                    PointF[] rightPage = new PointF[]
                    {
                        new PointF(28.5f, 6.5f),
                        new PointF(16.0f, 8.8f),
                        new PointF(16.0f, 25.8f),
                        new PointF(28.5f, 23.5f)
                    };

                    using (SolidBrush pageFill = new SolidBrush(OfficeBlueSoftFill))
                    {
                        g.FillPolygon(pageFill, leftPage);
                        g.FillPolygon(pageFill, rightPage);
                    }

                    using (Pen bookPen = CreateRoundedPen(OfficeBlue, 2.0f))
                    {
                        g.DrawPolygon(bookPen, leftPage);
                        g.DrawPolygon(bookPen, rightPage);
                    }

                    using (Pen linePen = CreateRoundedPen(OfficeBlue, 1.6f))
                    {
                        g.DrawLine(linePen, 6.8f, 12.6f, 12.8f, 13.7f);
                        g.DrawLine(linePen, 6.8f, 17.6f, 12.8f, 18.7f);

                        g.DrawLine(linePen, 25.2f, 12.6f, 19.2f, 13.7f);
                        g.DrawLine(linePen, 25.2f, 17.6f, 19.2f, 18.7f);
                    }
                }
                return bmp;
            }
            catch
            {
                bmp.Dispose();
                throw;
            }
        }

        /// <summary>
        /// 32x32: Compact #484644 circle with crisp 'i' info glyph.
        /// </summary>
        public static Bitmap CreateAboutIcon()
        {
            Bitmap bmp = CreateCanvas(32);
            try
            {
                using (Graphics g = CreateHighQualityGraphics(bmp))
                {
                    RectangleF circleRect = new RectangleF(4.0f, 4.0f, 24.0f, 24.0f);
                    using (SolidBrush fillBrush = new SolidBrush(SoftNeutralFill))
                    {
                        g.FillEllipse(fillBrush, circleRect);
                    }

                    using (Pen ringPen = CreateRoundedPen(NeutralSlate, 2.1f))
                    {
                        g.DrawEllipse(ringPen, circleRect);
                    }

                    using (SolidBrush dotBrush = new SolidBrush(NeutralSlate))
                    {
                        g.FillEllipse(dotBrush, 14.3f, 9.0f, 3.4f, 3.4f);
                    }

                    using (Pen stemPen = CreateRoundedPen(NeutralSlate, 2.4f))
                    {
                        g.DrawLine(stemPen, 16.0f, 15.2f, 16.0f, 22.2f);
                    }
                }
                return bmp;
            }
            catch
            {
                bmp.Dispose();
                throw;
            }
        }

        private static Bitmap CreateCanvas(int size)
        {
            Bitmap bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            bmp.SetResolution(96f, 96f);
            return bmp;
        }

        private static Graphics CreateHighQualityGraphics(Bitmap bmp)
        {
            Graphics g = Graphics.FromImage(bmp);
            g.Clear(Color.Transparent);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.CompositingQuality = CompositingQuality.HighQuality;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            return g;
        }

        private static Pen CreateRoundedPen(Color color, float width)
        {
            Pen pen = new Pen(color, width);
            pen.StartCap = LineCap.Round;
            pen.EndCap = LineCap.Round;
            pen.DashCap = DashCap.Round;
            pen.LineJoin = LineJoin.Round;
            return pen;
        }

        private static GraphicsPath CreateRoundedRect(RectangleF bounds, float radius)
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

        private static GraphicsPath CreateFoldedPagePath(float x, float y, float width, float height, float foldSize)
        {
            GraphicsPath path = new GraphicsPath();
            float r = 3.5f;
            float d = r * 2f;
            float right = x + width;
            float bottom = y + height;

            path.AddArc(x, y, d, d, 180f, 90f);
            path.AddLine(x + r, y, right - foldSize, y);
            path.AddLine(right - foldSize, y, right, y + foldSize);
            path.AddLine(right, y + foldSize, right, bottom - r);
            path.AddArc(right - d, bottom - d, d, d, 0f, 90f);
            path.AddLine(right - r, bottom, x + r, bottom);
            path.AddArc(x, bottom - d, d, d, 90f, 90f);
            path.CloseFigure();
            return path;
        }

        private static GraphicsPath CreateFolderBackPath(
            float x,
            float y,
            float width,
            float height,
            float tabWidth,
            float tabDrop,
            float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float d = Math.Max(1f, radius * 2f);
            float right = x + width;
            float bottom = y + height;
            float bodyTop = y + tabDrop;

            path.AddArc(x, y, d, d, 180f, 90f);
            path.AddLine(x + radius, y, x + tabWidth, y);
            path.AddLine(x + tabWidth, y, x + tabWidth + tabDrop * 0.95f, bodyTop);
            path.AddLine(x + tabWidth + tabDrop * 0.95f, bodyTop, right - radius, bodyTop);
            path.AddArc(right - d, bodyTop, d, d, 270f, 90f);
            path.AddLine(right, bodyTop + radius, right, bottom - radius);
            path.AddArc(right - d, bottom - d, d, d, 0f, 90f);
            path.AddLine(right - radius, bottom, x + radius, bottom);
            path.AddArc(x, bottom - d, d, d, 90f, 90f);
            path.CloseFigure();
            return path;
        }
    }
}
