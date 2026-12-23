using System;
using System.Collections.Generic;
using System.Diagnostics;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace ExportSlidesWithDPIDoing.Services
{
    public sealed class SlideFigureMetrics
    {
        public int SlideIndex { get; set; }
        public bool IsSelection { get; set; }
        public int ObjectCount { get; set; }
        public double WidthMm { get; set; }
        public double HeightMm { get; set; }
        public float? MinFontSizePt { get; set; }
        public float? MinLineWeightPt { get; set; }

        public double? GetScaledFontSizePt(double columnWidthMm)
        {
            if (!MinFontSizePt.HasValue || WidthMm <= 0.0)
                return null;
            return MinFontSizePt.Value * (columnWidthMm / Math.Max(0.1, WidthMm));
        }

        public double? GetScaledLineWeightPt(double columnWidthMm)
        {
            if (!MinLineWeightPt.HasValue || WidthMm <= 0) return null;
            return MinLineWeightPt.Value * columnWidthMm / WidthMm;
        }

        public string GetIssueSummary()
        {
            if (ObjectCount == 0)
                return "空白页（无可见图形）";

            var issues = new List<string>();
            double? singleColFont = GetScaledFontSizePt(89.0);
            if (singleColFont.HasValue && singleColFont.Value < 5.5)
                issues.Add(string.Format("单栏等效字号 {0:0.0} pt (<5.5 pt)", singleColFont.Value));

            if (GetScaledLineWeightPt(89) < 0.25)
                issues.Add(string.Format("单栏等效线宽 {0:0.###} pt (<0.25 pt)", GetScaledLineWeightPt(89)));

            return issues.Count == 0 ? "正常" : string.Join("；", issues.ToArray());
        }

        public bool HasIssue
        {
            get
            {
                if (ObjectCount == 0)
                    return true;
                double? singleColFont = GetScaledFontSizePt(89.0);
                if (singleColFont.HasValue && singleColFont.Value < 5.5)
                    return true;
                if (GetScaledLineWeightPt(89) < 0.25)
                    return true;
                return false;
            }
        }
    }

    /// <summary>
    /// Temporarily isolates the currently selected shapes on a slide by hiding unselected shapes
    /// during export and deterministically restoring visibility and presentation Saved state on Dispose.
    /// Does not touch the Windows Clipboard or create extra slides.
    /// </summary>
    public sealed class SlideSelectionScope : IDisposable
    {
        private readonly PowerPoint.Presentation presentation;
        private readonly bool wasPresentationSaved;
        private readonly List<KeyValuePair<int, Office.MsoTriState>> hiddenShapeIds = new List<KeyValuePair<int, Office.MsoTriState>>();
        private readonly int slideIndex;
        private readonly bool restoreMasterShapes;
        private readonly Office.MsoTriState originalDisplayMasterShapes;
        private bool disposed;

        public int SlideIndex
        {
            get { return slideIndex; }
        }

        private SlideSelectionScope(
            PowerPoint.Presentation pres,
            int targetSlideIndex,
            bool wasSaved,
            List<KeyValuePair<int, Office.MsoTriState>> restoredStates,
            bool restoreMaster,
            Office.MsoTriState originalMaster)
        {
            presentation = pres;
            slideIndex = targetSlideIndex;
            wasPresentationSaved = wasSaved;
            hiddenShapeIds = restoredStates;
            restoreMasterShapes = restoreMaster;
            originalDisplayMasterShapes = originalMaster;
        }

        public static void EnsureActiveSelectionPresent(PowerPoint.Application app)
        {
            if (app == null)
                throw new ArgumentNullException("app");

            PowerPoint.DocumentWindow window = null;
            PowerPoint.Selection selection = null;
            PowerPoint.ShapeRange selectedRange = null;
            try
            {
                window = app.ActiveWindow;
                if (window == null)
                    throw new InvalidOperationException("未找到活动窗口。");

                selection = window.Selection;
                if (selection == null ||
                    (selection.Type != PowerPoint.PpSelectionType.ppSelectionShapes &&
                     selection.Type != PowerPoint.PpSelectionType.ppSelectionText))
                {
                    throw new InvalidOperationException("请先在幻灯片中框选要导出的图形对象，或改用「按页码范围」。");
                }

                selectedRange = GetSelectedShapeRange(selection);
                if (selectedRange == null || selectedRange.Count == 0)
                    throw new InvalidOperationException("未检测到有效的选中图形，请重新选择后再试。");
            }
            finally
            {
                OutputFileService.ReleaseComObject(selectedRange);
                OutputFileService.ReleaseComObject(selection);
                OutputFileService.ReleaseComObject(window);
            }
        }

        public static SlideSelectionScope CreateFromActiveSelection(PowerPoint.Application app, PowerPoint.Presentation pres)
        {
            if (app == null)
                throw new ArgumentNullException("app");
            if (pres == null)
                throw new ArgumentNullException("pres");

            PowerPoint.DocumentWindow window = null;
            PowerPoint.Selection selection = null;
            PowerPoint.View view = null;
            PowerPoint.Slide activeSlide = null;
            PowerPoint.ShapeRange selectedRange = null;
            PowerPoint.Shapes allShapes = null;
            var hiddenList = new List<KeyValuePair<int, Office.MsoTriState>>();
            bool wasSaved = false;
            bool masterChanged = false;
            Office.MsoTriState originalMaster = Office.MsoTriState.msoTrue;

            try
            {
                window = app.ActiveWindow;
                if (window == null)
                    throw new InvalidOperationException("未找到活动窗口。");

                selection = window.Selection;
                if (selection == null ||
                    (selection.Type != PowerPoint.PpSelectionType.ppSelectionShapes &&
                     selection.Type != PowerPoint.PpSelectionType.ppSelectionText))
                {
                    throw new InvalidOperationException("请先在幻灯片中框选要导出的图形对象，或改用「按页码范围」。");
                }

                selectedRange = GetSelectedShapeRange(selection);
                if (selectedRange == null)
                    throw new InvalidOperationException("未检测到有效的选中图形，请重新选择后再试。");

                int selectedShapeCount = selectedRange.Count;
                if (selectedShapeCount == 0)
                    throw new InvalidOperationException("未检测到有效的选中图形，请重新选择后再试。");

                var keepIds = new HashSet<int>();
                for (int i = 1; i <= selectedShapeCount; i++)
                {
                    PowerPoint.Shape selShape = null;
                    try
                    {
                        selShape = selectedRange[i];
                        keepIds.Add(selShape.Id);
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(selShape);
                    }
                }

                view = window.View;
                activeSlide = view.Slide;
                int currentSlideIndex = activeSlide.SlideIndex;

                wasSaved = pres.Saved == Office.MsoTriState.msoTrue;

                try
                {
                    originalMaster = activeSlide.DisplayMasterShapes;
                    if (originalMaster != Office.MsoTriState.msoFalse)
                    {
                        activeSlide.DisplayMasterShapes = Office.MsoTriState.msoFalse;
                        masterChanged = true;
                    }
                }
                catch (Exception masterError)
                {
                    Debug.WriteLine("暂时关闭母版图形失败：" + masterError);
                }

                allShapes = activeSlide.Shapes;
                int allShapeCount = allShapes.Count;
                for (int i = 1; i <= allShapeCount; i++)
                {
                    PowerPoint.Shape shape = null;
                    try
                    {
                        shape = allShapes[i];
                        if (keepIds.Contains(shape.Id))
                            continue;

                        if (TreeContainsKeptShape(shape, keepIds))
                            HideUnkeptDescendants(shape, keepIds, hiddenList);
                        else if (shape.Visible != Office.MsoTriState.msoFalse)
                        {
                            hiddenList.Add(new KeyValuePair<int, Office.MsoTriState>(shape.Id, shape.Visible));
                            shape.Visible = Office.MsoTriState.msoFalse;
                        }
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(shape);
                    }
                }

                return new SlideSelectionScope(pres, currentSlideIndex, wasSaved, hiddenList, masterChanged, originalMaster);
            }
            catch
            {
                bool shapesRestored = RestoreHiddenShapes(activeSlide, hiddenList);
                bool masterRestored = true;
                if (masterChanged && activeSlide != null)
                    masterRestored = RestoreMasterShapes(activeSlide, originalMaster);
                if (shapesRestored && masterRestored && wasSaved)
                {
                    try
                    {
                        pres.Saved = Office.MsoTriState.msoTrue;
                    }
                    catch (Exception restoreStateError)
                    {
                        Debug.WriteLine("恢复演示文稿保存状态失败：" + restoreStateError);
                    }
                }
                throw;
            }
            finally
            {
                OutputFileService.ReleaseComObject(allShapes);
                OutputFileService.ReleaseComObject(selectedRange);
                OutputFileService.ReleaseComObject(activeSlide);
                OutputFileService.ReleaseComObject(view);
                OutputFileService.ReleaseComObject(selection);
                OutputFileService.ReleaseComObject(window);
            }
        }

        public static SlideFigureMetrics InspectActiveSlideOrSelection(PowerPoint.Application app, PowerPoint.Presentation pres, double marginMm)
        {
            PowerPoint.DocumentWindow window = null;
            PowerPoint.View view = null;
            PowerPoint.Slide slide = null;
            PowerPoint.Selection selection = null;
            PowerPoint.ShapeRange selectedRange = null;
            PowerPoint.Shapes allShapes = null;

            try
            {
                window = app.ActiveWindow;
                view = window.View;
                slide = view.Slide;
                int slideIdx = slide.SlideIndex;

                selection = window.Selection;
                bool hasShapeSelection = selection != null &&
                    (selection.Type == PowerPoint.PpSelectionType.ppSelectionShapes ||
                     selection.Type == PowerPoint.PpSelectionType.ppSelectionText);

                var targetShapes = new List<PowerPoint.Shape>();
                try
                {
                    if (hasShapeSelection)
                    {
                        selectedRange = GetSelectedShapeRange(selection);
                        if (selectedRange != null)
                        {
                            int selectedShapeCount = selectedRange.Count;
                            for (int i = 1; i <= selectedShapeCount; i++)
                                targetShapes.Add(selectedRange[i]);
                        }
                    }

                    if (targetShapes.Count == 0)
                    {
                        hasShapeSelection = false;
                        allShapes = slide.Shapes;
                        int allShapeCount = allShapes.Count;
                        for (int i = 1; i <= allShapeCount; i++)
                        {
                            PowerPoint.Shape s = allShapes[i];
                            if (s.Visible == Office.MsoTriState.msoTrue)
                                targetShapes.Add(s);
                            else
                                OutputFileService.ReleaseComObject(s);
                        }
                    }

                    if (targetShapes.Count == 0)
                    {
                        PowerPoint.PageSetup ps = pres.PageSetup;
                        try
                        {
                            return new SlideFigureMetrics
                            {
                                SlideIndex = slideIdx,
                                IsSelection = false,
                                ObjectCount = 0,
                                WidthMm = ps.SlideWidth * 25.4 / 72.0,
                                HeightMm = ps.SlideHeight * 25.4 / 72.0
                            };
                        }
                        finally
                        {
                            OutputFileService.ReleaseComObject(ps);
                        }
                    }

                    double minLeft = double.MaxValue;
                    double minTop = double.MaxValue;
                    double maxRight = double.MinValue;
                    double maxBottom = double.MinValue;
                    float? minFont = null;
                    float? minLine = null;

                    for (int i = 0; i < targetShapes.Count; i++)
                    {
                        PowerPoint.Shape shape = targetShapes[i];
                        var box = GetRotatedBounds(shape.Left, shape.Top, shape.Width, shape.Height, shape.Rotation);
                        minLeft = Math.Min(minLeft, box.Left);
                        minTop = Math.Min(minTop, box.Top);
                        maxRight = Math.Max(maxRight, box.Right);
                        maxBottom = Math.Max(maxBottom, box.Bottom);
                        ScanShapeTypographyAndLines(shape, ref minFont, ref minLine);
                    }

                    double safeMarginMm = Math.Max(0.0, marginMm);
                    double widthMm = Math.Max(0.1, (maxRight - minLeft) * 25.4 / 72.0 + safeMarginMm * 2.0);
                    double heightMm = Math.Max(0.1, (maxBottom - minTop) * 25.4 / 72.0 + safeMarginMm * 2.0);

                    return new SlideFigureMetrics
                    {
                        SlideIndex = slideIdx,
                        IsSelection = hasShapeSelection,
                        ObjectCount = targetShapes.Count,
                        WidthMm = widthMm,
                        HeightMm = heightMm,
                        MinFontSizePt = minFont,
                        MinLineWeightPt = minLine
                    };
                }
                finally
                {
                    for (int i = 0; i < targetShapes.Count; i++)
                        OutputFileService.ReleaseComObject(targetShapes[i]);
                }
            }
            finally
            {
                OutputFileService.ReleaseComObject(allShapes);
                OutputFileService.ReleaseComObject(selectedRange);
                OutputFileService.ReleaseComObject(selection);
                OutputFileService.ReleaseComObject(slide);
                OutputFileService.ReleaseComObject(view);
                OutputFileService.ReleaseComObject(window);
            }
        }

        public static List<SlideFigureMetrics> InspectAllSlides(PowerPoint.Presentation pres, double marginMm)
        {
            if (pres == null)
                throw new ArgumentNullException("pres");

            var results = new List<SlideFigureMetrics>();
            PowerPoint.Slides slides = null;
            PowerPoint.PageSetup ps = null;
            try
            {
                slides = pres.Slides;
                ps = pres.PageSetup;
                double slideWidthMm = ps.SlideWidth * 25.4 / 72.0;
                double slideHeightMm = ps.SlideHeight * 25.4 / 72.0;
                int count = slides.Count;

                for (int idx = 1; idx <= count; idx++)
                {
                    PowerPoint.Slide slide = null;
                    PowerPoint.Shapes allShapes = null;
                    var visibleShapes = new List<PowerPoint.Shape>();
                    try
                    {
                        slide = slides[idx];
                        allShapes = slide.Shapes;
                        int shapeCount = allShapes.Count;
                        for (int i = 1; i <= shapeCount; i++)
                        {
                            PowerPoint.Shape s = allShapes[i];
                            if (s.Visible == Office.MsoTriState.msoTrue)
                                visibleShapes.Add(s);
                            else
                                OutputFileService.ReleaseComObject(s);
                        }

                        if (visibleShapes.Count == 0)
                        {
                            results.Add(new SlideFigureMetrics
                            {
                                SlideIndex = idx,
                                IsSelection = false,
                                ObjectCount = 0,
                                WidthMm = slideWidthMm,
                                HeightMm = slideHeightMm
                            });
                            continue;
                        }

                        double minLeft = double.MaxValue;
                        double minTop = double.MaxValue;
                        double maxRight = double.MinValue;
                        double maxBottom = double.MinValue;
                        float? minFont = null;
                        float? minLine = null;

                        for (int i = 0; i < visibleShapes.Count; i++)
                        {
                            PowerPoint.Shape shape = visibleShapes[i];
                            var box = GetRotatedBounds(shape.Left, shape.Top, shape.Width, shape.Height, shape.Rotation);
                            minLeft = Math.Min(minLeft, box.Left);
                            minTop = Math.Min(minTop, box.Top);
                            maxRight = Math.Max(maxRight, box.Right);
                            maxBottom = Math.Max(maxBottom, box.Bottom);
                            ScanShapeTypographyAndLines(shape, ref minFont, ref minLine);
                        }

                        double safeMarginMm = Math.Max(0.0, marginMm);
                        results.Add(new SlideFigureMetrics
                        {
                            SlideIndex = idx,
                            IsSelection = false,
                            ObjectCount = visibleShapes.Count,
                            WidthMm = Math.Max(0.1, (maxRight - minLeft) * 25.4 / 72.0 + safeMarginMm * 2.0),
                            HeightMm = Math.Max(0.1, (maxBottom - minTop) * 25.4 / 72.0 + safeMarginMm * 2.0),
                            MinFontSizePt = minFont,
                            MinLineWeightPt = minLine
                        });
                    }
                    finally
                    {
                        for (int i = 0; i < visibleShapes.Count; i++)
                            OutputFileService.ReleaseComObject(visibleShapes[i]);
                        OutputFileService.ReleaseComObject(allShapes);
                        OutputFileService.ReleaseComObject(slide);
                    }
                }
            }
            finally
            {
                OutputFileService.ReleaseComObject(ps);
                OutputFileService.ReleaseComObject(slides);
            }

            return results;
        }

        private static PowerPoint.ShapeRange GetSelectedShapeRange(PowerPoint.Selection selection)
        {
            try
            {
                if (selection.HasChildShapeRange)
                    return selection.ChildShapeRange;
                return selection.ShapeRange;
            }
            catch
            {
                return null;
            }
        }

        private static bool TreeContainsKeptShape(PowerPoint.Shape shape, HashSet<int> keepIds)
        {
            if (shape == null || keepIds == null)
                return false;
            if (keepIds.Contains(shape.Id))
                return true;
            if (shape.Type != Office.MsoShapeType.msoGroup)
                return false;

            PowerPoint.GroupShapes groupItems = null;
            try
            {
                groupItems = shape.GroupItems;
                int count = groupItems.Count;
                for (int i = 1; i <= count; i++)
                {
                    PowerPoint.Shape child = null;
                    try
                    {
                        child = groupItems[i];
                        if (TreeContainsKeptShape(child, keepIds))
                            return true;
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(child);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("检查组合内选区失败：" + ex);
            }
            finally
            {
                OutputFileService.ReleaseComObject(groupItems);
            }

            return false;
        }

        private static void HideUnkeptDescendants(
            PowerPoint.Shape shape,
            HashSet<int> keepIds,
            List<KeyValuePair<int, Office.MsoTriState>> hiddenList)
        {
            if (shape == null || shape.Type != Office.MsoShapeType.msoGroup)
                return;

            PowerPoint.GroupShapes groupItems = null;
            try
            {
                groupItems = shape.GroupItems;
                int count = groupItems.Count;
                for (int i = 1; i <= count; i++)
                {
                    PowerPoint.Shape child = null;
                    try
                    {
                        child = groupItems[i];
                        if (keepIds.Contains(child.Id))
                            continue;

                        if (TreeContainsKeptShape(child, keepIds))
                        {
                            HideUnkeptDescendants(child, keepIds, hiddenList);
                            continue;
                        }

                        if (child.Visible != Office.MsoTriState.msoFalse)
                        {
                            hiddenList.Add(new KeyValuePair<int, Office.MsoTriState>(child.Id, child.Visible));
                            child.Visible = Office.MsoTriState.msoFalse;
                        }
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(child);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("隐藏组合内未选中图形失败：" + ex);
            }
            finally
            {
                OutputFileService.ReleaseComObject(groupItems);
            }
        }

        private static void ScanShapeTypographyAndLines(PowerPoint.Shape shape, ref float? minFont, ref float? minLine)
        {
            try
            {
                if (shape.Type == Office.MsoShapeType.msoGroup)
                {
                    PowerPoint.GroupShapes groupItems = null;
                    try
                    {
                        groupItems = shape.GroupItems;
                        int groupItemCount = groupItems.Count;
                        for (int i = 1; i <= groupItemCount; i++)
                        {
                            PowerPoint.Shape child = null;
                            try
                            {
                                child = groupItems[i];
                                ScanShapeTypographyAndLines(child, ref minFont, ref minLine);
                            }
                            finally
                            {
                                OutputFileService.ReleaseComObject(child);
                            }
                        }
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(groupItems);
                    }
                    return;
                }

                if (shape.HasTextFrame == Office.MsoTriState.msoTrue)
                {
                    PowerPoint.TextFrame tf = null;
                    PowerPoint.TextRange tr = null;
                    PowerPoint.Font font = null;
                    try
                    {
                        tf = shape.TextFrame;
                        if (tf.HasText == Office.MsoTriState.msoTrue)
                        {
                            tr = tf.TextRange;
                            string text = tr.Text;
                            if (!string.IsNullOrWhiteSpace(text))
                            {
                                // PowerPoint can report only the first font for a mixed range.
                                PowerPoint.TextRange runs = null;
                                try
                                {
                                    runs = tr.Runs(-1, -1);
                                    int count = runs.Count;
                                    for (int i = 1; i <= count; i++)
                                    {
                                        PowerPoint.TextRange run = null;
                                        try
                                        {
                                            run = tr.Runs(i, 1);
                                            if (string.IsNullOrWhiteSpace(run.Text)) continue;
                                            font = run.Font;
                                            float sz = font.Size;
                                            if (sz > 0 && sz < 1000 && (!minFont.HasValue || sz < minFont.Value))
                                                minFont = sz;
                                        }
                                        finally
                                        {
                                            OutputFileService.ReleaseComObject(font);
                                            font = null;
                                            OutputFileService.ReleaseComObject(run);
                                        }
                                    }
                                }
                                finally { OutputFileService.ReleaseComObject(runs); }
                            }
                        }
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(font);
                        OutputFileService.ReleaseComObject(tr);
                        OutputFileService.ReleaseComObject(tf);
                    }
                }

                PowerPoint.LineFormat line = null;
                try
                {
                    line = shape.Line;
                    if (line != null && line.Visible == Office.MsoTriState.msoTrue)
                    {
                        float weight = line.Weight;
                        if (weight > 0f && weight < 100f)
                        {
                            if (!minLine.HasValue || weight < minLine.Value)
                                minLine = weight;
                        }
                    }
                }
                finally
                {
                    OutputFileService.ReleaseComObject(line);
                }
            }
            catch
            {
                // Ignore shapes that do not expose standard TextFrame/Line properties (e.g., OLE/SmartArt).
            }
        }

        public static System.Drawing.RectangleF GetRotatedBounds(float x, float y, float w, float h, float degrees)
        {
            double angle = degrees * Math.PI / 180.0;
            double c = Math.Abs(Math.Cos(angle)), d = Math.Abs(Math.Sin(angle));
            float width = (float)(w * c + h * d), height = (float)(h * c + w * d);
            return new System.Drawing.RectangleF(x + (w - width) / 2, y + (h - height) / 2, width, height);
        }

        public void Dispose()
        {
            if (disposed)
                return;
            disposed = true;

            if (presentation == null)
                return;
            if (hiddenShapeIds.Count == 0 && !restoreMasterShapes)
                return;

            PowerPoint.Slides slides = null;
            PowerPoint.Slide slide = null;
            try
            {
                slides = presentation.Slides;
                slide = slides[slideIndex];
                bool shapesRestored = RestoreHiddenShapes(slide, hiddenShapeIds);
                bool masterRestored = !restoreMasterShapes || RestoreMasterShapes(slide, originalDisplayMasterShapes);
                if (!shapesRestored || !masterRestored)
                    throw new InvalidOperationException("图形或母版可见性未完全恢复。");
                if (wasPresentationSaved)
                    presentation.Saved = Office.MsoTriState.msoTrue;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("未能恢复全部图形，请先检查原稿可见性再保存。", ex);
            }
            finally
            {
                OutputFileService.ReleaseComObject(slide);
                OutputFileService.ReleaseComObject(slides);
            }
        }

        private static bool RestoreHiddenShapes(
            PowerPoint.Slide slide,
            IList<KeyValuePair<int, Office.MsoTriState>> hiddenShapes)
        {
            if (hiddenShapes == null || hiddenShapes.Count == 0)
                return true;
            if (slide == null)
                return false;

            var restoreMap = new Dictionary<int, Office.MsoTriState>();
            for (int i = 0; i < hiddenShapes.Count; i++)
                restoreMap[hiddenShapes[i].Key] = hiddenShapes[i].Value;

            PowerPoint.Shapes shapes = null;
            bool restoredAll = true;
            try
            {
                shapes = slide.Shapes;
                int shapeCount = shapes.Count;
                for (int i = 1; i <= shapeCount; i++)
                {
                    PowerPoint.Shape shape = null;
                    try
                    {
                        shape = shapes[i];
                        RestoreShapeTree(shape, restoreMap, ref restoredAll);
                    }
                    catch (Exception ex)
                    {
                        restoredAll = false;
                        Debug.WriteLine("读取图形以恢复可见性失败：" + ex);
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(shape);
                    }
                }

                if (restoreMap.Count > 0)
                {
                    restoredAll = false;
                    Debug.WriteLine("有图形未能恢复可见性，缺失 ID：" + string.Join(", ", restoreMap.Keys));
                }
            }
            catch (Exception ex)
            {
                restoredAll = false;
                Debug.WriteLine("恢复图形可见性时发生错误：" + ex);
            }
            finally
            {
                OutputFileService.ReleaseComObject(shapes);
            }

            return restoredAll;
        }

        private static void RestoreShapeTree(
            PowerPoint.Shape shape,
            Dictionary<int, Office.MsoTriState> restoreMap,
            ref bool restoredAll)
        {
            if (shape == null || restoreMap == null || restoreMap.Count == 0)
                return;

            Office.MsoTriState originalState;
            if (restoreMap.TryGetValue(shape.Id, out originalState))
            {
                try
                {
                    shape.Visible = originalState;
                    restoreMap.Remove(shape.Id);
                }
                catch (Exception ex)
                {
                    restoredAll = false;
                    Debug.WriteLine("恢复图形可见性失败（ID " + shape.Id + "）：" + ex);
                }
            }

            if (shape.Type != Office.MsoShapeType.msoGroup || restoreMap.Count == 0)
                return;

            PowerPoint.GroupShapes groupItems = null;
            try
            {
                groupItems = shape.GroupItems;
                int count = groupItems.Count;
                for (int i = 1; i <= count; i++)
                {
                    PowerPoint.Shape child = null;
                    try
                    {
                        child = groupItems[i];
                        RestoreShapeTree(child, restoreMap, ref restoredAll);
                    }
                    finally
                    {
                        OutputFileService.ReleaseComObject(child);
                    }
                }
            }
            catch (Exception ex)
            {
                restoredAll = false;
                Debug.WriteLine("恢复组合内图形可见性失败：" + ex);
            }
            finally
            {
                OutputFileService.ReleaseComObject(groupItems);
            }
        }

        private static bool RestoreMasterShapes(PowerPoint.Slide slide, Office.MsoTriState original)
        {
            if (slide == null)
                return false;
            try
            {
                slide.DisplayMasterShapes = original;
                return true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("恢复母版图形显示失败：" + ex);
                return false;
            }
        }
    }
}
