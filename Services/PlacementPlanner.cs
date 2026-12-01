using System;
using System.Collections.Generic;
using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel;
using EasyExcelTool.Models;

namespace EasyExcelTool.Services
{
    /// <summary>页面上的一个矩形（EPLAN 页面坐标，Y 向上，单位 mm）。</summary>
    public struct PageRect
    {
        public double Left;
        public double Bottom;
        public double Right;
        public double Top;

        public PageRect(double left, double bottom, double right, double top)
        {
            Left = left;
            Bottom = bottom;
            Right = right;
            Top = top;
        }

        public double Width
        {
            get { return Right - Left; }
        }

        public double Height
        {
            get { return Top - Bottom; }
        }

        public bool IsEmpty
        {
            get { return Width <= 0.0 || Height <= 0.0; }
        }

        /// <summary>四周各外扩 <paramref name="pad"/> mm。</summary>
        public PageRect Inflate(double pad)
        {
            return new PageRect(Left - pad, Bottom - pad, Right + pad, Top + pad);
        }

        public bool Intersects(PageRect other)
        {
            // 只用 "严格大于" 判断，恰好贴着不算冲突，这样用户可以紧挨着摆两张表。
            return Left < other.Right && Right > other.Left
                && Bottom < other.Top && Top > other.Bottom;
        }

        public override string ToString()
        {
            return string.Format("({0:0.##},{1:0.##})~({2:0.##},{3:0.##})",
                Left, Bottom, Right, Top);
        }
    }

    /// <summary>落点来源，用来决定给用户的提示文案。</summary>
    public enum PlacementSource
    {
        /// <summary>由 <see cref="PlacementPlanner.TryPlace"/> 扫描出来的空位。</summary>
        AutoScan = 0,

        /// <summary>以用户选中对象包围盒的左下角为基准。</summary>
        Selection = 1
    }

    /// <summary>落点建议：坐标 + 来源 + 说明。</summary>
    public sealed class PlacementAdvice
    {
        /// <summary>表格左上角 X（页面坐标，mm）。</summary>
        public double OriginX;

        /// <summary>表格左上角 Y（页面坐标，Y 向上，mm）。</summary>
        public double OriginY;

        public PlacementSource Source;

        /// <summary>落点是否与已有图元冲突（只有自动扫描可能为 true）。</summary>
        public bool HasConflict;

        /// <summary>选择集摘要，例如 <c>3 个对象 (18,4)~(72,38)</c>；没用到选择集时为 null。</summary>
        public string SelectionInfo;
    }

    /// <summary>
    /// 决定表格往页面哪个位置放。
    /// <para>
    /// <b>为什么需要这个类</b>：EPLAN 2.9.4 的 EplApi 没有公开的取点交互入口，
    /// 所以表格不能"点哪儿放哪儿"。
    /// 直接丢在固定坐标（比如每页都放 10,10）的坏处是第二张表会叠在第一张表上面，
    /// 用户还得自己拖开。
    /// </para>
    /// <para>
    /// <b>两级策略</b>：
    /// <list type="number">
    /// <item>有选中图元时，把这些图元包围盒的<b>左下角</b>当作插入点，
    /// 表格落在选中内容的正下方 —— 用户在图纸上"指"过哪里，表就跟着哪里走，
    /// 这是 2.9.4 里最接近鼠标选点的做法。</item>
    /// <item>没有选中（或选中范围离谱、或放置会重叠）时，退回<b>首次适配扫描</b>：
    /// 从页面左上角开始按固定步长试放，第一个不与已有图元冲突的位置就用它。</item>
    /// </list>
    /// </para>
    /// </summary>
    public static class PlacementPlanner
    {
        /// <summary>距页面边缘的最小留白（mm）。</summary>
        public const double DefaultMargin = 10.0;

        /// <summary>与已有图元之间要求的最小间隙（mm）。</summary>
        public const double DefaultGap = 4.0;

        /// <summary>扫描步长（mm）。太小会慢，太大会漏掉窄缝。</summary>
        public const double ScanStep = 5.0;

        /// <summary>一页最多检查多少个已有图元，防止图元极多时卡住界面。</summary>
        private const int MaxPlacementsToCheck = 3000;

        /// <summary>拿不到页面尺寸时的兜底（A3 横向，mm）。</summary>
        private const double FallbackPageWidth = 420.0;
        private const double FallbackPageHeight = 297.0;

        /// <summary>
        /// 计算放置原点。返回的 X/Y 就是 <see cref="TableModel.OriginX"/> /
        /// <see cref="TableModel.OriginY"/>，即表格左上角在页面坐标系里的位置。
        /// </summary>
        /// <param name="page">目标页，不能为 null。</param>
        /// <param name="model">要放置的表格，用来取宽高。可以为 null（按 3x4 估算）。</param>
        /// <param name="originX">表格左上角的 X。</param>
        /// <param name="originY">表格左上角的 Y（页面坐标，Y 向上）。</param>
        /// <returns>true = 找到了完全不冲突的位置；false = 没找到，已退回左上角。</returns>
        public static bool TryPlace(Page page, TableModel model, out double originX, out double originY)
        {
            double tableWidth = ResolveWidth(model);
            double tableHeight = ResolveHeight(model);

            double pageWidth;
            double pageHeight;
            ReadPageSize(page, out pageWidth, out pageHeight);

            // 表格比整页还大时，怎么扫都没用，直接贴左上角。
            double maxX = pageWidth - DefaultMargin - tableWidth;
            double maxY = pageHeight - DefaultMargin - tableHeight;
            if (maxX < DefaultMargin || maxY < DefaultMargin)
            {
                originX = DefaultMargin;
                originY = DefaultMargin;
                DiagnosticLogger.Warn(string.Format(
                    "表格尺寸 {0:0.##}x{1:0.##} 超出页面 {2:0.##}x{3:0.##} 的可用区域，退回到左上角放置。",
                    tableWidth, tableHeight, pageWidth, pageHeight));
                return false;
            }

            List<PageRect> occupied = CollectOccupied(page);
            if (occupied.Count == 0)
            {
                // 空页：直接放左上角，不必扫描。
                originX = DefaultMargin;
                originY = pageHeight - DefaultMargin - tableHeight;
                return true;
            }

            for (double y = pageHeight - DefaultMargin - tableHeight; y >= DefaultMargin - 1e-9; y -= ScanStep)
            {
                for (double x = DefaultMargin; x <= maxX + 1e-9; x += ScanStep)
                {
                    PageRect candidate = new PageRect(x, y, x + tableWidth, y + tableHeight);
                    if (!HasConflict(candidate, occupied))
                    {
                        originX = x;
                        originY = y;
                        return true;
                    }
                }
            }

            originX = DefaultMargin;
            originY = pageHeight - DefaultMargin - tableHeight;
            DiagnosticLogger.Warn(string.Format(
                "页面上没有找到 {0:0.##}x{1:0.##} 的空位（检查了 {2} 个已有图元），退回到左上角放置，必要时请手工拖开。",
                tableWidth, tableHeight, occupied.Count));
            return false;
        }

        /// <summary>
        /// 解析落点：<b>优先跟随用户选中内容</b>，否则自动扫描空位。
        /// <para>
        /// EPLAN 2.9.4 没有公开的取点交互，所以用"选中什么就贴着它放"来模拟鼠标选点：
        /// 选中对象的包围盒左下角就是表格左上角的落点，表格紧贴在选中内容的正下方。
        /// </para>
        /// 以下情况会退回 <see cref="TryPlace"/> 自动扫描，并在日志里写明原因：
        /// <list type="bullet">
        /// <item>选择集为空，或选中的都不是图元（例如选中了图纸页本身）；</item>
        /// <item>选中范围取不到有效包围盒；</item>
        /// <item>贴着选中内容放下会与已有图元重叠（说明那一带已经很挤）；</item>
        /// <item>算出来的落点超出页面可用区域。</item>
        /// </list>
        /// 这个方法不会抛异常，任何意外都退回自动扫描。
        /// </summary>
        /// <param name="page">目标页，不能为 null。</param>
        /// <param name="model">要放置的表格。</param>
        /// <param name="selection">选择集里的图元，可以为 null 或空数组。</param>
        public static PlacementAdvice ResolvePlacement(Page page, TableModel model, Placement[] selection)
        {
            PlacementAdvice advice = new PlacementAdvice();
            advice.Source = PlacementSource.AutoScan;

            if (page == null)
            {
                advice.OriginX = DefaultMargin;
                advice.OriginY = DefaultMargin;
                advice.HasConflict = true;
                return advice;
            }

            // 第一级：贴选中内容。
            PageRect selectionRect;
            if (TryReadSelectionBox(selection, out selectionRect))
            {
                double tableWidth = ResolveWidth(model);
                double tableHeight = ResolveHeight(model);

                double pageWidth;
                double pageHeight;
                ReadPageSize(page, out pageWidth, out pageHeight);

                double usableWidth = pageWidth - DefaultMargin * 2.0;
                double usableHeight = pageHeight - DefaultMargin * 2.0;

                if (tableWidth > usableWidth || tableHeight > usableHeight)
                {
                    DiagnosticLogger.Info(string.Format(
                        "表格尺寸 {0:0.##}x{1:0.##} 超过页面可用区域 {2:0.##}x{3:0.##}，放弃贴选中内容，改为自动扫描。",
                        tableWidth, tableHeight, usableWidth, usableHeight));
                }
                else
                {
                    // 表格左上角 = 选中区左边界 / 选中区底边往下让 DefaultGap。
                    double selectionX = selectionRect.Left;
                    double selectionY = selectionRect.Bottom - DefaultGap - tableHeight;

                    // 左右夹到页面可用范围内，别让表格跑出图框。
                    double maxX = pageWidth - DefaultMargin - tableWidth;
                    double minX = DefaultMargin;
                    if (selectionX > maxX) { selectionX = maxX; }
                    if (selectionX < minX) { selectionX = minX; }

                    bool yOutOfRange = selectionY < DefaultMargin
                        || selectionY > pageHeight - DefaultMargin - tableHeight;

                    if (yOutOfRange)
                    {
                        DiagnosticLogger.Info(string.Format(
                            "选中内容下方放不下（表格高 {0:0.##}，选中底边 Y={1:0.##}，页高 {2:0.##}），改为自动扫描空位。",
                            tableHeight, selectionRect.Bottom, pageHeight));
                    }
                    else
                    {
                        PageRect candidate = new PageRect(
                            selectionX, selectionY, selectionX + tableWidth, selectionY + tableHeight);
                        List<PageRect> occupied = CollectOccupied(page);

                        // 允许与选中对象自身重叠（选中对象本身就在 occupied 里），
                        // 只要求不压到"选中区以外"的图元。判定用 DefaultGap 外扩后的
                        // 候选矩形，与自动扫描保持同一套间隙口径。
                        bool conflict = HasConflictExceptSelected(
                            candidate.Inflate(DefaultGap), occupied, selectionRect.Inflate(DefaultGap));

                        if (!conflict)
                        {
                            advice.OriginX = selectionX;
                            advice.OriginY = selectionY;
                            advice.Source = PlacementSource.Selection;
                            advice.HasConflict = false;
                            advice.SelectionInfo = DescribeSelection(selection, selectionRect);
                            DiagnosticLogger.Info(string.Format(
                                "落点跟随选中内容：{0}，表格左上角 ({1:0.##}, {2:0.##})。",
                                advice.SelectionInfo, selectionX, selectionY));
                            return advice;
                        }

                        DiagnosticLogger.Info(string.Format(
                            "选中内容下方已有其他图元（{0}），改为自动扫描空位。",
                            DescribeSelection(selection, selectionRect)));
                    }
                }
            }

            // 第二级：自动扫描。
            double autoX;
            double autoY;
            bool clean = TryPlace(page, model, out autoX, out autoY);
            advice.OriginX = autoX;
            advice.OriginY = autoY;
            advice.Source = PlacementSource.AutoScan;
            advice.HasConflict = !clean;
            return advice;
        }

        /// <summary>
        /// 把选择集里的图元合成一个包围盒。选中项里没有可用图元、或包围盒退化（宽高都为 0，
        /// 例如只选中了一个定位点）时返回 false。
        /// </summary>
        public static bool TryReadSelectionBox(Placement[] selection, out PageRect box)
        {
            box = new PageRect();
            if (selection == null || selection.Length == 0)
            {
                return false;
            }

            bool any = false;
            double left = 0.0;
            double bottom = 0.0;
            double right = 0.0;
            double top = 0.0;

            for (int i = 0; i < selection.Length; i++)
            {
                PageRect one;
                if (!TryGetRect(selection[i], out one))
                {
                    continue;
                }

                if (!any)
                {
                    left = one.Left;
                    bottom = one.Bottom;
                    right = one.Right;
                    top = one.Top;
                    any = true;
                    continue;
                }

                if (one.Left < left) { left = one.Left; }
                if (one.Bottom < bottom) { bottom = one.Bottom; }
                if (one.Right > right) { right = one.Right; }
                if (one.Top > top) { top = one.Top; }
            }

            if (!any)
            {
                return false;
            }

            box = new PageRect(left, bottom, right, top);

            // 退化包围盒（一条线、一个点）也能用来定位：把宽或高补到 1mm，
            // 这样"选中一根竖线 → 表格贴在它下面"仍然是可用的。
            if (box.Right - box.Left < 1.0)
            {
                box.Right = box.Left + 1.0;
            }

            if (box.Top - box.Bottom < 1.0)
            {
                box.Top = box.Bottom + 1.0;
            }

            return true;
        }

        /// <summary>
        /// 判断候选矩形是否压到"选中内容以外"的图元。
        /// <para>
        /// 凡是与 <paramref name="exemptBox"/>（选中区外扩 <see cref="DefaultGap"/>）有交集的图元
        /// 一律视为选中内容的一部分并跳过。表格紧贴着选中内容的下方放置，选中对象自身的
        /// 底边线、外框必然落在候选区内；不豁免的话，用户永远贴不上，只能退回自动扫描。
        /// </para>
        /// </summary>
        private static bool HasConflictExceptSelected(PageRect candidate, List<PageRect> occupied, PageRect exemptBox)
        {
            if (occupied == null)
            {
                return false;
            }

            for (int i = 0; i < occupied.Count; i++)
            {
                if (!candidate.Intersects(occupied[i]))
                {
                    continue;
                }

                if (exemptBox.Intersects(occupied[i]))
                {
                    continue;
                }

                // 完全落在豁免区内部的图元同样跳过（Intersects 对"贴着边界"返回 false）。
                bool insideExempt = occupied[i].Left >= exemptBox.Left - 1e-9
                    && occupied[i].Right <= exemptBox.Right + 1e-9
                    && occupied[i].Bottom >= exemptBox.Bottom - 1e-9
                    && occupied[i].Top <= exemptBox.Top + 1e-9;
                if (insideExempt)
                {
                    continue;
                }

                return true;
            }

            return false;
        }

        private static string DescribeSelection(Placement[] selection, PageRect box)
        {
            int count = (selection == null) ? 0 : selection.Length;
            return string.Format("{0} 个对象 ({1:0.##},{2:0.##})~({3:0.##},{4:0.##})",
                count, box.Left, box.Bottom, box.Right, box.Top);
        }

        /// <summary>根据 <see cref="TableModel.TotalWidth"/> 算宽度，异常值退回默认列宽。</summary>
        public static double ResolveWidth(TableModel model)
        {
            if (model != null && model.TotalWidth > 1e-6)
            {
                return model.TotalWidth;
            }

            return TableModel.DefaultColumnWidth * 4.0;
        }

        /// <summary>根据 <see cref="TableModel.TotalHeight"/> 算高度，异常值退回默认行高。</summary>
        public static double ResolveHeight(TableModel model)
        {
            if (model != null && model.TotalHeight > 1e-6)
            {
                return model.TotalHeight;
            }

            return TableModel.DefaultRowHeight * 3.0;
        }

        /// <summary>
        /// 读页面可用尺寸。EPLAN 的 <c>Page.Size</c> 是 <see cref="PointD"/>，
        /// 但某些页（例如未生成图框的页）会返回 0 或抛异常，一律退回 A3。
        /// </summary>
        public static void ReadPageSize(Page page, out double width, out double height)
        {
            width = 0.0;
            height = 0.0;

            if (page != null)
            {
                try
                {
                    // PointD 是值类型（struct），不能判 null，只能校验数值。
                    PointD size = page.Size;
                    width = size.X;
                    height = size.Y;
                }
                catch (Exception ex)
                {
                    DiagnosticLogger.Warn("读取页面尺寸失败，按 A3 估算：" + ex.Message);
                }
            }

            if (double.IsNaN(width) || double.IsInfinity(width) || width <= 1.0)
            {
                width = FallbackPageWidth;
            }

            if (double.IsNaN(height) || double.IsInfinity(height) || height <= 1.0)
            {
                height = FallbackPageHeight;
            }
        }

        /// <summary>收齐页面上所有图元的包围盒（已按 <see cref="DefaultGap"/> 外扩）。</summary>
        public static List<PageRect> CollectOccupied(Page page)
        {
            List<PageRect> result = new List<PageRect>();
            if (page == null)
            {
                return result;
            }

            Placement[] placements = null;
            try
            {
                placements = page.AllFirstLevelPlacements;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("读取页面图元列表失败：" + ex.Message);
                return result;
            }

            if (placements == null || placements.Length == 0)
            {
                return result;
            }

            int limit = placements.Length;
            if (limit > MaxPlacementsToCheck)
            {
                DiagnosticLogger.Warn(string.Format(
                    "页面上有 {0} 个图元，只检查前 {1} 个来判断空位。", placements.Length, MaxPlacementsToCheck));
                limit = MaxPlacementsToCheck;
            }

            for (int i = 0; i < limit; i++)
            {
                PageRect rect;
                if (TryGetRect(placements[i], out rect))
                {
                    result.Add(rect.Inflate(DefaultGap));
                }
            }

            return result;
        }

        /// <summary>取单个图元的包围盒。取不到返回 false（不把它算作障碍）。</summary>
        private static bool TryGetRect(Placement placement, out PageRect rect)
        {
            rect = new PageRect();
            if (placement == null)
            {
                return false;
            }

            PointD[] box;
            try
            {
                box = placement.GetBoundingBox();
            }
            catch (Exception)
            {
                // 个别图元（例如没有几何的占位对象）会抛异常，忽略即可。
                return false;
            }

            // PointD 是值类型，数组元素不可能是 null，只校验长度和数值有效性。
            if (box == null || box.Length < 2)
            {
                return false;
            }

            double x1 = box[0].X;
            double y1 = box[0].Y;
            double x2 = box[1].X;
            double y2 = box[1].Y;

            if (double.IsNaN(x1) || double.IsNaN(y1) || double.IsNaN(x2) || double.IsNaN(y2))
            {
                return false;
            }

            // GetBoundingBox 不保证两点顺序，这里统一成 min/max。
            rect = new PageRect(
                Math.Min(x1, x2),
                Math.Min(y1, y2),
                Math.Max(x1, x2),
                Math.Max(y1, y2));

            // 纯点状图元（例如零长度的定位点）也要占一个最小方格，否则会被当成无障碍。
            if (rect.IsEmpty)
            {
                rect = new PageRect(rect.Left, rect.Bottom, rect.Left + 1.0, rect.Bottom + 1.0);
            }

            return true;
        }

        private static bool HasConflict(PageRect candidate, List<PageRect> occupied)
        {
            for (int i = 0; i < occupied.Count; i++)
            {
                if (candidate.Intersects(occupied[i]))
                {
                    return true;
                }
            }

            return false;
        }
    }
}
