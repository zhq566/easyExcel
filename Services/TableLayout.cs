using System;
using System.Collections.Generic;
using EasyExcelTool.Models;

namespace EasyExcelTool.Services
{
    /// <summary>
    /// 局部坐标下的矩形。单位 mm，原点在表格左上角。
    /// <para>
    /// <b>Y 方向向下为正</b> —— 这是刻意和 EPLAN 相反的。
    /// 表格是"从上往下排"的概念，用屏幕坐标系写行号/行高逻辑最直观；
    /// 只在写入 EPLAN 的那一刻用 <see cref="TableLayout.LocalToPage"/> 翻成 Y 向上。
    /// 如果这里也用 Y 向上，每个行高计算都要带负号，非常容易出错。
    /// </para>
    /// </summary>
    public struct MmRect
    {
        public double Left;
        public double Top;
        public double Width;
        public double Height;

        public MmRect(double left, double top, double width, double height)
        {
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        public double Right
        {
            get { return Left + Width; }
        }

        public double Bottom
        {
            get { return Top + Height; }
        }

        public double CenterX
        {
            get { return Left + Width * 0.5; }
        }

        public double CenterY
        {
            get { return Top + Height * 0.5; }
        }

        public override string ToString()
        {
            return string.Format("({0:0.##},{1:0.##}) {2:0.##}x{3:0.##}", Left, Top, Width, Height);
        }
    }

    /// <summary>局部坐标下的一条直线段。Y 向下。</summary>
    public struct MmSegment
    {
        public double X1;
        public double Y1;
        public double X2;
        public double Y2;

        public MmSegment(double x1, double y1, double x2, double y2)
        {
            X1 = x1;
            Y1 = y1;
            X2 = x2;
            Y2 = y2;
        }

        public bool IsHorizontal
        {
            get { return Math.Abs(Y2 - Y1) < 1e-9; }
        }

        public double Length
        {
            get
            {
                double dx = X2 - X1;
                double dy = Y2 - Y1;
                return Math.Sqrt(dx * dx + dy * dy);
            }
        }

        /// <summary>折返成 (x1,y1) 在 (x2,y2) 左/上方的方向，方便比较与去重。</summary>
        public MmSegment Normalize()
        {
            if (X1 > X2 || (Math.Abs(X1 - X2) < 1e-9 && Y1 > Y2))
            {
                return new MmSegment(X2, Y2, X1, Y1);
            }

            return this;
        }

        public override string ToString()
        {
            return string.Format("({0:0.##},{1:0.##})-({2:0.##},{3:0.##})", X1, Y1, X2, Y2);
        }
    }

    /// <summary>
    /// 文字的锚点：局部坐标（Y 向下）里某个格子的文字应该插在哪儿，
    /// 以及该用哪种对齐方式。EPLAN 的 JustificationType 映射放在 TableBuilder。
    /// </summary>
    public struct TextAnchor
    {
        public double X;
        public double Y;
        public CellHorizontalAlign Horizontal;
        public CellVerticalAlign Vertical;

        public TextAnchor(double x, double y, CellHorizontalAlign horizontal, CellVerticalAlign vertical)
        {
            X = x;
            Y = y;
            Horizontal = horizontal;
            Vertical = vertical;
        }

        public override string ToString()
        {
            return string.Format("({0:0.##},{1:0.##}) {2}/{3}", X, Y, Horizontal, Vertical);
        }
    }

    /// <summary>
    /// 纯几何计算层：格子矩形、需要画哪些线段、文字插在哪。
    /// <para>
    /// 这一层**完全不引用 EPLAN API**，输入 <see cref="TableModel"/>，输出 mm 坐标。
    /// 好处是合并单元格的线段隐藏逻辑可以被单独验证 —— 这类"少画一根线"的 bug
    /// 如果只能在 EPLAN 里肉眼看，排查代价非常高。
    /// </para>
    /// </summary>
    public static class TableLayout
    {
        private const double Epsilon = 1e-9;

        #region 格子矩形

        /// <summary>
        /// 取某格在表格中的矩形。若该格属于合并区，返回覆盖整个合并区的矩形
        /// （合并区里每个成员格拿到的都是同一个大矩形）。
        /// </summary>
        public static MmRect GetCellRect(TableModel model, int row, int column)
        {
            if (model == null)
            {
                return new MmRect();
            }

            if (row < 0 || column < 0 || row >= model.RowCount || column >= model.ColumnCount)
            {
                return new MmRect();
            }

            MergeRegion merge = model.FindMerge(row, column);
            if (merge == null)
            {
                return new MmRect(
                    model.GetColumnLeft(column),
                    model.GetRowTop(row),
                    model.GetColumnWidth(column),
                    model.GetRowHeight(row));
            }

            return new MmRect(
                model.GetColumnLeft(merge.Column),
                model.GetRowTop(merge.Row),
                SpanWidth(model, merge.Column, merge.ColumnSpan),
                SpanHeight(model, merge.Row, merge.RowSpan));
        }

        private static double SpanWidth(TableModel model, int firstColumn, int columnSpan)
        {
            double total = 0.0;
            for (int i = 0; i < columnSpan; i++)
            {
                total += model.GetColumnWidth(firstColumn + i);
            }

            return total;
        }

        private static double SpanHeight(TableModel model, int firstRow, int rowSpan)
        {
            double total = 0.0;
            for (int i = 0; i < rowSpan; i++)
            {
                total += model.GetRowHeight(firstRow + i);
            }

            return total;
        }

        #endregion

        #region 网格线段

        /// <summary>
        /// 算出这张表需要画的所有线段（局部坐标，Y 向下）。
        /// <para>
        /// 规则：某段网格线只有在它两侧的格子"不属于同一个合并区"时才画。
        /// 外边框两侧有一侧没有格子，所以总是画。
        /// 相邻且共线的可见段会合并成一条长线段，减少 EPLAN 里的图元数量。
        /// </para>
        /// </summary>
        public static List<MmSegment> ComputeSegments(TableModel model)
        {
            List<MmSegment> segments = new List<MmSegment>();

            if (model == null || model.RowCount == 0 || model.ColumnCount == 0)
            {
                return segments;
            }

            // 横线：行边界 0..RowCount
            for (int boundary = 0; boundary <= model.RowCount; boundary++)
            {
                double y = model.GetRowTop(boundary);
                int runStart = -1;

                for (int column = 0; column < model.ColumnCount; column++)
                {
                    bool visible = IsHorizontalEdgeVisible(model, boundary, column);

                    if (visible && runStart < 0)
                    {
                        runStart = column;
                    }
                    else if (!visible && runStart >= 0)
                    {
                        AppendHorizontal(segments, model, y, runStart, column - 1);
                        runStart = -1;
                    }
                }

                if (runStart >= 0)
                {
                    AppendHorizontal(segments, model, y, runStart, model.ColumnCount - 1);
                }
            }

            // 竖线：列边界 0..ColumnCount
            for (int boundary = 0; boundary <= model.ColumnCount; boundary++)
            {
                double x = model.GetColumnLeft(boundary);
                int runStart = -1;

                for (int row = 0; row < model.RowCount; row++)
                {
                    bool visible = IsVerticalEdgeVisible(model, boundary, row);

                    if (visible && runStart < 0)
                    {
                        runStart = row;
                    }
                    else if (!visible && runStart >= 0)
                    {
                        AppendVertical(segments, model, x, runStart, row - 1);
                        runStart = -1;
                    }
                }

                if (runStart >= 0)
                {
                    AppendVertical(segments, model, x, runStart, model.RowCount - 1);
                }
            }

            return segments;
        }

        /// <summary>
        /// 行边界 boundary（0..RowCount）上、第 column 列范围内的一段横线是否要画。
        /// </summary>
        public static bool IsHorizontalEdgeVisible(TableModel model, int boundary, int column)
        {
            int above = boundary - 1;
            int below = boundary;

            bool aboveExists = above >= 0 && above < model.RowCount;
            bool belowExists = below >= 0 && below < model.RowCount;

            // 表格上下外边框。
            if (aboveExists != belowExists)
            {
                return true;
            }

            if (!aboveExists)
            {
                return false;
            }

            // 两侧格子落在同一个合并区里 → 这根线是合并区内部的分隔线，不画。
            MergeRegion aboveMerge = model.FindMerge(above, column);
            MergeRegion belowMerge = model.FindMerge(below, column);

            if (aboveMerge != null && belowMerge != null && ReferenceEquals(aboveMerge, belowMerge))
            {
                return false;
            }

            return true;
        }

        /// <summary>
        /// 列边界 boundary（0..ColumnCount）上、第 row 行范围内的一段竖线是否要画。
        /// </summary>
        public static bool IsVerticalEdgeVisible(TableModel model, int boundary, int row)
        {
            int left = boundary - 1;
            int right = boundary;

            bool leftExists = left >= 0 && left < model.ColumnCount;
            bool rightExists = right >= 0 && right < model.ColumnCount;

            if (leftExists != rightExists)
            {
                return true;
            }

            if (!leftExists)
            {
                return false;
            }

            MergeRegion leftMerge = model.FindMerge(row, left);
            MergeRegion rightMerge = model.FindMerge(row, right);

            if (leftMerge != null && rightMerge != null && ReferenceEquals(leftMerge, rightMerge))
            {
                return false;
            }

            return true;
        }

        private static void AppendHorizontal(List<MmSegment> segments, TableModel model, double y, int firstColumn, int lastColumn)
        {
            double x1 = model.GetColumnLeft(firstColumn);
            double x2 = model.GetColumnLeft(lastColumn + 1);
            if (x2 - x1 > Epsilon)
            {
                segments.Add(new MmSegment(x1, y, x2, y));
            }
        }

        private static void AppendVertical(List<MmSegment> segments, TableModel model, double x, int firstRow, int lastRow)
        {
            double y1 = model.GetRowTop(firstRow);
            double y2 = model.GetRowTop(lastRow + 1);
            if (y2 - y1 > Epsilon)
            {
                segments.Add(new MmSegment(x, y1, x, y2));
            }
        }

        #endregion

        #region 文字定位

        /// <summary>
        /// 算出某格文字应该插在哪（局部坐标，Y 向下），并给出对齐方式。
        /// 合并区里的每个成员格都会返回同一个锚点。
        /// </summary>
        public static TextAnchor GetTextAnchor(TableModel model, int row, int column)
        {
            MmRect rect = GetCellRect(model, row, column);

            CellModel cell = model.GetCell(row, column);
            if (cell == null)
            {
                // 合并区的非左上角成员没有自己的内容，借原点格的对齐方式。
                MergeRegion merge = model.FindMerge(row, column);
                if (merge != null)
                {
                    cell = model.GetCell(merge.Row, merge.Column);
                }
            }

            CellHorizontalAlign horizontal = cell == null ? CellHorizontalAlign.Center : cell.HorizontalAlignment;
            CellVerticalAlign vertical = cell == null ? CellVerticalAlign.Middle : cell.VerticalAlignment;

            double margin = model.Style == null ? 1.0 : model.Style.TextMargin;
            if (margin < 0.0)
            {
                margin = 0.0;
            }

            // 边距不能超过格子的一半，否则极窄的格子里锚点会跑到格子外面。
            double maxMarginX = Math.Max(0.0, rect.Width * 0.5 - 0.01);
            double maxMarginY = Math.Max(0.0, rect.Height * 0.5 - 0.01);
            double marginX = Math.Min(margin, maxMarginX);
            double marginY = Math.Min(margin, maxMarginY);

            double x;
            switch (horizontal)
            {
                case CellHorizontalAlign.Left:
                    x = rect.Left + marginX;
                    break;
                case CellHorizontalAlign.Right:
                    x = rect.Right - marginX;
                    break;
                default:
                    x = rect.CenterX;
                    break;
            }

            double y;
            switch (vertical)
            {
                case CellVerticalAlign.Top:
                    y = rect.Top + marginY;
                    break;
                case CellVerticalAlign.Bottom:
                    y = rect.Bottom - marginY;
                    break;
                default:
                    y = rect.CenterY;
                    break;
            }

            return new TextAnchor(x, y, horizontal, vertical);
        }

        #endregion

        #region 坐标换算

        /// <summary>
        /// 局部坐标（Y 向下）→ EPLAN 页面坐标（Y 向上）。
        /// <para>
        /// EPLAN 图页的 Y 轴向上增长，而表格模型按"从左上角往下排"记录。
        /// 这是唯一需要翻转的地方，所有几何计算都在局部坐标里完成。
        /// </para>
        /// </summary>
        public static void LocalToPage(TableModel model, double localX, double localYDown, out double pageX, out double pageY)
        {
            if (model == null)
            {
                pageX = localX;
                pageY = -localYDown;
                return;
            }

            pageX = model.OriginX + localX;
            pageY = model.OriginY - localYDown;
        }

        /// <summary>EPLAN 页面坐标 → 局部坐标（Y 向下）。</summary>
        public static void PageToLocal(TableModel model, double pageX, double pageY, out double localX, out double localYDown)
        {
            if (model == null)
            {
                localX = pageX;
                localYDown = -pageY;
                return;
            }

            localX = pageX - model.OriginX;
            localYDown = model.OriginY - pageY;
        }

        /// <summary>整张表在局部坐标里的外接矩形。</summary>
        public static MmRect GetTableRect(TableModel model)
        {
            if (model == null)
            {
                return new MmRect();
            }

            return new MmRect(0.0, 0.0, model.TotalWidth, model.TotalHeight);
        }

        /// <summary>页面坐标下点中哪个格子。返回 false 表示点在表格外。</summary>
        public static bool HitTestCell(TableModel model, double pageX, double pageY, out int row, out int column)
        {
            row = -1;
            column = -1;

            if (model == null)
            {
                return false;
            }

            double localX;
            double localY;
            PageToLocal(model, pageX, pageY, out localX, out localY);

            if (localX < 0.0 || localY < 0.0 || localX > model.TotalWidth || localY > model.TotalHeight)
            {
                return false;
            }

            row = FindIndex(model.RowHeights, localY);
            column = FindIndex(model.ColumnWidths, localX);

            return row >= 0 && column >= 0;
        }

        /// <summary>在一串累加长度里定位偏移量落在第几段。</summary>
        private static int FindIndex(List<double> sizes, double offset)
        {
            if (sizes == null)
            {
                return -1;
            }

            double accumulated = 0.0;
            for (int i = 0; i < sizes.Count; i++)
            {
                accumulated += sizes[i];
                if (offset <= accumulated + Epsilon)
                {
                    return i;
                }
            }

            return sizes.Count - 1;
        }

        #endregion

        #region 平均分布

        /// <summary>把 [firstIndex, lastIndex] 范围的列宽平均分布。</summary>
        public static void DistributeColumns(TableModel model, int firstIndex, int lastIndex)
        {
            if (model == null)
            {
                return;
            }

            ClampRange(ref firstIndex, ref lastIndex, model.ColumnCount);
            if (lastIndex <= firstIndex)
            {
                return;
            }

            double total = 0.0;
            for (int i = firstIndex; i <= lastIndex; i++)
            {
                total += model.ColumnWidths[i];
            }

            double each = total / (lastIndex - firstIndex + 1);
            double minimum = model.Style == null ? 2.0 : model.Style.MinColumnWidth;
            if (each < minimum)
            {
                each = minimum;
            }

            for (int i = firstIndex; i <= lastIndex; i++)
            {
                model.ColumnWidths[i] = each;
            }
        }

        /// <summary>把 [firstIndex, lastIndex] 范围的行高平均分布。</summary>
        public static void DistributeRows(TableModel model, int firstIndex, int lastIndex)
        {
            if (model == null)
            {
                return;
            }

            ClampRange(ref firstIndex, ref lastIndex, model.RowCount);
            if (lastIndex <= firstIndex)
            {
                return;
            }

            double total = 0.0;
            for (int i = firstIndex; i <= lastIndex; i++)
            {
                total += model.RowHeights[i];
            }

            double each = total / (lastIndex - firstIndex + 1);
            double minimum = model.Style == null ? 2.0 : model.Style.MinRowHeight;
            if (each < minimum)
            {
                each = minimum;
            }

            for (int i = firstIndex; i <= lastIndex; i++)
            {
                model.RowHeights[i] = each;
            }
        }

        private static void ClampRange(ref int first, ref int last, int count)
        {
            if (first > last)
            {
                int temp = first;
                first = last;
                last = temp;
            }

            if (first < 0)
            {
                first = 0;
            }

            if (last > count - 1)
            {
                last = count - 1;
            }
        }

        #endregion

        #region 尺寸吸附

        /// <summary>把尺寸按步长吸附。step <= 0 时不吸附。</summary>
        public static double Snap(double value, double step)
        {
            if (step <= Epsilon)
            {
                return value;
            }

            return Math.Round(value / step) * step;
        }

        /// <summary>把尺寸吸附到步长，并保证不小于最小值。</summary>
        public static double SnapSize(double value, double step, double minimum)
        {
            double snapped = Snap(value, step);
            if (snapped < minimum)
            {
                snapped = minimum;
            }

            return snapped;
        }

        #endregion

        #region 文字换行估算

        /// <summary>
        /// 粗估一段文字在给定宽度里要折成几行。
        /// 只用于给 EPLAN 的 Text 预留高度与判断是否溢出，不追求精确排版：
        /// 中文按 1 个字号宽，ASCII 按 0.55 个字号宽。
        /// </summary>
        public static List<string> WrapText(string text, double availableWidth, double fontHeight)
        {
            List<string> lines = new List<string>();

            if (text == null)
            {
                return lines;
            }

            if (availableWidth <= Epsilon || fontHeight <= Epsilon)
            {
                string[] rawLines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
                for (int i = 0; i < rawLines.Length; i++)
                {
                    lines.Add(rawLines[i]);
                }

                return lines;
            }

            string[] paragraphs = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            for (int p = 0; p < paragraphs.Length; p++)
            {
                string paragraph = paragraphs[p];
                if (paragraph.Length == 0)
                {
                    lines.Add(string.Empty);
                    continue;
                }

                System.Text.StringBuilder current = new System.Text.StringBuilder();
                double currentWidth = 0.0;

                for (int i = 0; i < paragraph.Length; i++)
                {
                    char ch = paragraph[i];
                    double charWidth = EstimateCharWidth(ch, fontHeight);

                    if (currentWidth + charWidth > availableWidth && current.Length > 0)
                    {
                        lines.Add(current.ToString());
                        current.Length = 0;
                        currentWidth = 0.0;
                    }

                    current.Append(ch);
                    currentWidth += charWidth;
                }

                lines.Add(current.ToString());
            }

            return lines;
        }

        /// <summary>单字符宽度估算（mm）。</summary>
        public static double EstimateCharWidth(char ch, double fontHeight)
        {
            if (ch == '\t')
            {
                return fontHeight * 2.0;
            }

            // 中日韩文字与全角标点按一格算。
            if (ch >= 0x2E80)
            {
                return fontHeight;
            }

            return fontHeight * 0.55;
        }

        #endregion
    }
}
