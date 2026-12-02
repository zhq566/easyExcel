using System;
using System.Collections.Generic;
using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel;
using Eplan.EplApi.DataModel.Graphics;
using EasyExcelTool.Models;

namespace EasyExcelTool.Services
{
    /// <summary>
    /// 识别结果。成功后 <see cref="Model"/> 与 <see cref="TablePlacements"/> 都可用。
    /// </summary>
    public sealed class TableRecognitionResult
    {
        public TableRecognitionResult()
        {
            Warnings = new List<string>();
            TablePlacements = new Placement[0];
        }

        public bool Success { get; set; }

        /// <summary>失败原因（中文，可直接显示给用户）。</summary>
        public string Reason { get; set; }

        /// <summary>还原出来的表格模型。失败时为 null。</summary>
        public TableModel Model { get; set; }

        /// <summary>
        /// 构成这张表的图元（横线、竖线、文字）。替换时按这个列表删除，
        /// 只删识别过的对象，选择集里夹带的其他对象一概不动。
        /// </summary>
        public Placement[] TablePlacements { get; set; }

        public int LineCount { get; set; }

        public int TextCount { get; set; }

        public List<string> Warnings { get; private set; }
    }

    /// <summary>
    /// 把图纸上已插入的表格图元<b>反算</b>回 <see cref="TableModel"/>。
    /// <para>
    /// <b>为什么不用「导出临时宏再读回来」</b>：<c>.ema</c> 只是那批线和文字的打包格式，
    /// 里面并没有比图上更多的信息，而且 2.9.4 没有公开的宏读取 API。
    /// 真正的难点是「把一堆线和文字认回成网格」，这一步无论走不走宏都省不掉，
    /// 所以直接读选中的图元，少一次落盘和一次撤销记录。
    /// </para>
    /// <para>
    /// <b>能被完整还原的信息</b>（都是 <see cref="TableBuilder"/> 写进去的）：
    /// 列宽行高（线的端点坐标去重排序）、合并单元格（相邻格子之间缺线）、
    /// 单元格文字与对齐（文字的定位点落在哪一格 + Justification）、
    /// 字号、粗体斜体、字体编号、线宽、文字边距、表格左上角。
    /// </para>
    /// <para>
    /// <b>唯一会丢的情况</b>：某条列分界线在<b>每一行</b>都被合并吃掉时，这两列会被认成一列 ——
    /// 但画出来的样子完全一样，不影响结果。
    /// </para>
    /// <para>
    /// <b>识别失败一律返回明确原因，绝不硬猜</b>：宁可让用户重新框选，
    /// 也不要把一张猜错的表覆盖掉原图（原图这一刻已经被删了，猜错就是数据丢失）。
    /// </para>
    /// </summary>
    public static class TableRecognizer
    {
        /// <summary>
        /// 坐标合并容差（mm）。同一个网格边界上的线，落库后坐标可能有极小的浮点差异。
        /// 0.05mm 远小于任何真实行高列宽，不会把两条不同的边界并到一起。
        /// </summary>
        private const double CoordinateTolerance = 0.05;

        /// <summary>线段覆盖判断的容差（mm）。线段端点允许差一点点，才算覆盖了一整段边界。</summary>
        private const double CoverageTolerance = 0.1;

        /// <summary>字号比较容差（mm）。</summary>
        private const double HeightTolerance = 0.05;

        /// <summary>文字定位点落在格子边界上时的容差（mm）。</summary>
        private const double HitTolerance = 0.01;

        /// <summary>样式默认值：读不到文字边距时用它。</summary>
        private const double DefaultTextMargin = 1.0;

        #region 内部结构

        /// <summary>横线：Y 相同，X 从 X1 到 X2（X1 <= X2）。</summary>
        private struct HorizontalSegment
        {
            public double Y;
            public double X1;
            public double X2;
            public double Width;
        }

        /// <summary>竖线：X 相同，Y 从 YMin 到 YMax（YMin <= YMax）。</summary>
        private struct VerticalSegment
        {
            public double X;
            public double YMin;
            public double YMax;
            public double Width;
        }

        /// <summary>一个「块」：普通格子或一整个合并区，用于把文字归位。</summary>
        private sealed class CellBlock
        {
            public int Row;
            public int Column;
            public int RowSpan;
            public int ColumnSpan;

            /// <summary>页面坐标下的块边界（Y 向上）。</summary>
            public double Left;
            public double Right;
            public double Top;
            public double Bottom;

            public bool Contains(double x, double y)
            {
                return x >= Left - HitTolerance && x <= Right + HitTolerance
                    && y >= Bottom - HitTolerance && y <= Top + HitTolerance;
            }
        }

        #endregion

        #region 对外入口

        /// <summary>
        /// 从选择集里的图元还原表格。
        /// <para>
        /// 不抛异常：所有失败都落到 <see cref="TableRecognitionResult.Reason"/> 与日志里。
        /// </para>
        /// </summary>
        public static TableRecognitionResult Recognize(IEnumerable<Placement> selection)
        {
            TableRecognitionResult result = new TableRecognitionResult();

            try
            {
                RecognizeCore(selection, result);
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("识别表格：未处理异常", ex);
                result.Success = false;
                result.Reason = "识别表格时发生异常：" + ex.Message;
            }

            if (!result.Success)
            {
                DiagnosticLogger.Warn("识别表格失败：" + (result.Reason ?? "(无原因)"));
            }

            return result;
        }

        #endregion

        #region 主流程

        private static void RecognizeCore(IEnumerable<Placement> selection, TableRecognitionResult result)
        {
            if (selection == null)
            {
                Fail(result, "没有选中任何内容");
                return;
            }

            // 1) 展开组、按类型分流
            List<Placement> all = new List<Placement>();
            CollectPlacements(selection, all, 0);

            if (all.Count == 0)
            {
                Fail(result, "选择集里没有可识别的图元（请先框选整张表格）");
                return;
            }

            List<HorizontalSegment> horizontals = new List<HorizontalSegment>();
            List<VerticalSegment> verticals = new List<VerticalSegment>();
            List<TextBase> texts = new List<TextBase>();
            List<Placement> recognized = new List<Placement>();

            int sloped = 0;
            int others = 0;

            for (int i = 0; i < all.Count; i++)
            {
                Placement placement = all[i];
                if (placement == null)
                {
                    continue;
                }

                TextBase text = placement as TextBase;
                if (text != null)
                {
                    texts.Add(text);
                    recognized.Add(placement);
                    continue;
                }

                Line line = placement as Line;
                if (line != null)
                {
                    HorizontalSegment horizontal;
                    VerticalSegment vertical;
                    int kind = ClassifyLine(line, out horizontal, out vertical);

                    if (kind == 1)
                    {
                        horizontals.Add(horizontal);
                        recognized.Add(placement);
                    }
                    else if (kind == 2)
                    {
                        verticals.Add(vertical);
                        recognized.Add(placement);
                    }
                    else
                    {
                        // 斜线不是本插件画的，认不出来就不动它，但整张表照样判失败：
                        // 它多半压在表格范围内，留着会和重建后的表格叠在一起。
                        sloped++;
                    }

                    continue;
                }

                others++;
            }

            if (sloped > 0)
            {
                Fail(result, string.Format(
                    "选中范围内有 {0} 条斜线，无法识别成表格。请只框选 easyExcel 插入的表格。", sloped));
                return;
            }

            if (horizontals.Count < 2 || verticals.Count < 2)
            {
                Fail(result, string.Format(
                    "选中的线不足以构成表格（横线 {0} 条、竖线 {1} 条，至少各需 2 条）。"
                    + "请框选整张表格后重试。",
                    horizontals.Count, verticals.Count));
                return;
            }

            if (others > 0)
            {
                result.Warnings.Add(string.Format(
                    "选择集里有 {0} 个非线非文字的对象（符号等），已忽略。", others));
            }

            // 2) 边界坐标：竖线给出列边界，横线给出行边界
            List<double> xEdges = Cluster(CollectX(verticals));
            List<double> yEdges = Cluster(CollectY(horizontals));

            // EPLAN 的 Y 向上，行是自上而下，所以降序排列。
            yEdges.Sort();
            yEdges.Reverse();

            int columns = xEdges.Count - 1;
            int rows = yEdges.Count - 1;

            if (columns < 1 || rows < 1)
            {
                Fail(result, "线段的坐标无法构成网格（列数或行数为 0）。");
                return;
            }

            DiagnosticLogger.Info(string.Format(
                "识别表格：网格 {0} 行 x {1} 列，横线 {2} 条，竖线 {3} 条，文字 {4} 个",
                rows, columns, horizontals.Count, verticals.Count, texts.Count));

            // 3) 每条边界是否存在
            bool[,] hEdge = BuildHorizontalEdges(horizontals, xEdges, yEdges, rows, columns);
            bool[,] vEdge = BuildVerticalEdges(verticals, xEdges, yEdges, rows, columns);

            string frameProblem;
            if (!CheckOuterFrame(hEdge, vEdge, rows, columns, out frameProblem))
            {
                Fail(result, frameProblem);
                return;
            }

            // 4) 合并区：相邻格子之间没有线 → 属于同一块
            List<CellBlock> blocks = BuildBlocks(hEdge, vEdge, xEdges, yEdges, rows, columns, out frameProblem);
            if (blocks == null)
            {
                Fail(result, frameProblem);
                return;
            }

            // 5) 组装模型
            TableModel model = BuildModel(
                xEdges, yEdges, rows, columns, blocks, texts, horizontals, verticals, recognized, result);

            if (model == null)
            {
                return;
            }

            result.Model = model;
            result.LineCount = horizontals.Count + verticals.Count;
            result.TextCount = texts.Count;
            result.Success = true;

            DiagnosticLogger.Info("识别表格成功：" + model);
        }

        #endregion

        #region 收集与分类

        /// <summary>
        /// 展开选择集：组要逐层拆成成员，否则拿到的只是一个 <see cref="Group"/>。
        /// <para>
        /// 用 <c>ObjectIdentifier</c> 去重，防止同一个图元被组和选择集各报一次。
        /// </para>
        /// </summary>
        private static void CollectPlacements(IEnumerable<Placement> source, List<Placement> output, int depth)
        {
            // 去重集合必须跨层共享：组和它的成员常常同时出现在选择集里，
            // 若每层各建一个 HashSet，每条线都会被计两次，坐标聚簇后会出现重影边。
            CollectPlacements(source, output, new HashSet<long>(), depth);
        }
    
        private static void CollectPlacements(
            IEnumerable<Placement> source, List<Placement> output, HashSet<long> seenId, int depth)
        {
            if (source == null || depth > 8)
            {
                return;
            }
    
            foreach (Placement placement in source)
            {
                if (placement == null)
                {
                    continue;
                }

                long id;
                try
                {
                    id = placement.ObjectIdentifier;
                }
                catch
                {
                    id = 0;
                }

                if (id != 0 && !seenId.Add(id))
                {
                    continue;
                }

                Group group = placement as Group;
                if (group != null)
                {
                    Placement[] members = null;
                    try
                    {
                        members = group.SubPlacements;
                    }
                    catch (Exception ex)
                    {
                        DiagnosticLogger.Warn("识别表格：读取组成员失败：" + ex.Message);
                    }

                    if (members != null && members.Length > 0)
                    {
                        CollectPlacements(members, output, seenId, depth + 1);
                        continue;
                    }

                    // 空组没有成员，跳过即可
                    continue;
                }

                output.Add(placement);
            }
        }

        /// <summary>
        /// 判定一条线是横线、竖线还是斜线。
        /// 返回 1 = 横线，2 = 竖线，0 = 斜线（不参与识别）。
        /// </summary>
        private static int ClassifyLine(Line line, out HorizontalSegment horizontal, out VerticalSegment vertical)
        {
            horizontal = new HorizontalSegment();
            vertical = new VerticalSegment();

            PointD start;
            PointD end;
            try
            {
                start = line.StartPoint;
                end = line.EndPoint;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("识别表格：读取线段端点失败：" + ex.Message);
                return 0;
            }

            double width = ReadLineWidth(line);

            double dx = Math.Abs(end.X - start.X);
            double dy = Math.Abs(end.Y - start.Y);

            if (dy <= CoordinateTolerance)
            {
                horizontal.Y = (start.Y + end.Y) * 0.5;
                horizontal.X1 = Math.Min(start.X, end.X);
                horizontal.X2 = Math.Max(start.X, end.X);
                horizontal.Width = width;
                return 1;
            }

            if (dx <= CoordinateTolerance)
            {
                vertical.X = (start.X + end.X) * 0.5;
                vertical.YMin = Math.Min(start.Y, end.Y);
                vertical.YMax = Math.Max(start.Y, end.Y);
                vertical.Width = width;
                return 2;
            }

            return 0;
        }

        /// <summary>
        /// 读线宽。<see cref="Line.Width"/> 与 <c>Pen.Width</c> 写入时是同一个值，
        /// 优先用 <c>Pen.Width</c>（它才是 GED 真正渲染的宽度），读不到再退回 <c>Width</c>。
        /// </summary>
        private static double ReadLineWidth(Line line)
        {
            try
            {
                Pen pen = line.Pen;
                if (pen != null && pen.Width > 0.0)
                {
                    return pen.Width;
                }
            }
            catch
            {
                // Pen 不一定存在，忽略
            }

            try
            {
                if (line.Width > 0.0)
                {
                    return line.Width;
                }
            }
            catch
            {
                // 读不到按 0 处理，后面会用默认线宽
            }

            return 0.0;
        }

        private static double[] CollectX(List<VerticalSegment> verticals)
        {
            double[] values = new double[verticals.Count];
            for (int i = 0; i < verticals.Count; i++)
            {
                values[i] = verticals[i].X;
            }

            return values;
        }

        private static double[] CollectY(List<HorizontalSegment> horizontals)
        {
            double[] values = new double[horizontals.Count];
            for (int i = 0; i < horizontals.Count; i++)
            {
                values[i] = horizontals[i].Y;
            }

            return values;
        }

        /// <summary>
        /// 把一组坐标按容差合并成「边界坐标」：排序后凡相邻差值不超过容差的算同一条边界，
        /// 取平均值作为代表坐标。
        /// </summary>
        private static List<double> Cluster(double[] values)
        {
            List<double> sorted = new List<double>(values);
            sorted.Sort();

            List<double> result = new List<double>();

            int i = 0;
            while (i < sorted.Count)
            {
                double sum = sorted[i];
                int count = 1;
                int j = i + 1;

                while (j < sorted.Count && sorted[j] - sorted[j - 1] <= CoordinateTolerance)
                {
                    sum += sorted[j];
                    count++;
                    j++;
                }

                result.Add(sum / count);
                i = j;
            }

            return result;
        }

        #endregion

        #region 边界存在性

        /// <summary>
        /// <c>hEdge[r, c]</c>：第 r 条行边界（0 = 表格上边框）在第 c 列范围内是否有实线。
        /// </summary>
        private static bool[,] BuildHorizontalEdges(
            List<HorizontalSegment> horizontals, List<double> xEdges, List<double> yEdges, int rows, int columns)
        {
            bool[,] edge = new bool[rows + 1, columns];

            for (int boundary = 0; boundary <= rows; boundary++)
            {
                double y = yEdges[boundary];

                for (int c = 0; c < columns; c++)
                {
                    double x1 = xEdges[c];
                    double x2 = xEdges[c + 1];

                    for (int i = 0; i < horizontals.Count; i++)
                    {
                        HorizontalSegment segment = horizontals[i];
                        if (Math.Abs(segment.Y - y) <= CoordinateTolerance
                            && segment.X1 <= x1 + CoverageTolerance
                            && segment.X2 >= x2 - CoverageTolerance)
                        {
                            edge[boundary, c] = true;
                            break;
                        }
                    }
                }
            }

            return edge;
        }

        /// <summary>
        /// <c>vEdge[c, r]</c>：第 c 条列边界（0 = 表格左边框）在第 r 行范围内是否有实线。
        /// </summary>
        private static bool[,] BuildVerticalEdges(
            List<VerticalSegment> verticals, List<double> xEdges, List<double> yEdges, int rows, int columns)
        {
            bool[,] edge = new bool[columns + 1, rows];

            for (int boundary = 0; boundary <= columns; boundary++)
            {
                double x = xEdges[boundary];

                for (int r = 0; r < rows; r++)
                {
                    // Y 向上且 yEdges 有序降序：第 r 行从 yEdges[r]（上）到 yEdges[r+1]（下）
                    double top = yEdges[r];
                    double bottom = yEdges[r + 1];

                    for (int i = 0; i < verticals.Count; i++)
                    {
                        VerticalSegment segment = verticals[i];
                        if (Math.Abs(segment.X - x) <= CoordinateTolerance
                            && segment.YMin <= bottom + CoverageTolerance
                            && segment.YMax >= top - CoverageTolerance)
                        {
                            edge[boundary, r] = true;
                            break;
                        }
                    }
                }
            }

            return edge;
        }

        /// <summary>外框必须完整：缺一条外框线说明选中的不是一张完整的表。</summary>
        private static bool CheckOuterFrame(
            bool[,] hEdge, bool[,] vEdge, int rows, int columns, out string problem)
        {
            problem = null;

            for (int c = 0; c < columns; c++)
            {
                if (!hEdge[0, c])
                {
                    problem = string.Format("表格上边框在第 {0} 列处缺失，无法识别成表格。", c + 1);
                    return false;
                }

                if (!hEdge[rows, c])
                {
                    problem = string.Format("表格下边框在第 {0} 列处缺失，无法识别成表格。", c + 1);
                    return false;
                }
            }

            for (int r = 0; r < rows; r++)
            {
                if (!vEdge[0, r])
                {
                    problem = string.Format("表格左边框在第 {0} 行处缺失，无法识别成表格。", r + 1);
                    return false;
                }

                if (!vEdge[columns, r])
                {
                    problem = string.Format("表格右边框在第 {0} 行处缺失，无法识别成表格。", r + 1);
                    return false;
                }
            }

            return true;
        }

        #endregion

        #region 合并区还原

        /// <summary>
        /// 用并查集把「之间没有线」的相邻格子连成块，再检查每一块都是规整的矩形。
        /// <para>
        /// 规则与 <see cref="TableLayout.IsHorizontalEdgeVisible"/> 正好相反：
        /// 写入时"同一合并区内部的分隔线不画"，读取时就"缺线 = 同一合并区"。
        /// </para>
        /// <para>
        /// <b>为什么必须验矩形</b>：如果只是某条边框被手工删掉了（不是合并），
        /// 并查集会连出一个 L 形或凹形，那不是合法的合并区。这种情况下硬猜会画错，
        /// 直接报错让用户重新框选更安全。
        /// </para>
        /// </summary>
        private static List<CellBlock> BuildBlocks(
            bool[,] hEdge, bool[,] vEdge,
            List<double> xEdges, List<double> yEdges,
            int rows, int columns, out string problem)
        {
            problem = null;

            int cellCount = rows * columns;
            int[] parent = new int[cellCount];
            for (int i = 0; i < cellCount; i++)
            {
                parent[i] = i;
            }

            // 纵向相邻：行边界 boundary = r（r 从 1 起，外框已在前面校验过）
            for (int r = 1; r < rows; r++)
            {
                for (int c = 0; c < columns; c++)
                {
                    if (!hEdge[r, c])
                    {
                        Union(parent, (r - 1) * columns + c, r * columns + c);
                    }
                }
            }

            // 横向相邻：列边界 boundary = c（c 从 1 起）
            for (int c = 1; c < columns; c++)
            {
                for (int r = 0; r < rows; r++)
                {
                    if (!vEdge[c, r])
                    {
                        Union(parent, r * columns + (c - 1), r * columns + c);
                    }
                }
            }

            // 汇总每块的边界
            Dictionary<int, int[]> bounds = new Dictionary<int, int[]>();
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < columns; c++)
                {
                    int root = Find(parent, r * columns + c);
                    int[] box;
                    if (!bounds.TryGetValue(root, out box))
                    {
                        box = new int[] { r, r, c, c, 0 };  // minRow, maxRow, minCol, maxCol, count
                        bounds[root] = box;
                    }

                    if (r < box[0]) { box[0] = r; }
                    if (r > box[1]) { box[1] = r; }
                    if (c < box[2]) { box[2] = c; }
                    if (c > box[3]) { box[3] = c; }
                    box[4] = box[4] + 1;
                }
            }

            List<CellBlock> blocks = new List<CellBlock>();

            foreach (KeyValuePair<int, int[]> pair in bounds)
            {
                int[] box = pair.Value;
                int rowSpan = box[1] - box[0] + 1;
                int columnSpan = box[3] - box[2] + 1;

                if (rowSpan * columnSpan != box[4])
                {
                    problem = string.Format(
                        "第 {0} 行第 {1} 列附近的分隔线不完整（合并区不是矩形），无法识别成表格。",
                        box[0] + 1, box[2] + 1);
                    return null;
                }

                CellBlock block = new CellBlock();
                block.Row = box[0];
                block.Column = box[2];
                block.RowSpan = rowSpan;
                block.ColumnSpan = columnSpan;
                block.Left = xEdges[box[2]];
                block.Right = xEdges[box[3] + 1];
                block.Top = yEdges[box[0]];
                block.Bottom = yEdges[box[1] + 1];

                blocks.Add(block);
            }

            return blocks;
        }

        private static int Find(int[] parent, int value)
        {
            while (parent[value] != value)
            {
                // 路径压缩：一次跳两级，长链也能快速收敛
                parent[value] = parent[parent[value]];
                value = parent[value];
            }

            return value;
        }

        private static void Union(int[] parent, int a, int b)
        {
            int rootA = Find(parent, a);
            int rootB = Find(parent, b);
            if (rootA != rootB)
            {
                parent[rootB] = rootA;
            }
        }

        #endregion

        #region 组装模型

        private static TableModel BuildModel(
            List<double> xEdges, List<double> yEdges,
            int rows, int columns,
            List<CellBlock> blocks,
            List<TextBase> texts,
            List<HorizontalSegment> horizontals, List<VerticalSegment> verticals,
            List<Placement> recognized,
            TableRecognitionResult result)
        {
            TableModel model = TableModel.CreateEmpty(rows, columns);

            // 几何：先在页面上定位，再换算成模型的左上角原点
            model.OriginX = xEdges[0];
            model.OriginY = yEdges[0];

            for (int c = 0; c < columns; c++)
            {
                model.ColumnWidths[c] = xEdges[c + 1] - xEdges[c];
            }

            for (int r = 0; r < rows; r++)
            {
                model.RowHeights[r] = yEdges[r] - yEdges[r + 1];
            }

            model.Style = BuildStyle(texts, horizontals, verticals);

            // 文字归位：按定位点找它落在哪个块里
            Dictionary<CellBlock, List<TextBase>> grouped = new Dictionary<CellBlock, List<TextBase>>();

            for (int i = 0; i < texts.Count; i++)
            {
                TextBase text = texts[i];

                double x;
                double y;
                if (!TryReadLocation(text, out x, out y))
                {
                    result.Warnings.Add("有 1 个文字读不到定位点，已跳过。");
                    continue;
                }

                CellBlock block = FindBlock(blocks, x, y);
                if (block == null)
                {
                    Fail(result, string.Format(
                        "有文字的位置 ({0:0.##}, {1:0.##}) 不在表格范围内（可能选中了表格外的内容）。"
                        + "请只框选表格后重试。", x, y));
                    return null;
                }

                List<TextBase> list;
                if (!grouped.TryGetValue(block, out list))
                {
                    list = new List<TextBase>();
                    grouped[block] = list;
                }

                list.Add(text);
            }

            // 合并区先登记，再写文字 —— 顺序反了 MergeRegion 会把非原点格的内容清掉。
            for (int i = 0; i < blocks.Count; i++)
            {
                CellBlock block = blocks[i];
                if (block.RowSpan <= 1 && block.ColumnSpan <= 1)
                {
                    continue;
                }

                model.Merges.Add(new MergeRegion(block.Row, block.Column, block.RowSpan, block.ColumnSpan));
            }

            foreach (KeyValuePair<CellBlock, List<TextBase>> pair in grouped)
            {
                ApplyTexts(model, pair.Key, pair.Value, result);
            }

            // 边距只能从「贴边对齐」的文字反推，全是居中时保持默认。
            model.Style.TextMargin = ResolveTextMargin(model, grouped);

            recognized.Sort(ComparePlacements);
            result.TablePlacements = recognized.ToArray();

            return model;
        }

        /// <summary>给一个块写入文字。同一个块里有多个文字时按自上而下、自左而右拼成多行。</summary>
        private static void ApplyTexts(
            TableModel model, CellBlock block, List<TextBase> texts, TableRecognitionResult result)
        {
            texts.Sort(CompareTextsByPosition);

            CellModel cell = model.GetCell(block.Row, block.Column);
            if (cell == null)
            {
                return;
            }

            System.Text.StringBuilder builder = new System.Text.StringBuilder();
            bool bold = false;
            bool italic = false;
            double height = 0.0;
            int fontIndex = -1;

            for (int i = 0; i < texts.Count; i++)
            {
                TextBase text = texts[i];

                string content = EplanTextReader.NormalizeContent(EplanTextReader.ReadContent(text));
                if (builder.Length > 0 && content.Length > 0)
                {
                    builder.Append('\n');
                }

                builder.Append(content);

                bool textBold;
                bool textItalic;
                EplanTextReader.ReadFontFlags(text, out textBold, out textItalic);
                bold = bold || textBold;
                italic = italic || textItalic;

                if (height <= 0.0)
                {
                    height = ReadHeight(text);
                }

                if (fontIndex < 0)
                {
                    fontIndex = EplanTextReader.ReadUiFontIndex(text);
                }
            }

            cell.Text = builder.ToString();

            CellHorizontalAlign horizontal;
            CellVerticalAlign vertical;
            ToAlignment(texts[0], out horizontal, out vertical);
            cell.HorizontalAlignment = horizontal;
            cell.VerticalAlignment = vertical;

            // 与表格样式不同的部分才记在格子上，其余继续继承样式，模型更干净。
            if (height > 0.0 && Math.Abs(height - model.Style.FontHeight) > HeightTolerance)
            {
                cell.FontHeight = height;
            }

            // 注意方向的单向性：CellModel.Bold 只有一个 bool，
            // 写入时是 `cell.Bold || style.Bold`（继承语义），没有"显式取消样式粗体"的表达方式。
            //   • 样式不粗体、本格粗体   → cell.Bold = true，能还原；
            //   • 样式粗体、  本格不粗体 → cell.Bold = false 等于没设，重建后会被样式重新染成粗体。
            // 后一种情况无法表达，只能记警告，不能假装还原成功。
            if (bold)
            {
                if (!model.Style.Bold)
                {
                    cell.Bold = true;
                }
            }
            else if (model.Style.Bold)
            {
                result.Warnings.Add(string.Format(
                    "第 {0} 行第 {1} 列的文字是常规体，但整张表按粗体处理，重建后这一格会变成粗体。",
                    block.Row + 1, block.Column + 1));
            }

            if (italic)
            {
                if (!model.Style.Italic)
                {
                    cell.Italic = true;
                }
            }
            else if (model.Style.Italic)
            {
                result.Warnings.Add(string.Format(
                    "第 {0} 行第 {1} 列的文字不是斜体，但整张表按斜体处理，重建后这一格会变成斜体。",
                    block.Row + 1, block.Column + 1));
            }

            if (fontIndex > 0 && fontIndex != model.Style.FontIndex)
            {
                // CellModel 没有独立字体项，这里只能记警告：混合字体的表格重建后会统一成样式字体。
                result.Warnings.Add(string.Format(
                    "第 {0} 行第 {1} 列的文字使用了字体{2}，与表格其他部分不同，重建后将统一为字体{3}。",
                    block.Row + 1, block.Column + 1, fontIndex, model.Style.FontIndex));
            }
        }

        /// <summary>
        /// 样式取「多数值」：一张表里绝大多数线宽/字号/字体是一致的，
        /// 个别不同的格子在 <see cref="ApplyTexts"/> 里单独记录。
        /// </summary>
        private static TableStyle BuildStyle(
            List<TextBase> texts,
            List<HorizontalSegment> horizontals,
            List<VerticalSegment> verticals)
        {
            TableStyle style = new TableStyle();

            double width = ModeOfLineWidth(horizontals, verticals);
            if (width > 0.0)
            {
                style.LineWidth = width;
            }

            double height = ModeOfTextHeight(texts);
            if (height > 0.0)
            {
                style.FontHeight = height;
            }

            int fontIndex = ModeOfFontIndex(texts);
            if (fontIndex > 0)
            {
                style.FontIndex = fontIndex;
            }

            int boldCount = 0;
            int italicCount = 0;
            for (int i = 0; i < texts.Count; i++)
            {
                bool textBold;
                bool textItalic;
                EplanTextReader.ReadFontFlags(texts[i], out textBold, out textItalic);
                if (textBold) { boldCount++; }
                if (textItalic) { italicCount++; }
            }

            style.Bold = texts.Count > 0 && boldCount * 2 > texts.Count;
            style.Italic = texts.Count > 0 && italicCount * 2 > texts.Count;

            // 图层名不还原：Line.Layer 在同名图层被改名/删除时会抛异常，
            // 而还原错图层的代价（线看不见）远大于收益，统一沿用页面默认图层。
            return style;
        }

        #endregion

        #region 属性读取与统计

        private static bool TryReadLocation(TextBase text, out double x, out double y)
        {
            x = 0.0;
            y = 0.0;

            try
            {
                PointD location = text.Location;
                if (double.IsNaN(location.X) || double.IsNaN(location.Y))
                {
                    return false;
                }

                x = location.X;
                y = location.Y;
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static double ReadHeight(TextBase text)
        {
            try
            {
                return text.Height;
            }
            catch
            {
                return 0.0;
            }
        }

        /// <summary>EPLAN 的 Justification → 插件的水平/垂直对齐。</summary>
        private static void ToAlignment(
            TextBase text, out CellHorizontalAlign horizontal, out CellVerticalAlign vertical)
        {
            horizontal = CellHorizontalAlign.Center;
            vertical = CellVerticalAlign.Middle;

            TextBase.JustificationType justification;
            try
            {
                justification = text.Justification;
            }
            catch
            {
                return;
            }

            switch (justification)
            {
                case TextBase.JustificationType.TopLeft:
                case TextBase.JustificationType.MiddleLeft:
                case TextBase.JustificationType.BottomLeft:
                    horizontal = CellHorizontalAlign.Left;
                    break;

                case TextBase.JustificationType.TopRight:
                case TextBase.JustificationType.MiddleRight:
                case TextBase.JustificationType.BottomRight:
                    horizontal = CellHorizontalAlign.Right;
                    break;

                default:
                    horizontal = CellHorizontalAlign.Center;
                    break;
            }

            switch (justification)
            {
                case TextBase.JustificationType.TopLeft:
                case TextBase.JustificationType.TopCenter:
                case TextBase.JustificationType.TopRight:
                    vertical = CellVerticalAlign.Top;
                    break;

                case TextBase.JustificationType.BottomLeft:
                case TextBase.JustificationType.BottomCenter:
                case TextBase.JustificationType.BottomRight:
                    vertical = CellVerticalAlign.Bottom;
                    break;

                default:
                    vertical = CellVerticalAlign.Middle;
                    break;
            }
        }

        private static CellBlock FindBlock(List<CellBlock> blocks, double x, double y)
        {
            for (int i = 0; i < blocks.Count; i++)
            {
                if (blocks[i].Contains(x, y))
                {
                    return blocks[i];
                }
            }

            return null;
        }

        /// <summary>从贴边对齐的文字反推边距；全都居中时保持默认值。</summary>
        private static double ResolveTextMargin(
            TableModel model, Dictionary<CellBlock, List<TextBase>> grouped)
        {
            double margin = 0.0;

            foreach (KeyValuePair<CellBlock, List<TextBase>> pair in grouped)
            {
                CellBlock block = pair.Key;
                TextBase text = pair.Value[0];

                double x;
                double y;
                if (!TryReadLocation(text, out x, out y))
                {
                    continue;
                }

                CellHorizontalAlign horizontal;
                CellVerticalAlign vertical;
                ToAlignment(text, out horizontal, out vertical);

                if (horizontal == CellHorizontalAlign.Left)
                {
                    margin = Math.Max(margin, x - block.Left);
                }
                else if (horizontal == CellHorizontalAlign.Right)
                {
                    margin = Math.Max(margin, block.Right - x);
                }

                if (vertical == CellVerticalAlign.Top)
                {
                    margin = Math.Max(margin, block.Top - y);
                }
                else if (vertical == CellVerticalAlign.Bottom)
                {
                    margin = Math.Max(margin, y - block.Bottom);
                }
            }

            if (margin <= 0.0)
            {
                return DefaultTextMargin;
            }

            // 反推值不可能超过最小格子的一半，超了说明测量到了异常数据，退回默认。
            double smallest = SmallestHalfExtent(model);
            if (smallest > 0.0 && margin > smallest)
            {
                return DefaultTextMargin;
            }

            return Math.Round(margin, 2);
        }

        private static double SmallestHalfExtent(TableModel model)
        {
            double smallest = double.MaxValue;

            for (int c = 0; c < model.ColumnCount; c++)
            {
                smallest = Math.Min(smallest, model.ColumnWidths[c] * 0.5);
            }

            for (int r = 0; r < model.RowCount; r++)
            {
                smallest = Math.Min(smallest, model.RowHeights[r] * 0.5);
            }

            return smallest == double.MaxValue ? 0.0 : smallest;
        }

        private static double ModeOfLineWidth(
            List<HorizontalSegment> horizontals, List<VerticalSegment> verticals)
        {
            Dictionary<double, int> counts = new Dictionary<double, int>();

            for (int i = 0; i < horizontals.Count; i++)
            {
                AddCount(counts, Math.Round(horizontals[i].Width, 3));
            }

            for (int i = 0; i < verticals.Count; i++)
            {
                AddCount(counts, Math.Round(verticals[i].Width, 3));
            }

            return ModeOf(counts);
        }

        private static double ModeOfTextHeight(List<TextBase> texts)
        {
            Dictionary<double, int> counts = new Dictionary<double, int>();

            for (int i = 0; i < texts.Count; i++)
            {
                double height = ReadHeight(texts[i]);
                if (height > 0.0)
                {
                    AddCount(counts, Math.Round(height, 2));
                }
            }

            return ModeOf(counts);
        }

        private static int ModeOfFontIndex(List<TextBase> texts)
        {
            Dictionary<double, int> counts = new Dictionary<double, int>();

            for (int i = 0; i < texts.Count; i++)
            {
                AddCount(counts, EplanTextReader.ReadUiFontIndex(texts[i]));
            }

            return (int)ModeOf(counts);
        }

        private static void AddCount(Dictionary<double, int> counts, double key)
        {
            int value;
            counts.TryGetValue(key, out value);
            counts[key] = value + 1;
        }

        private static double ModeOf(Dictionary<double, int> counts)
        {
            double best = 0.0;
            int bestCount = 0;

            foreach (KeyValuePair<double, int> pair in counts)
            {
                if (pair.Value > bestCount)
                {
                    bestCount = pair.Value;
                    best = pair.Key;
                }
            }

            return best;
        }

        private static int CompareTextsByPosition(TextBase a, TextBase b)
        {
            double ax;
            double ay;
            double bx;
            double by;

            TryReadLocation(a, out ax, out ay);
            TryReadLocation(b, out bx, out by);

            // Y 向上：Y 大的在上面
            if (Math.Abs(ay - by) > CoordinateTolerance)
            {
                return by.CompareTo(ay);
            }

            return ax.CompareTo(bx);
        }

        private static int ComparePlacements(Placement a, Placement b)
        {
            long ia = 0;
            long ib = 0;

            try { ia = a.ObjectIdentifier; } catch { }
            try { ib = b.ObjectIdentifier; } catch { }

            return ia.CompareTo(ib);
        }

        #endregion

        private static void Fail(TableRecognitionResult result, string reason)
        {
            result.Success = false;
            result.Reason = reason;
        }
    }
}
