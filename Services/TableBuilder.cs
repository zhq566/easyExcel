using System;
using System.Collections.Generic;
using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel;
using Eplan.EplApi.DataModel.Graphics;
using EasyExcelTool.Models;
using EplanText = Eplan.EplApi.DataModel.Graphics.Text;
using EplanLine = Eplan.EplApi.DataModel.Graphics.Line;
using EplanPen = Eplan.EplApi.DataModel.Graphics.Pen;
using EplanGroup = Eplan.EplApi.DataModel.Group;
using EplanPlacement = Eplan.EplApi.DataModel.Placement;
using EplanLayer = Eplan.EplApi.DataModel.Graphics.GraphicalLayer;

namespace EasyExcelTool.Services
{
    /// <summary>构建结果。</summary>
    public sealed class TableBuildResult
    {
        public TableBuildResult()
        {
            LineCount = 0;
            TextCount = 0;
            WarnMessages = new List<string>();
        }

        /// <summary>创建出来的组。失败时为 null。</summary>
        public EplanGroup Group { get; set; }

        public int LineCount { get; set; }

        public int TextCount { get; set; }

        /// <summary>非致命问题（例如图层创建失败，已退回页面当前图层）。</summary>
        public List<string> WarnMessages { get; private set; }

        public bool Success
        {
            get { return Group != null; }
        }
    }

    /// <summary>
    /// 把 <see cref="TableModel"/> 写成 EPLAN 图元：网格线 + 单元格文字，最后成组。
    /// <para>
    /// <b>只写看得见的东西</b>：早期版本还会往组里塞一条隐藏的元数据文字，用来支持
    /// "点一下重新编辑这张表"。那条文字依赖隐藏图层，实测在 2.9.4 上经常失效，
    /// 结果就是图纸上糊出一串 <c>##EASYEXCEL##v1|H4sIAAAA…</c> 的乱码，该机制已整体删除。
    /// </para>
    /// <para>
    /// <b>编辑是怎么实现的</b>：不再依赖任何隐藏内容，而是由
    /// <see cref="TableRecognizer"/> 读图上的线和文字反算回 <see cref="TableModel"/>。
    /// 所以这里写出去的东西必须<b>能被反算</b>：线只用横线和竖线（斜线会被识别判失败）、
    /// 文字定位点必须落在格子内、合并区必须是矩形。
    /// 改这里的写入方式时，请同步检查 <see cref="TableRecognizer"/> 的读取逻辑。
    /// </para>
    /// <para>
    /// <b>图层策略（实测踩过的坑）</b>：探针当初把表格线和文字画在
    /// <c>EASYEXCEL_PROBE</c> 图层上，而那个图层被设成不可见，结果表格"插进去了但看不见"。
    /// 所以规则很明确：线和文字只能落到默认图层（<c>LayerName</c> 为空时）
    /// 或用户指定的<b>可见</b>图层上。
    /// </para>
    /// <para>
    /// 所有写入包在 <see cref="LockingStep"/> 里，保证要么全成功、要么全不落地，
    /// 并且在调用方开了 <c>UndoStep</c> 时能一次 Ctrl+Z 撤掉整张表。
    /// </para>
    /// </summary>
    public static class TableBuilder
    {
        /// <summary>线条宽度下限，避免 0 宽线在 GED 里不可见。</summary>
        private const double MinimumLineWidth = 0.1;

        #region 对外入口

        /// <summary>
        /// 在指定页上生成表格。
        /// 失败会抛异常（由调用方统一 catch 并提示 / 回滚）。
        /// </summary>
        public static TableBuildResult Build(Page page, TableModel model)
        {
            if (page == null)
            {
                throw new ArgumentNullException("page");
            }

            if (model == null)
            {
                throw new ArgumentNullException("model");
            }

            model.EnsureConsistent();

            TableBuildResult result = new TableBuildResult();

            List<EplanPlacement> created = new List<EplanPlacement>();

            // 图层必须**在 LockingStep 之外**准备好。
            // 图层的可见性属于项目级设置，在锁定步的事务里改它可能被回滚，
            // 所以先把图层建好、Store 完，锁内只做「创建图元 + 赋 Layer」。
            EplanLayer visibleLayer = ResolveVisibleLayer(page, model.Style, result.WarnMessages);

            // LockingStep：整个写入过程只锁一次。
            // 不锁的时候逐对象创建会抛异常；逐对象解锁则会产生几十个撤销步。
            using (LockingStep lockingStep = new LockingStep())
            {
                // 1) 网格线
                List<MmSegment> segments = TableLayout.ComputeSegments(model);
                for (int i = 0; i < segments.Count; i++)
                {
                    EplanLine line = CreateLine(page, model, segments[i], visibleLayer);
                    if (line != null)
                    {
                        created.Add(line);
                        result.LineCount++;
                    }
                }

                // 2) 单元格文字（合并区只在原点格写一次）
                for (int r = 0; r < model.RowCount; r++)
                {
                    for (int c = 0; c < model.ColumnCount; c++)
                    {
                        MergeRegion merge = model.FindMerge(r, c);
                        if (merge != null && (merge.Row != r || merge.Column != c))
                        {
                            continue;
                        }

                        CellModel cell = model.GetCell(r, c);
                        if (cell == null || string.IsNullOrWhiteSpace(cell.Text))
                        {
                            continue;
                        }

                        EplanText text = CreateCellText(page, model, r, c, cell, visibleLayer);
                        if (text != null)
                        {
                            created.Add(text);
                            result.TextCount++;
                        }
                    }
                }

                if (created.Count == 0)
                {
                    throw new InvalidOperationException("没有生成任何图元，表格内容为空。");
                }

                // 3) 成组。实测 Group.Create 会接管成员并返回可读的 SubPlacements。
                EplanGroup group = new EplanGroup();
                group.Create(created.ToArray());
                result.Group = group;

                DiagnosticLogger.Info(string.Format(
                    "表格已生成：{0}行x{1}列，Line {2} 条，Text {3} 个，合并 {4} 处，原点 ({5:0.##},{6:0.##})",
                    model.RowCount,
                    model.ColumnCount,
                    result.LineCount,
                    result.TextCount,
                    model.Merges.Count,
                    model.OriginX,
                    model.OriginY));
            }

            return result;
        }

        #endregion

        #region 图元创建

        private static EplanLine CreateLine(Page page, TableModel model, MmSegment segment, EplanLayer layer)
        {
            double x1;
            double y1;
            double x2;
            double y2;

            // 局部坐标（Y 向下）→ 页面坐标（Y 向上）。
            TableLayout.LocalToPage(model, segment.X1, segment.Y1, out x1, out y1);
            TableLayout.LocalToPage(model, segment.X2, segment.Y2, out x2, out y2);

            EplanLine line = new EplanLine();
            line.Create(page, new PointD(x1, y1), new PointD(x2, y2));

            double width = model.Style == null ? 0.25 : model.Style.LineWidth;
            if (width < MinimumLineWidth)
            {
                width = MinimumLineWidth;
            }

            line.Width = width;

            // Pen 是独立对象，必须单独 new 再赋值 —— EPLAN 的常规用法。
            EplanPen pen = new EplanPen();
            pen.Width = width;
            line.Pen = pen;

            if (layer != null)
            {
                line.Layer = layer;
            }

            return line;
        }

        private static EplanText CreateCellText(
            Page page, TableModel model, int row, int column, CellModel cell, EplanLayer layer)
        {
            TextAnchor anchor = TableLayout.GetTextAnchor(model, row, column);

            double pageX;
            double pageY;
            TableLayout.LocalToPage(model, anchor.X, anchor.Y, out pageX, out pageY);

            double fontHeight = cell.HasOwnFontHeight
                ? cell.FontHeight
                : (model.Style == null ? 3.5 : model.Style.FontHeight);

            // 多行文字：EPLAN 的 Text 支持内容里的换行，直接写进去即可。
            string content = NormalizeText(cell.Text);

            EplanText text = new EplanText();
            text.Create(page, content, fontHeight);

            // Justification 决定 Location 是文字的哪个点，必须和锚点算法一致：
            // 锚点算的是"单元格里的哪个相对位置"，就让 EPLAN 用同样的位置当基准。
            text.Justification = ToJustificationType(anchor.Horizontal, anchor.Vertical);
            text.Location = new PointD(pageX, pageY);

            bool bold = cell.Bold || (model.Style != null && model.Style.Bold);
            bool italic = cell.Italic || (model.Style != null && model.Style.Italic);
            text.Font = CreateFont(model, bold, italic);

            if (layer != null)
            {
                text.Layer = layer;
            }

            return text;
        }

        #endregion

        #region 字体与对齐

        /// <summary>
        /// 构造字体信息。
        /// <para>
        /// 反射实证：<c>TextBase.FontInfo</c> 的 Name/Index/Bold/Italic/Strikeout/Underline
        /// **全部只有 getter**，唯一可写入口是构造函数：
        /// <c>.ctor()</c> 或 <c>.ctor(Int32 index, Boolean bold, Boolean italic, Boolean strikeout, Boolean underline)</c>。
        /// </para>
        /// <para>
        /// 探针实跑读回 <c>Font.Index</c> 与传入值一致、<c>Bold</c> 随参数变化，
        /// 证实参数顺序为 (index, bold, italic, strikeout, underline)。
        /// 但探针当时把 <c>Name=宋体</c> 当成了"Index=1 就是字体1"的证据 —— <b>那是错的</b>：
        /// 实操中界面选「字体1」图上却用了「字体2」，说明 Index 是 <b>0 起</b>的，
        /// 与项目设置里给人看的「字体1 … 字体10」差 1。
        /// 换算集中在 <see cref="ResolveFontIndex"/>，这里不要自己加减。
        /// </para>
        /// </summary>
        private static TextBase.FontInfo CreateFont(TableModel model, bool bold, bool italic)
        {
            return new TextBase.FontInfo(ResolveFontIndex(model), bold, italic, false, false);
        }

        /// <summary>
        /// 把模型里的界面字体编号（1…10）换算成 <c>FontInfo</c> 真正需要的索引。
        /// <para>
        /// <b>实测踩过的坑</b>：界面选「字体1」但图上用的是「字体2」，
        /// 说明 <c>FontInfo</c> 的 Index <b>从 0 开始</b>，
        /// 而 EPLAN 项目设置里给人看的是「字体1 … 字体10」。
        /// 两者相差 1，必须在这里做映射，界面和存盘仍然用 1 起的编号，
        /// 这样旧的 <c>last_table.xml</c> 不需要迁移。
        /// </para>
        /// <para>
        /// 典型现场：某项目里「字体1」= 汉仪长仿宋、「字体2」= 宋体。
        /// 选字体1 却出来宋体，就是少减了这 1。
        /// </para>
        /// <para>
        /// 为什么要夹紧：<c>FontInfo</c> 的构造函数不校验索引，
        /// 传一个不存在的字体号（比如旧文件里存了 0）时 EPLAN 可能直接抛异常，
        /// 那样整张表都建不出来 —— 一个字体号不值得让用户丢掉全部内容。
        /// </para>
        /// </summary>
        private static int ResolveFontIndex(TableModel model)
        {
            int uiIndex = (model == null || model.Style == null)
                ? TableStyle.DefaultFontIndex
                : model.Style.FontIndex;

            if (uiIndex < TableStyle.MinFontIndex || uiIndex > TableStyle.MaxFontIndex)
            {
                uiIndex = TableStyle.DefaultFontIndex;
            }

            return uiIndex + TableStyle.EplanFontIndexOffset;
        }

        /// <summary>
        /// 水平/垂直对齐 → EPLAN 的 JustificationType。
        /// 枚举值来自反射 dump（tools/api3.txt）：
        /// TopLeft=1, TopCenter=2, TopRight=3,
        /// MiddleLeft=4, MiddleCenter=5, MiddleRight=6,
        /// BottomLeft=7, BottomCenter=8, BottomRight=9。
        /// </summary>
        private static TextBase.JustificationType ToJustificationType(
            CellHorizontalAlign horizontal, CellVerticalAlign vertical)
        {
            switch (vertical)
            {
                case CellVerticalAlign.Top:
                    switch (horizontal)
                    {
                        case CellHorizontalAlign.Left: return TextBase.JustificationType.TopLeft;
                        case CellHorizontalAlign.Right: return TextBase.JustificationType.TopRight;
                        default: return TextBase.JustificationType.TopCenter;
                    }

                case CellVerticalAlign.Bottom:
                    switch (horizontal)
                    {
                        case CellHorizontalAlign.Left: return TextBase.JustificationType.BottomLeft;
                        case CellHorizontalAlign.Right: return TextBase.JustificationType.BottomRight;
                        default: return TextBase.JustificationType.BottomCenter;
                    }

                default:
                    switch (horizontal)
                    {
                        case CellHorizontalAlign.Left: return TextBase.JustificationType.MiddleLeft;
                        case CellHorizontalAlign.Right: return TextBase.JustificationType.MiddleRight;
                        default: return TextBase.JustificationType.MiddleCenter;
                    }
            }
        }

        /// <summary>统一换行符，并去掉 Excel 带过来的 U+00A0 / 零宽字符。</summary>
        private static string NormalizeText(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }

            return value
                .Replace("\r\n", "\n")
                .Replace('\r', '\n')
                .Replace('\u00A0', ' ')
                .Replace("\u200B", string.Empty);
        }

        #endregion

        #region 图层

        /// <summary>
        /// 取（或创建）可见图元使用的图层。
        /// <para>
        /// <c>LayerName</c> 为空 → 返回 null，表示沿用页面默认图层，这是最稳的默认行为。
        /// 用户显式指定名称时才去取/建，并且**强制把 isVisible 设回 true** ——
        /// 否则一旦这个同名图层曾经被隐藏过，表格插进去就会凭空消失。
        /// </para>
        /// </summary>
        private static EplanLayer ResolveVisibleLayer(Page page, TableStyle style, List<string> warnings)
        {
            if (style == null || string.IsNullOrEmpty(style.LayerName))
            {
                return null;
            }

            EplanLayer layer = GetOrCreateLayer(page, style.LayerName, "easyExcel 表格图层", warnings);
            if (layer == null)
            {
                warnings.Add("指定的表格图层不可用，已退回页面默认图层。");
                return null;
            }

            try
            {
                if (!layer.isVisible)
                {
                    layer.isVisible = true;
                    layer.Store();
                    warnings.Add("表格图层原本是隐藏的，已自动改为可见：" + style.LayerName);
                }

                if (layer.isLocked)
                {
                    layer.isLocked = false;
                    layer.Store();
                }
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("调整表格图层可见性失败：" + ex.Message);
            }

            return layer;
        }

        /// <summary>
        /// 按名称取图层，不存在则创建。
        /// 索引器写法：<c>table["名称"]</c>（写成 <c>table.Layer["名称"]</c> 编译不过）。
        /// </summary>
        private static EplanLayer GetOrCreateLayer(Page page, string name, string description, List<string> warnings)
        {
            if (page == null || string.IsNullOrEmpty(name))
            {
                return null;
            }

            try
            {
                GraphicalLayerTable table = page.Project.LayerTable;
                if (table != null)
                {
                    EplanLayer existing = table[name];
                    if (existing != null)
                    {
                        return existing;
                    }
                }
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("读取图层表失败（" + name + "）：" + ex.Message);
            }

            try
            {
                MultiLangString descriptionText = new MultiLangString();
                descriptionText.SetAsString(description);

                EplanLayer created = page.Project.LayerTable.AddLayer(name, descriptionText);
                DiagnosticLogger.Info("已创建图层：" + name + "，Id=" + created.Id);
                return created;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("创建图层失败（" + name + "）：" + ex.Message);
                if (warnings != null)
                {
                    warnings.Add("创建图层失败：" + name + "（" + ex.Message + "）");
                }

                return null;
            }
        }

        #endregion
    }
}
