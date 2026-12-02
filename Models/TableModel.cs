using System;
using System.Collections.Generic;
using System.Xml.Serialization;

namespace EasyExcelTool.Models
{
    #region 对齐枚举

    /// <summary>
    /// 单元格内文字的水平对齐方式。
    /// 这里是插件自己的枚举，TableBuilder 里再映射到 EPLAN 的
    /// TextBase.JustificationType，所以本文件不引用任何 EPLAN 类型，
    /// 可以脱离 EPLAN 单独编译/单元测试。
    /// </summary>
    public enum CellHorizontalAlign
    {
        Left = 0,
        Center = 1,
        Right = 2
    }

    /// <summary>
    /// 单元格内文字的垂直对齐方式。
    /// </summary>
    public enum CellVerticalAlign
    {
        Top = 0,
        Middle = 1,
        Bottom = 2
    }

    #endregion

    /// <summary>
    /// 一个单元格的内容与格式。
    /// 合并单元格只有左上角那一格的 Text 有意义，其余格子只做占位。
    /// </summary>
    [Serializable]
    public class CellModel
    {
        /// <summary>FontHeight 取这个值表示「继承 TableStyle.FontHeight」。</summary>
        public const double InheritFontHeight = 0.0;

        public CellModel()
        {
            Text = string.Empty;
            HorizontalAlignment = CellHorizontalAlign.Center;
            VerticalAlignment = CellVerticalAlign.Middle;
            FontHeight = InheritFontHeight;
            Bold = false;
            Italic = false;
        }

        public CellModel(string text)
            : this()
        {
            Text = text ?? string.Empty;
        }

        /// <summary>单元格文字，可含换行符（\n）。</summary>
        public string Text { get; set; }

        public CellHorizontalAlign HorizontalAlignment { get; set; }

        public CellVerticalAlign VerticalAlignment { get; set; }

        /// <summary>单格字号（mm）。取 0 表示继承表格样式。</summary>
        public double FontHeight { get; set; }

        public bool Bold { get; set; }

        public bool Italic { get; set; }

        [XmlIgnore]
        public bool HasOwnFontHeight
        {
            get { return FontHeight > InheritFontHeight; }
        }

        [XmlIgnore]
        public bool IsEmpty
        {
            get { return string.IsNullOrEmpty(Text); }
        }

        /// <summary>清空内容与格式，回到新格子的默认状态。</summary>
        public void Reset()
        {
            Text = string.Empty;
            HorizontalAlignment = CellHorizontalAlign.Center;
            VerticalAlignment = CellVerticalAlign.Middle;
            FontHeight = InheritFontHeight;
            Bold = false;
            Italic = false;
        }

        public CellModel Clone()
        {
            CellModel copy = new CellModel();
            copy.Text = Text;
            copy.HorizontalAlignment = HorizontalAlignment;
            copy.VerticalAlignment = VerticalAlignment;
            copy.FontHeight = FontHeight;
            copy.Bold = Bold;
            copy.Italic = Italic;
            return copy;
        }

        public override string ToString()
        {
            return Text ?? string.Empty;
        }
    }

    /// <summary>
    /// 一个矩形合并区域。
    /// 用 [XmlAttribute] 存，序列化后形如 <Merge Row="0" Column="0" RowSpan="2" ColumnSpan="3" />，
    /// 比嵌套元素短很多，模板文件与 last_table.xml 都因此更紧凑易读。
    /// </summary>
    [Serializable]
    public class MergeRegion
    {
        public MergeRegion()
        {
            RowSpan = 1;
            ColumnSpan = 1;
        }

        public MergeRegion(int row, int column, int rowSpan, int columnSpan)
        {
            Row = row;
            Column = column;
            RowSpan = rowSpan < 1 ? 1 : rowSpan;
            ColumnSpan = columnSpan < 1 ? 1 : columnSpan;
        }

        /// <summary>左上角行号，0 起。</summary>
        [XmlAttribute]
        public int Row { get; set; }

        /// <summary>左上角列号，0 起。</summary>
        [XmlAttribute]
        public int Column { get; set; }

        [XmlAttribute]
        public int RowSpan { get; set; }

        [XmlAttribute]
        public int ColumnSpan { get; set; }

        [XmlIgnore]
        public int LastRow
        {
            get { return Row + RowSpan - 1; }
        }

        [XmlIgnore]
        public int LastColumn
        {
            get { return Column + ColumnSpan - 1; }
        }

        /// <summary>1×1 的合并区没有意义，视为无效。</summary>
        [XmlIgnore]
        public bool IsSingleCell
        {
            get { return RowSpan <= 1 && ColumnSpan <= 1; }
        }

        /// <summary>给定格子是否落在本合并区内。</summary>
        public bool Contains(int row, int column)
        {
            return row >= Row && row <= LastRow && column >= Column && column <= LastColumn;
        }

        /// <summary>两个合并区是否有重叠（边界相接不算重叠）。</summary>
        public bool Intersects(MergeRegion other)
        {
            if (other == null)
            {
                return false;
            }

            return Row <= other.LastRow && other.Row <= LastRow
                && Column <= other.LastColumn && other.Column <= LastColumn;
        }

        /// <summary>
        /// 用两个对角格构造合并区，自动把行列顺序理顺。
        /// 坐标为负时返回 null。
        /// </summary>
        public static MergeRegion Create(int row1, int column1, int row2, int column2)
        {
            int top = Math.Min(row1, row2);
            int bottom = Math.Max(row1, row2);
            int left = Math.Min(column1, column2);
            int right = Math.Max(column1, column2);

            if (top < 0 || left < 0)
            {
                return null;
            }

            return new MergeRegion(top, left, bottom - top + 1, right - left + 1);
        }

        public MergeRegion Clone()
        {
            return new MergeRegion(Row, Column, RowSpan, ColumnSpan);
        }

        public override string ToString()
        {
            return string.Format("({0},{1}) {2}x{3}", Row, Column, RowSpan, ColumnSpan);
        }
    }

    /// <summary>
    /// 表格的一行。区分这一层是因为 XmlSerializer 既不支持二维数组，
    /// 也不支持交错数组（CellModel[][]），只能用 List 包一层。
    /// </summary>
    [Serializable]
    public class TableRow
    {
        public TableRow()
        {
            Cells = new List<CellModel>();
        }

        public List<CellModel> Cells { get; set; }

        [XmlIgnore]
        public int Count
        {
            get { return Cells == null ? 0 : Cells.Count; }
        }

        public TableRow Clone()
        {
            TableRow copy = new TableRow();
            if (Cells != null)
            {
                for (int i = 0; i < Cells.Count; i++)
                {
                    CellModel cell = Cells[i];
                    copy.Cells.Add(cell == null ? new CellModel() : cell.Clone());
                }
            }

            return copy;
        }
    }

    /// <summary>
    /// 整张表共用的样式。
    /// 只放已经确认存在的 EPLAN 属性对应的项（字号、线宽、图层），
    /// 线型/颜色等留到第 10 步确认 API 之后再补，避免这里埋编译错误。
    /// </summary>
    [Serializable]
    public class TableStyle
    {
        /// <summary>
        /// 默认字体编号。<c>1</c> = EPLAN 项目设置里的「字体1」。
        /// <para>
        /// 注意这里存的是<b>界面编号</b>（1 起），不是 <c>TextBase.FontInfo</c> 的 Index。
        /// 实测 <c>FontInfo</c> 的 Index <b>从 0 开始</b>：传 1 得到的是「字体2」。
        /// 换算统一由 <see cref="TableBuilder"/> 负责，见
        /// <see cref="EplanFontIndexOffset"/>。
        /// </para>
        /// </summary>
        public const int DefaultFontIndex = 1;

        /// <summary>EPLAN 字体可选范围：字体1 … 字体10（界面编号，1 起）。</summary>
        public const int MinFontIndex = 1;
        public const int MaxFontIndex = 10;

        /// <summary>
        /// 界面编号与 <c>TextBase.FontInfo</c> Index 之间的固定偏移量。
        /// <para>
        /// 实测：界面选「字体1」时若把 1 直接传给 <c>FontInfo</c>，图上用的是「字体2」，
        /// 说明索引 0 才是「字体1」。所以真正传进去的值 = 界面编号 - 1。
        /// </para>
        /// </summary>
        public const int EplanFontIndexOffset = -1;

        public TableStyle()
        {
            ResetToDefaults();
        }

        /// <summary>默认字号（mm）。实测 EPLAN 默认字号就是 3.5，字体是「宋体」Index=1。</summary>
        public double FontHeight { get; set; }

        /// <summary>
        /// 字体索引，对应 EPLAN 项目设置里的「字体1 … 字体10」。
        /// <para>
        /// 实测 Index=1 就是「宋体」（EPLAN 默认字体）。属性面板里给用户看的是
        /// 「字体1（宋体）」这种带名字的选项，存盘的仍然是这个整数索引 ——
        /// 这样换项目/换机器后字体名对不上时，至少索引还能用。
        /// </para>
        /// </summary>
        public int FontIndex { get; set; }

        public bool Bold { get; set; }

        public bool Italic { get; set; }

        /// <summary>线条宽度（mm）。</summary>
        public double LineWidth { get; set; }

        /// <summary>文字与单元格边框之间的留白（mm）。</summary>
        public double TextMargin { get; set; }

        /// <summary>拖动调整时的最小列宽（mm）。</summary>
        public double MinColumnWidth { get; set; }

        /// <summary>拖动调整时的最小行高（mm）。</summary>
        public double MinRowHeight { get; set; }

        /// <summary>拖动时的吸附步长（mm）。0 表示不吸附。</summary>
        public double SnapStep { get; set; }

        /// <summary>
        /// 表格线与文字用的图层名。
        /// 空字符串表示「不指定」，沿用页面默认图层 —— 这是最稳的做法，
        /// 因为自定义图层的名字在不同 EPLAN 环境里不一定存在。
        /// 注意：绝不能把可见图元放到隐藏图层，否则表格插进去会「看不见」。
        /// </summary>
        public string LayerName { get; set; }

        public void ResetToDefaults()
        {
            FontHeight = 3.5;
            FontIndex = DefaultFontIndex;
            Bold = false;
            Italic = false;
            LineWidth = 0.25;
            TextMargin = 1.0;
            MinColumnWidth = 2.0;
            MinRowHeight = 2.0;
            SnapStep = 0.5;
            LayerName = string.Empty;
        }

        /// <summary>把非法值改回默认值。反序列化旧文件后必须调一次。</summary>
        public void Sanitize()
        {
            if (FontHeight <= 0.0) { FontHeight = 3.5; }
            if (FontIndex < MinFontIndex || FontIndex > MaxFontIndex) { FontIndex = DefaultFontIndex; }
            if (LineWidth <= 0.0) { LineWidth = 0.25; }
            if (TextMargin < 0.0) { TextMargin = 0.0; }
            if (MinColumnWidth <= 0.0) { MinColumnWidth = 2.0; }
            if (MinRowHeight <= 0.0) { MinRowHeight = 2.0; }
            if (SnapStep < 0.0) { SnapStep = 0.0; }
            if (LayerName == null) { LayerName = string.Empty; }
        }

        public TableStyle Clone()
        {
            TableStyle copy = new TableStyle();
            copy.FontHeight = FontHeight;
            copy.FontIndex = FontIndex;
            copy.Bold = Bold;
            copy.Italic = Italic;
            copy.LineWidth = LineWidth;
            copy.TextMargin = TextMargin;
            copy.MinColumnWidth = MinColumnWidth;
            copy.MinRowHeight = MinRowHeight;
            copy.SnapStep = SnapStep;
            copy.LayerName = LayerName;
            return copy;
        }
    }

    /// <summary>
    /// 整张表格的数据模型。这是唯一的数据源：
    /// 窗体编辑它，<see cref="Services.TableBuilder"/> 把它画成 EPLAN 图元。
    /// <para>
    /// 模型只在编辑期间和「上次表格」/模板文件里存在，<b>不</b>写进图纸的图元文字，
    /// 所以插入后的表格是一个纯几何组，图上没有任何隐藏内容。
    /// </para>
    /// <para>
    /// 要再改内容，用「编辑选中表格」：<see cref="Services.TableRecognizer"/> 会把图上的
    /// 线和文字反算回本类型，再打开窗体编辑。反算能还原列宽行高、合并区、文字与对齐、
    /// 字号粗斜体字体编号、线宽和边距；<see cref="TableId"/> 这类不落图的字段还原不出来，
    /// 会被重新生成。
    /// </para>
    /// </summary>
    [Serializable]
    [XmlRoot("EasyExcelTable")]
    public class TableModel
    {
        /// <summary>模型结构版本。字段不兼容（增删必填项）时才 +1。</summary>
        public const int CurrentVersion = 1;

        public const double DefaultColumnWidth = 25.0;
        public const double DefaultRowHeight = 8.0;

        public TableModel()
        {
            Version = CurrentVersion;
            TableId = Guid.NewGuid().ToString("D");
            Name = string.Empty;
            OriginX = 0.0;
            OriginY = 0.0;
            Style = new TableStyle();
            ColumnWidths = new List<double>();
            RowHeights = new List<double>();
            Rows = new List<TableRow>();
            Merges = new List<MergeRegion>();
        }

        public int Version { get; set; }

        /// <summary>表格唯一标识。重新编辑后保持不变，方便追踪。</summary>
        public string TableId { get; set; }

        /// <summary>用户可读的表格名，仅用于界面显示与模板列表。</summary>
        public string Name { get; set; }

        /// <summary>表格左上角在页面上的 X 坐标（mm）。</summary>
        public double OriginX { get; set; }

        /// <summary>表格左上角在页面上的 Y 坐标（mm）。</summary>
        public double OriginY { get; set; }

        public TableStyle Style { get; set; }

        /// <summary>每列宽度（mm），长度等于列数。</summary>
        public List<double> ColumnWidths { get; set; }

        /// <summary>每行高度（mm），长度等于行数。</summary>
        public List<double> RowHeights { get; set; }

        /// <summary>单元格内容，行优先。</summary>
        public List<TableRow> Rows { get; set; }

        /// <summary>合并区域列表，保证互不重叠。</summary>
        public List<MergeRegion> Merges { get; set; }

        #region 派生属性

        [XmlIgnore]
        public int RowCount
        {
            get { return RowHeights == null ? 0 : RowHeights.Count; }
        }

        [XmlIgnore]
        public int ColumnCount
        {
            get { return ColumnWidths == null ? 0 : ColumnWidths.Count; }
        }

        [XmlIgnore]
        public double TotalWidth
        {
            get
            {
                double total = 0.0;
                if (ColumnWidths != null)
                {
                    for (int i = 0; i < ColumnWidths.Count; i++)
                    {
                        total += ColumnWidths[i];
                    }
                }

                return total;
            }
        }

        [XmlIgnore]
        public double TotalHeight
        {
            get
            {
                double total = 0.0;
                if (RowHeights != null)
                {
                    for (int i = 0; i < RowHeights.Count; i++)
                    {
                        total += RowHeights[i];
                    }
                }

                return total;
            }
        }

        #endregion

        #region 创建

        public static TableModel CreateEmpty(int rowCount, int columnCount)
        {
            return CreateEmpty(rowCount, columnCount, DefaultColumnWidth, DefaultRowHeight);
        }

        public static TableModel CreateEmpty(int rowCount, int columnCount, double columnWidth, double rowHeight)
        {
            if (rowCount < 1) { rowCount = 1; }
            if (columnCount < 1) { columnCount = 1; }
            if (columnWidth <= 0.0) { columnWidth = DefaultColumnWidth; }
            if (rowHeight <= 0.0) { rowHeight = DefaultRowHeight; }

            TableModel model = new TableModel();

            for (int c = 0; c < columnCount; c++)
            {
                model.ColumnWidths.Add(columnWidth);
            }

            for (int r = 0; r < rowCount; r++)
            {
                model.RowHeights.Add(rowHeight);
                model.Rows.Add(CreateRow(columnCount));
            }

            return model;
        }

        private static TableRow CreateRow(int columnCount)
        {
            TableRow row = new TableRow();
            for (int c = 0; c < columnCount; c++)
            {
                row.Cells.Add(new CellModel());
            }

            return row;
        }

        #endregion

        #region 取格子与几何

        /// <summary>取指定格子，越界返回 null。</summary>
        public CellModel GetCell(int row, int column)
        {
            if (row < 0 || row >= RowCount)
            {
                return null;
            }

            TableRow tableRow = Rows[row];
            if (tableRow == null || tableRow.Cells == null)
            {
                return null;
            }

            if (column < 0 || column >= tableRow.Cells.Count)
            {
                return null;
            }

            return tableRow.Cells[column];
        }

        public double GetColumnWidth(int column)
        {
            if (column < 0 || column >= ColumnCount)
            {
                return 0.0;
            }

            return ColumnWidths[column];
        }

        public double GetRowHeight(int row)
        {
            if (row < 0 || row >= RowCount)
            {
                return 0.0;
            }

            return RowHeights[row];
        }

        /// <summary>第 column 列左边界的 X 偏移（相对表格左上角）。</summary>
        public double GetColumnLeft(int column)
        {
            double x = 0.0;
            int count = Math.Min(column, ColumnCount);
            for (int c = 0; c < count; c++)
            {
                x += ColumnWidths[c];
            }

            return x;
        }

        /// <summary>第 row 行上边界的 Y 偏移（相对表格左上角，向下为负）。</summary>
        public double GetRowTop(int row)
        {
            double y = 0.0;
            int count = Math.Min(row, RowCount);
            for (int r = 0; r < count; r++)
            {
                y += RowHeights[r];
            }

            return y;
        }

        #endregion

        #region 合并

        /// <summary>找出覆盖指定格子的合并区，没有则返回 null。</summary>
        public MergeRegion FindMerge(int row, int column)
        {
            if (Merges == null)
            {
                return null;
            }

            for (int i = 0; i < Merges.Count; i++)
            {
                MergeRegion merge = Merges[i];
                if (merge != null && merge.Contains(row, column))
                {
                    return merge;
                }
            }

            return null;
        }

        /// <summary>指定格子是不是某个合并区的左上角格（即真正持有内容的那格）。</summary>
        public bool IsMergeOrigin(int row, int column)
        {
            MergeRegion merge = FindMerge(row, column);
            return merge != null && merge.Row == row && merge.Column == column;
        }

        /// <summary>
        /// 把两个对角格之间的区域合并。行为对齐 Excel：
        /// 只保留左上角格的内容，其余格清空；原来压在这个区域上的合并区会被拆掉。
        /// </summary>
        public bool Merge(int row1, int column1, int row2, int column2)
        {
            EnsureConsistent();

            MergeRegion target = MergeRegion.Create(row1, column1, row2, column2);
            if (target == null)
            {
                return false;
            }

            if (target.LastRow >= RowCount || target.LastColumn >= ColumnCount)
            {
                return false;
            }

            if (target.IsSingleCell)
            {
                // 已经是一格，等价于「取消合并」。
                return Unmerge(row1, column1);
            }

            // 拆掉所有与目标区域重叠的旧合并区。
            if (Merges != null)
            {
                for (int i = Merges.Count - 1; i >= 0; i--)
                {
                    MergeRegion existing = Merges[i];
                    if (existing == null)
                    {
                        Merges.RemoveAt(i);
                        continue;
                    }

                    if (existing.Intersects(target))
                    {
                        Merges.RemoveAt(i);
                    }
                }
            }

            // 其余格子只做占位，内容清空。
            for (int r = target.Row; r <= target.LastRow; r++)
            {
                for (int c = target.Column; c <= target.LastColumn; c++)
                {
                    if (r == target.Row && c == target.Column)
                    {
                        continue;
                    }

                    CellModel cell = GetCell(r, c);
                    if (cell != null)
                    {
                        cell.Reset();
                    }
                }
            }

            Merges.Add(target);
            return true;
        }

        /// <summary>取消覆盖指定格子的合并区。返回是否真的拆掉了一个。</summary>
        public bool Unmerge(int row, int column)
        {
            MergeRegion merge = FindMerge(row, column);
            if (merge == null || merge.IsSingleCell)
            {
                return false;
            }

            Merges.Remove(merge);
            return true;
        }

        #endregion

        #region 插入与删除行列

        public bool InsertRow(int index, double height)
        {
            EnsureConsistent();

            if (index < 0 || index > RowCount)
            {
                return false;
            }

            if (height <= 0.0)
            {
                height = DefaultRowHeight;
            }

            RowHeights.Insert(index, height);
            Rows.Insert(index, CreateRow(ColumnCount));

            for (int i = 0; i < Merges.Count; i++)
            {
                MergeRegion merge = Merges[i];
                if (merge == null)
                {
                    continue;
                }

                if (merge.Row >= index)
                {
                    merge.Row += 1;
                }
                else if (index <= merge.LastRow)
                {
                    // 插在合并区内部，合并区被撑高一行。
                    merge.RowSpan += 1;
                }
            }

            return true;
        }

        public bool RemoveRow(int index)
        {
            EnsureConsistent();

            if (index < 0 || index >= RowCount)
            {
                return false;
            }

            // 不允许把表删成没有行。
            if (RowCount <= 1)
            {
                return false;
            }

            RowHeights.RemoveAt(index);
            Rows.RemoveAt(index);

            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                MergeRegion merge = Merges[i];
                if (merge == null)
                {
                    Merges.RemoveAt(i);
                    continue;
                }

                if (index < merge.Row)
                {
                    merge.Row -= 1;
                }
                else if (index <= merge.LastRow)
                {
                    merge.RowSpan -= 1;
                    if (merge.RowSpan < 1)
                    {
                        Merges.RemoveAt(i);
                    }
                }
            }

            return true;
        }

        public bool InsertColumn(int index, double width)
        {
            EnsureConsistent();

            if (index < 0 || index > ColumnCount)
            {
                return false;
            }

            if (width <= 0.0)
            {
                width = DefaultColumnWidth;
            }

            ColumnWidths.Insert(index, width);

            for (int r = 0; r < Rows.Count; r++)
            {
                TableRow row = Rows[r];
                if (row == null)
                {
                    continue;
                }

                if (row.Cells == null)
                {
                    row.Cells = new List<CellModel>();
                }

                row.Cells.Insert(index, new CellModel());
            }

            for (int i = 0; i < Merges.Count; i++)
            {
                MergeRegion merge = Merges[i];
                if (merge == null)
                {
                    continue;
                }

                if (merge.Column >= index)
                {
                    merge.Column += 1;
                }
                else if (index <= merge.LastColumn)
                {
                    merge.ColumnSpan += 1;
                }
            }

            return true;
        }

        public bool RemoveColumn(int index)
        {
            EnsureConsistent();

            if (index < 0 || index >= ColumnCount)
            {
                return false;
            }

            if (ColumnCount <= 1)
            {
                return false;
            }

            ColumnWidths.RemoveAt(index);

            for (int r = 0; r < Rows.Count; r++)
            {
                TableRow row = Rows[r];
                if (row == null || row.Cells == null)
                {
                    continue;
                }

                if (index < row.Cells.Count)
                {
                    row.Cells.RemoveAt(index);
                }
            }

            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                MergeRegion merge = Merges[i];
                if (merge == null)
                {
                    Merges.RemoveAt(i);
                    continue;
                }

                if (index < merge.Column)
                {
                    merge.Column -= 1;
                }
                else if (index <= merge.LastColumn)
                {
                    merge.ColumnSpan -= 1;
                    if (merge.ColumnSpan < 1)
                    {
                        Merges.RemoveAt(i);
                    }
                }
            }

            return true;
        }

        #endregion

        #region 一致性修复

        /// <summary>
        /// 把对象修成自洽状态：补 Null 集合、补缺失的行列、剔除非法合并区。
        /// 反序列化之后（尤其是读到手工改过或旧版本的文件）必须调用。
        /// 只补齐不裁剪 —— 多的行列留着，避免误删用户数据。
        /// </summary>
        public void EnsureConsistent()
        {
            if (Style == null)
            {
                Style = new TableStyle();
            }

            Style.Sanitize();

            if (string.IsNullOrEmpty(TableId))
            {
                TableId = Guid.NewGuid().ToString("D");
            }

            if (Version <= 0)
            {
                Version = CurrentVersion;
            }

            if (Name == null)
            {
                Name = string.Empty;
            }

            if (ColumnWidths == null)
            {
                ColumnWidths = new List<double>();
            }

            if (RowHeights == null)
            {
                RowHeights = new List<double>();
            }

            if (Rows == null)
            {
                Rows = new List<TableRow>();
            }

            if (Merges == null)
            {
                Merges = new List<MergeRegion>();
            }

            if (ColumnWidths.Count == 0)
            {
                ColumnWidths.Add(DefaultColumnWidth);
            }

            if (RowHeights.Count == 0)
            {
                RowHeights.Add(DefaultRowHeight);
            }

            for (int c = 0; c < ColumnWidths.Count; c++)
            {
                if (ColumnWidths[c] <= 0.0)
                {
                    ColumnWidths[c] = DefaultColumnWidth;
                }
            }

            for (int r = 0; r < RowHeights.Count; r++)
            {
                if (RowHeights[r] <= 0.0)
                {
                    RowHeights[r] = DefaultRowHeight;
                }
            }

            int rowCount = Math.Max(Rows.Count, RowHeights.Count);
            int columnCount = Math.Max(ColumnWidths.Count, MaxCellsPerRow());

            if (rowCount < 1)
            {
                rowCount = 1;
            }

            if (columnCount < 1)
            {
                columnCount = 1;
            }

            while (RowHeights.Count < rowCount)
            {
                RowHeights.Add(DefaultRowHeight);
            }

            while (ColumnWidths.Count < columnCount)
            {
                ColumnWidths.Add(DefaultColumnWidth);
            }

            while (Rows.Count < rowCount)
            {
                Rows.Add(CreateRow(columnCount));
            }

            for (int r = 0; r < Rows.Count; r++)
            {
                TableRow row = Rows[r];
                if (row == null)
                {
                    row = CreateRow(columnCount);
                    Rows[r] = row;
                    continue;
                }

                if (row.Cells == null)
                {
                    row.Cells = new List<CellModel>();
                }

                while (row.Cells.Count < columnCount)
                {
                    row.Cells.Add(new CellModel());
                }

                for (int c = 0; c < row.Cells.Count; c++)
                {
                    if (row.Cells[c] == null)
                    {
                        row.Cells[c] = new CellModel();
                    }
                }
            }

            SanitizeMerges();
        }

        /// <summary>剔除越界的、1×1 的、互相重叠的合并区。</summary>
        private void SanitizeMerges()
        {
            if (Merges == null)
            {
                return;
            }

            int rowCount = RowCount;
            int columnCount = ColumnCount;

            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                MergeRegion merge = Merges[i];
                if (merge == null
                    || merge.IsSingleCell
                    || merge.Row < 0
                    || merge.Column < 0
                    || merge.RowSpan < 1
                    || merge.ColumnSpan < 1
                    || merge.LastRow >= rowCount
                    || merge.LastColumn >= columnCount)
                {
                    Merges.RemoveAt(i);
                }
            }

            // 重叠时保留序号靠前（先添加）的那个。
            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                bool overlapped = false;
                for (int j = 0; j < i; j++)
                {
                    if (Merges[j].Intersects(Merges[i]))
                    {
                        overlapped = true;
                        break;
                    }
                }

                if (overlapped)
                {
                    Merges.RemoveAt(i);
                }
            }
        }

        private int MaxCellsPerRow()
        {
            int max = 0;
            if (Rows == null)
            {
                return max;
            }

            for (int r = 0; r < Rows.Count; r++)
            {
                TableRow row = Rows[r];
                if (row != null && row.Count > max)
                {
                    max = row.Count;
                }
            }

            return max;
        }

        #endregion

        public TableModel Clone()
        {
            TableModel copy = new TableModel();
            copy.Version = Version;
            copy.TableId = TableId;
            copy.Name = Name;
            copy.OriginX = OriginX;
            copy.OriginY = OriginY;
            copy.Style = Style == null ? new TableStyle() : Style.Clone();

            if (ColumnWidths != null)
            {
                copy.ColumnWidths.Clear();
                for (int i = 0; i < ColumnWidths.Count; i++)
                {
                    copy.ColumnWidths.Add(ColumnWidths[i]);
                }
            }

            if (RowHeights != null)
            {
                copy.RowHeights.Clear();
                for (int i = 0; i < RowHeights.Count; i++)
                {
                    copy.RowHeights.Add(RowHeights[i]);
                }
            }

            if (Rows != null)
            {
                copy.Rows.Clear();
                for (int i = 0; i < Rows.Count; i++)
                {
                    TableRow row = Rows[i];
                    copy.Rows.Add(row == null ? new TableRow() : row.Clone());
                }
            }

            if (Merges != null)
            {
                copy.Merges.Clear();
                for (int i = 0; i < Merges.Count; i++)
                {
                    MergeRegion merge = Merges[i];
                    if (merge != null)
                    {
                        copy.Merges.Add(merge.Clone());
                    }
                }
            }

            return copy;
        }

        public override string ToString()
        {
            return string.Format("Table[{0}] {1}行x{2}列 {3}x{4}mm 合并{5}处",
                Name ?? string.Empty,
                RowCount,
                ColumnCount,
                TotalWidth.ToString("0.##"),
                TotalHeight.ToString("0.##"),
                Merges == null ? 0 : Merges.Count);
        }
    }
}
