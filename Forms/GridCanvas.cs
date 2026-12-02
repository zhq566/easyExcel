using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using EasyExcelTool.Models;
using EasyExcelTool.Services;

namespace EasyExcelTool.Forms
{
    /// <summary>
    /// 画布上的一个单元格选区（已归一化：R1<=R2 且 C1<=C2）。
    /// </summary>
    public struct CellRange
    {
        public int Row1;
        public int Column1;
        public int Row2;
        public int Column2;

        public CellRange(int row, int column)
        {
            Row1 = row;
            Column1 = column;
            Row2 = row;
            Column2 = column;
        }

        public int RowCount
        {
            get { return Row2 - Row1 + 1; }
        }

        public int ColumnCount
        {
            get { return Column2 - Column1 + 1; }
        }

        public bool Contains(int row, int column)
        {
            return row >= Row1 && row <= Row2 && column >= Column1 && column <= Column2;
        }

        public bool IsSingleCell
        {
            get { return Row1 == Row2 && Column1 == Column2; }
        }

        public static CellRange FromPoints(int row1, int column1, int row2, int column2)
        {
            CellRange range = new CellRange();
            range.Row1 = Math.Min(row1, row2);
            range.Row2 = Math.Max(row1, row2);
            range.Column1 = Math.Min(column1, column2);
            range.Column2 = Math.Max(column1, column2);
            return range;
        }
    }

    /// <summary>
    /// 自绘表格画布。
    /// <para>
    /// 只负责"看和改尺寸/内容"，不碰任何 EPLAN API —— 这样它可以在普通
    /// WinForms 环境里单独跑起来调界面，不必每次都启动 EPLAN。
    /// 真正把表格写进图纸是 <c>TableBuilder</c> 的事。
    /// </para>
    /// <para>
    /// 坐标体系：<see cref="TableModel"/> 里所有尺寸都是 mm，本控件只维护
    /// 一个 <see cref="_scale"/>（px per mm）和一个滚动偏移，绘制时统一换算。
    /// Y 方向在画布上也是向下为正，和 <c>TableLayout</c> 一致。
    /// </para>
    /// </summary>
    public class GridCanvas : Control
    {
        #region 常量

        /// <summary>左侧行头宽度（px）。显示"序号-行高"，需要放得下 3 位以上文字。</summary>
        private const int RowHeaderWidth = 68;

        /// <summary>顶部列头高度（px）。显示"序号-列宽"。</summary>
        private const int ColumnHeaderHeight = 26;

        /// <summary>判定"鼠标压在分隔线上"的容差（px）。</summary>
        private const int BoundaryHitTolerance = 4;

        private const double DefaultScale = 4.0;
        private const double MinScale = 0.5;
        private const double MaxScale = 40.0;

        /// <summary>
        /// 拖动平移允许把表格往左上"多推"出去的像素数。
        /// 原来是 -60（允许右/下推 60 px 空白），加滚动条后统一归零：
        /// 滚动条最小位 = 表格内容贴住行头/列头，语义更直观，两者也不会打架。
        /// </summary>
        private const int ScrollPadding = 0;

        #endregion

        #region 字段

        private TableModel _model;
        private double _scale = DefaultScale;
        private int _scrollX;
        private int _scrollY;

        /// <summary>纵向滚动条（右侧）。</summary>
        private VScrollBar _vScroll;

        /// <summary>横向滚动条（底部）。</summary>
        private HScrollBar _hScroll;

        /// <summary>
        /// 正在把 <see cref="_scrollX"/> 写进滚动条，或反过来。
        /// 置位期间忽略 ValueChanged，避免两边互相触发导致递归。
        /// </summary>
        private bool _syncingScrollBars;

        private CellRange _selection = new CellRange(0, 0);
        private bool _hasSelection;

        private DragMode _dragMode = DragMode.None;
        private int _dragBoundaryIndex = -1;
        private double _dragStartValue;
        private int _dragStartPixel;
        private int _dragStartRow;
        private int _dragStartColumn;

        private TextBox _editBox;
        private EditMode _editMode = EditMode.None;
        private int _editRow = -1;
        private int _editColumn = -1;
        private int _editBoundaryIndex = -1;

        private bool _suppressEditCommit;

        /// <summary>
        /// 撤销栈：每项是一份完整模型的深拷贝。
        /// <para>
        /// <b>为什么整份快照而不是增量操作</b>：表格编辑器一次改动可能同时碰
        /// 单元格文字、合并区、列宽数组、行高数组（比如删一列会连带裁掉合并区），
        /// 增量记录要写十几个逆操作，任何一处漏写都会让撤销把模型改坏。
        /// 整份 XML 克隆实现简单、绝对正确；表格量级（几十行几列）下
        /// 每份几 KB，50 步也就几百 KB，完全可接受。
        /// </para>
        /// </summary>
        private readonly Stack<TableModel> _undoStack = new Stack<TableModel>();

        /// <summary>重做栈。任何新的改动都会清空它，与 Excel 行为一致。</summary>
        private readonly Stack<TableModel> _redoStack = new Stack<TableModel>();

        private const int MaxUndoDepth = 50;

        /// <summary>
        /// 正在执行撤销/重做。
        /// <para>
        /// 恢复过程中会调用 <see cref="Model"/> 的 setter，那里会
        /// <c>SelectCell</c> + <c>Invalidate</c>，可能间接触发
        /// <see cref="RaiseModelChanged"/> 让窗体回写属性控件，
        /// 若不拦住，撤销本身又会被记成一步新的改动。
        /// </para>
        /// </summary>
        private bool _applyingHistory;

        /// <summary>
        /// 拖动调尺寸开始时克隆的"改动前"状态。
        /// <para>
        /// 压在 <see cref="BeginResizeColumn"/> / <see cref="BeginResizeRow"/> 里，
        /// 松开鼠标时若宽高真变了才交给 <see cref="PushSnapshot"/>。
        /// 这样"按一下边界但没拖"不会白占一步撤销。
        /// </para>
        /// </summary>
        private TableModel _resizeSnapshot;

        private enum DragMode
        {
            None,
            Selecting,
            ResizeColumn,
            ResizeRow,
            Panning
        }

        private enum EditMode
        {
            None,
            Cell,
            ColumnWidth,
            RowHeight
        }

        #endregion

        #region 事件

        /// <summary>表格内容或尺寸发生变化。窗体据此刷新工具栏状态与标题。</summary>
        public event EventHandler ModelChanged;

        /// <summary>选区变化。</summary>
        public event EventHandler SelectionChanged;

        #endregion

        public GridCanvas()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint
                | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.UserPaint
                | ControlStyles.ResizeRedraw
                | ControlStyles.Selectable,
                true);

            BackColor = Color.White;
            TabStop = true;
            AllowDrop = false;

            BuildScrollBars();
        }

        /// <summary>
        /// 创建两条滚动条。
        /// <para>
        /// 画布是自绘 <see cref="Control"/>，不能用 <c>AutoScroll</c>
        /// （它靠的是子控件、不认自绘坐标系），所以手动挂两条原生滚动条，
        /// 位置在 <see cref="LayoutScrollBars"/> 里按可视区裁出来。
        /// </para>
        /// </summary>
        private void BuildScrollBars()
        {
            _vScroll = new VScrollBar();
            _vScroll.Visible = false;
            _vScroll.TabStop = false;
            _vScroll.SmallChange = 1;
            _vScroll.ValueChanged += OnVerticalScroll;

            _hScroll = new HScrollBar();
            _hScroll.Visible = false;
            _hScroll.TabStop = false;
            _hScroll.SmallChange = 1;
            _hScroll.ValueChanged += OnHorizontalScroll;

            Controls.Add(_vScroll);
            Controls.Add(_hScroll);
        }

        private void OnVerticalScroll(object sender, EventArgs e)
        {
            if (_syncingScrollBars || _model == null)
            {
                return;
            }

            _scrollY = _vScroll.Value;
            Invalidate();
        }

        private void OnHorizontalScroll(object sender, EventArgs e)
        {
            if (_syncingScrollBars || _model == null)
            {
                return;
            }

            _scrollX = _hScroll.Value;
            Invalidate();
        }

        #region 公开属性

        public TableModel Model
        {
            get { return _model; }
            set
            {
                CancelEdit();
                _model = value;

                if (_model != null)
                {
                    _model.EnsureConsistent();
                    _scrollX = 0;
                    _scrollY = 0;
                    SelectCell(0, 0);
                    ZoomToFit();
                }
                else
                {
                    _hasSelection = false;
                }

                Invalidate();
                RaiseSelectionChanged();
            }
        }

        /// <summary>
        /// 缩放比例（px per mm）。
        /// <para>
        /// 名字里带 Zoom 是为了避开 <see cref="Control.Scale(float)"/>：
        /// 直接叫 Scale 会隐藏基类成员并触发 CS0108。
        /// </para>
        /// </summary>
        public double ZoomScale
        {
            get { return _scale; }
            set
            {
                double clamped = Clamp(value, MinScale, MaxScale);
                if (Math.Abs(clamped - _scale) < 1e-6)
                {
                    return;
                }

                _scale = clamped;

                // 缩放会改变内容尺寸，滚动条的范围必须跟着变，
                // 否则放大后滚不到底部、缩小后滚动条还留着空行程。
                ClampScroll();
                Invalidate();
            }
        }

        /// <summary>当前选区。没有选区时范围是 (0,0)。</summary>
        public CellRange Selection
        {
            get { return _hasSelection ? _selection : new CellRange(0, 0); }
        }

        public bool HasSelection
        {
            get { return _hasSelection; }
        }

        public int SelectedRow
        {
            get { return _selection.Row1; }
        }

        public int SelectedColumn
        {
            get { return _selection.Column1; }
        }

        #endregion

        #region 公开方法

        public void SelectCell(int row, int column)
        {
            if (_model == null)
            {
                return;
            }

            SelectRange(row, column, row, column);
        }

        public void SelectRange(int row1, int column1, int row2, int column2)
        {
            if (_model == null)
            {
                return;
            }

            int maxRow = _model.RowCount - 1;
            int maxColumn = _model.ColumnCount - 1;
            if (maxRow < 0 || maxColumn < 0)
            {
                return;
            }

            row1 = Clamp(row1, 0, maxRow);
            row2 = Clamp(row2, 0, maxRow);
            column1 = Clamp(column1, 0, maxColumn);
            column2 = Clamp(column2, 0, maxColumn);

            CellRange range = CellRange.FromPoints(row1, column1, row2, column2);

            // 选区碰到合并单元格时自动扩展到整个合并区，避免"只选中半个格"。
            ExpandSelectionOverMerges(ref range);

            _selection = range;
            _hasSelection = true;

            Invalidate();
            RaiseSelectionChanged();
        }

        public void SelectAll()
        {
            if (_model == null)
            {
                return;
            }

            SelectRange(0, 0, _model.RowCount - 1, _model.ColumnCount - 1);
        }

        /// <summary>
        /// 把指定单元格滚进可视区。
        /// <para>
        /// 插入行/列后新格很可能落在视野外（尤其是插在末尾时），
        /// 只改选区不改滚动量的话，用户看到的是"没反应"。
        /// 这里只做最小的必要位移：已经在视野内就不动，避免视图乱跳。
        /// </para>
        /// </summary>
        public void EnsureCellVisible(int row, int column)
        {
            if (_model == null || row < 0 || column < 0
                || row >= _model.RowCount || column >= _model.ColumnCount)
            {
                return;
            }

            int viewWidth = Math.Max(1,
                Width - RowHeaderWidth
                - (_vScroll != null && _vScroll.Visible ? SystemInformation.VerticalScrollBarWidth : 0));
            int viewHeight = Math.Max(1,
                Height - ColumnHeaderHeight
                - (_hScroll != null && _hScroll.Visible ? SystemInformation.HorizontalScrollBarHeight : 0));

            int left = (int)Math.Floor(_model.GetColumnLeft(column) * _scale);
            int right = (int)Math.Ceiling(
                (_model.GetColumnLeft(column) + _model.GetColumnWidth(column)) * _scale);
            int top = (int)Math.Floor(_model.GetRowTop(row) * _scale);
            int bottom = (int)Math.Ceiling((_model.GetRowTop(row) + _model.GetRowHeight(row)) * _scale);

            if (left < _scrollX)
            {
                _scrollX = left;
            }
            else if (right > _scrollX + viewWidth)
            {
                _scrollX = right - viewWidth;
            }

            if (top < _scrollY)
            {
                _scrollY = top;
            }
            else if (bottom > _scrollY + viewHeight)
            {
                _scrollY = bottom - viewHeight;
            }

            ClampScroll();
            SyncScrollBarValues();
            Invalidate();
        }

        public void ZoomIn()
        {
            ZoomScale = _scale * 1.25;
        }

        public void ZoomOut()
        {
            ZoomScale = _scale / 1.25;
        }

        /// <summary>缩放到刚好装进可视区域。</summary>
        public void ZoomToFit()
        {
            if (_model == null)
            {
                ZoomScale = DefaultScale;
                return;
            }

            double width = _model.TotalWidth;
            double height = _model.TotalHeight;
            if (width <= 0.0 || height <= 0.0)
            {
                ZoomScale = DefaultScale;
                return;
            }

            int availableWidth = Math.Max(80, Width - RowHeaderWidth - 24);
            int availableHeight = Math.Max(80, Height - ColumnHeaderHeight - 24);

            double scaleX = availableWidth / width;
            double scaleY = availableHeight / height;
            double fit = Math.Min(scaleX, scaleY);

            _scrollX = 0;
            _scrollY = 0;
            ZoomScale = Clamp(fit, MinScale, MaxScale);

            // ZoomScale 的 setter 在数值没变时会提前返回，
            // 这里补一次，保证「装进窗口」时滚动条一定归零且范围正确。
            ClampScroll();
            Invalidate();
        }

        /// <summary>
        /// 外部（窗体工具栏）直接改完 <see cref="Model"/> 之后调用，
        /// 让画布重算布局、重绘并广播变更。
        /// <para>
        /// 之所以不让窗体直接改 model 了事：画布把 model 的
        /// <c>EnsureConsistent()</c>、选区合法性、滚动范围都缓存在自己身上，
        /// 绕过这里改会留下越界选区或旧滚动量。
        /// </para>
        /// </summary>
        public void NotifyModelChanged()
        {
            if (_model != null)
            {
                _model.EnsureConsistent();

                // 行列可能被删掉了，原来的选区要收回到合法范围。
                int maxRow = _model.RowCount - 1;
                int maxColumn = _model.ColumnCount - 1;
                if (maxRow >= 0 && maxColumn >= 0)
                {
                    CellRange clamped = CellRange.FromPoints(
                        Clamp(_selection.Row1, 0, maxRow),
                        Clamp(_selection.Column1, 0, maxColumn),
                        Clamp(_selection.Row2, 0, maxRow),
                        Clamp(_selection.Column2, 0, maxColumn));
                    _selection = clamped;
                    _hasSelection = true;
                }
                else
                {
                    _hasSelection = false;
                }

                ClampScroll();
            }

            Invalidate();
            RaiseModelChanged();
            RaiseSelectionChanged();
        }

        /// <summary>窗口尺寸变了之后重新适配缩放（窗体 Show 之后调用一次）。</summary>
        public void FitToWindow()
        {
            ZoomToFit();
        }

        /// <summary>
        /// 当前选区是否"有且只有一个可编辑目标"。
        /// <para>
        /// 判定不能只看 <see cref="CellRange.IsSingleCell"/>：选区压到合并单元格时，
        /// <see cref="SelectRange"/> 会把它扩展成整个合并区（避免"只选中半个格"），
        /// 于是行列数变成 2×2 之类，<c>IsSingleCell</c> 为 <c>false</c>。
        /// 但对用户来说那仍然只是<b>一个</b>格子，打字理应覆盖它。
        /// 所以这里补上"恰好是一个合并区"这一种合法情况。
        /// </para>
        /// </summary>
        private bool IsEditableSelection()
        {
            if (!_hasSelection || _model == null)
            {
                return false;
            }

            if (_selection.IsSingleCell)
            {
                return true;
            }

            // 非单格：只有"整个选区正好等于某一个合并区"时才算一个编辑目标。
            MergeRegion merge = _model.FindMerge(_selection.Row1, _selection.Column1);
            if (merge == null)
            {
                return false;
            }

            return merge.Row == _selection.Row1
                && merge.Column == _selection.Column1
                && merge.LastRow == _selection.Row2
                && merge.LastColumn == _selection.Column2;
        }

        /// <summary>开始编辑当前选中的单元格。</summary>
        public void BeginEditSelectedCell()
        {
            if (!IsEditableSelection())
            {
                return;
            }

            // BeginEditCell 内部会把合并区成员换算回原点格，所以这里直接传选区左上角即可。
            BeginEditCell(_selection.Row1, _selection.Column1);
        }

        public void BeginEditCell(int row, int column)
        {
            BeginEditCell(row, column, null);
        }

        /// <summary>
        /// 进入单元格编辑。
        /// <para>
        /// <paramref name="initialText"/> 为 <c>null</c> 时<b>保留原内容</b>、光标放到末尾，
        /// 对应 Excel 的"在已有内容上编辑"（双击 / F2 / 回车）。
        /// 传空串或具体文字时<b>用它覆盖原内容</b>，对应 Excel 的"选中后直接打字"。
        /// </para>
        /// <para>
        /// 注意光标一律落在末尾，<b>不</b>整段选中：整段选中会让"只想改一个字"变成
        /// "一不小心全部重打"，这正是原来双击编辑用起来别扭的地方。
        /// </para>
        /// </summary>
        public void BeginEditCell(int row, int column, string initialText)
        {
            if (_model == null)
            {
                return;
            }

            // 合并区的非左上角成员没有自己的内容，编辑要落到原点格上。
            MergeRegion merge = _model.FindMerge(row, column);
            if (merge != null)
            {
                row = merge.Row;
                column = merge.Column;
            }

            CellModel cell = _model.GetCell(row, column);
            if (cell == null)
            {
                return;
            }

            EnsureEditBox();
            _editMode = EditMode.Cell;
            _editRow = row;
            _editColumn = column;

            MmRect rect = TableLayout.GetCellRect(_model, row, column);
            Rectangle box = ToPixels(rect);
            _editBox.Bounds = Rectangle.Inflate(box, -3, -3);
            _editBox.Text = initialText != null ? initialText : (cell.Text ?? string.Empty);
            _editBox.ReadOnly = false;
            _editBox.TextAlign = ToTextAlign(cell.HorizontalAlignment);
            _editBox.Visible = true;
            _editBox.BringToFront();
            _editBox.Focus();
            _editBox.SelectionStart = _editBox.TextLength;
            _editBox.SelectionLength = 0;
        }

        public void CancelEdit()
        {
            if (_editBox == null || _editMode == EditMode.None)
            {
                return;
            }

            _suppressEditCommit = true;
            _editBox.Visible = false;
            _suppressEditCommit = false;
            _editMode = EditMode.None;
            Focus();
        }

        /// <summary>
        /// 提交正在编辑的内容（点"确定"时用）。
        /// <para>
        /// 正常情况下点按钮会让编辑框失焦、<c>EditBoxLeave</c> 自动提交；
        /// 但 <c>AcceptButton</c> 被 Enter 触发时不一定先走失焦，
        /// 所以这里再主动兜一次，避免用户刚输入的内容丢失。
        /// </para>
        /// </summary>
        public void CommitPendingEdit()
        {
            if (_editBox == null || _editMode == EditMode.None)
            {
                return;
            }

            CommitEdit();
        }

        #endregion

        #region 撤销 / 重做

        /// <summary>当前是否还有可撤销的改动。</summary>
        public bool CanUndo
        {
            get { return _undoStack.Count > 0; }
        }

        /// <summary>当前是否还有可重做的改动。</summary>
        public bool CanRedo
        {
            get { return _redoStack.Count > 0; }
        }

        /// <summary>
        /// 在任何<b>会改变模型</b>的操作之前调用，把当前状态压进撤销栈。
        /// <para>
        /// 顺序必须是"先存快照，再改模型"：存的是改动<b>之前</b>的样子，
        /// 撤销时整份换回去即可，不需要知道用户具体做了什么。
        /// </para>
        /// <para>
        /// 一次操作里可能连续调用两次（比如粘贴先改文字、再改列宽），
        /// 内容相同就不重复压栈，否则撤销要按好几次才有反应。
        /// </para>
        /// </summary>
        public void PushUndoSnapshot()
        {
            if (_model == null || _applyingHistory)
            {
                return;
            }

            TableModel snapshot = _model.Clone();
            if (snapshot == null)
            {
                return;
            }

            if (_undoStack.Count > 0 && SameModel(_undoStack.Peek(), snapshot))
            {
                return;
            }

            PushSnapshotCore(snapshot);
        }

        /// <summary>
        /// 压入一份<b>调用方已经克隆好</b>的旧状态。
        /// <para>
        /// 用于"改动能否成功还不知道"的场合（比如合并单元格可能因非法而失败）：
        /// 调用方先在改动<b>前</b>克隆一份，改动成功后再交给这里，失败就丢掉。
        /// </para>
        /// </summary>
        public void PushSnapshot(TableModel snapshot)
        {
            if (snapshot == null || _applyingHistory)
            {
                return;
            }

            PushSnapshotCore(snapshot);
        }

        private void PushSnapshotCore(TableModel snapshot)
        {
            if (_undoStack.Count > 0 && SameModel(_undoStack.Peek(), snapshot))
            {
                return;
            }

            _undoStack.Push(snapshot);
            _redoStack.Clear();

            // 超过上限时丢掉最老的一份。Stack 只能从顶部弹，整体倒出来再重建。
            if (_undoStack.Count > MaxUndoDepth)
            {
                TableModel[] keep = _undoStack.ToArray(); // 顶部在前
                _undoStack.Clear();
                for (int i = MaxUndoDepth - 1; i >= 0; i--)
                {
                    _undoStack.Push(keep[i]);
                }
            }
        }

        /// <summary>撤销一步。没有可撤销内容时静默返回 <c>false</c>。</summary>
        public bool Undo()
        {
            if (_model == null || _undoStack.Count == 0)
            {
                return false;
            }

            TableModel current = _model.Clone();
            TableModel previous = _undoStack.Pop();
            if (previous == null)
            {
                return false;
            }

            if (current != null)
            {
                _redoStack.Push(current);
            }

            ApplyHistorySnapshot(previous);
            return true;
        }

        /// <summary>重做一步。</summary>
        public bool Redo()
        {
            if (_model == null || _redoStack.Count == 0)
            {
                return false;
            }

            TableModel current = _model.Clone();
            TableModel next = _redoStack.Pop();
            if (next == null)
            {
                return false;
            }

            if (current != null)
            {
                _undoStack.Push(current);
            }

            ApplyHistorySnapshot(next);
            return true;
        }

        /// <summary>
        /// 当前模型是否与 <paramref name="before"/> 不同。
        /// <para>
        /// 给"改完才知道有没有变化"的操作（均分列宽/行高）用：先克隆一份，
        /// 改完比较，没变就直接返回、不占撤销步。
        /// </para>
        /// </summary>
        public bool HasModelChangedSince(TableModel before)
        {
            if (before == null || _model == null)
            {
                return true;
            }

            return !SameModel(before, _model);
        }

        /// <summary>清空撤销/重做栈（整张表被换掉的场合用，比如"新建表格"）。</summary>
        public void ClearHistory()
        {
            _undoStack.Clear();
            _redoStack.Clear();
        }

        /// <summary>
        /// 把快照换回画布。
        /// <para>
        /// <b>不走 <see cref="Model"/> 的 setter</b>：那个 setter 会把滚动归零并重跑
        /// <c>ZoomToFit</c>，撤销一步视野就跳一次，40 步撤销下来根本看不清在改什么。
        /// 这里只在原地换模型，缩放比例与滚动位置都保留。
        /// </para>
        /// <para>
        /// 快照必须再克隆一份再交给画布：栈里那份还要留给重做用，
        /// 直接挂上去的话后续编辑会把历史记录一起改掉。
        /// </para>
        /// </summary>
        private void ApplyHistorySnapshot(TableModel snapshot)
        {
            int row = _hasSelection ? _selection.Row1 : 0;
            int column = _hasSelection ? _selection.Column1 : 0;

            _applyingHistory = true;
            try
            {
                TableModel restored = snapshot.Clone();
                if (restored == null)
                {
                    return;
                }

                _model = restored;
                _model.EnsureConsistent();

                // 行列数可能变少，选区要重新夹紧；顺带让被撤销的格子回到视野里。
                SelectRange(row, column, row, column);
                EnsureCellVisible(_selection.Row1, _selection.Column1);

                // 通知必须留在 _applyingHistory 为 true 的范围内：
                // 窗体会据此回写属性面板上的列宽/行高/字体等控件，
                // 那些控件的 ValueChanged / CheckedChanged 一旦漏进去，
                // 就会在撤销过程中又压进一份"撤销后的状态"，把历史搅乱。
                RaiseModelChanged();

                Invalidate();
            }
            finally
            {
                _applyingHistory = false;
            }
        }

        /// <summary>比较两份模型的序列化文本是否相同。序列化拿不到文本时按"不同"处理。</summary>
        private static bool SameModel(TableModel a, TableModel b)
        {
            string left = TableStore.ToXmlString(a);
            string right = TableStore.ToXmlString(b);
            if (left == null || right == null)
            {
                return false;
            }

            return string.Equals(left, right, StringComparison.Ordinal);
        }

        #endregion

        #region 坐标换算

        private int OriginXPixel
        {
            get { return RowHeaderWidth - _scrollX; }
        }

        private int OriginYPixel
        {
            get { return ColumnHeaderHeight - _scrollY; }
        }

        private float ToPixelX(double localMm)
        {
            return (float)(OriginXPixel + localMm * _scale);
        }

        private float ToPixelY(double localMm)
        {
            return (float)(OriginYPixel + localMm * _scale);
        }

        private double ToLocalMmX(int pixel)
        {
            return (pixel - OriginXPixel) / _scale;
        }

        private double ToLocalMmY(int pixel)
        {
            return (pixel - OriginYPixel) / _scale;
        }

        private Rectangle ToPixels(MmRect rect)
        {
            float left = ToPixelX(rect.Left);
            float top = ToPixelY(rect.Top);
            float right = ToPixelX(rect.Right);
            float bottom = ToPixelY(rect.Bottom);

            return Rectangle.Round(RectangleF.FromLTRB(left, top, right, bottom));
        }

        #endregion

        #region 绘制

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(BackColor);

            if (_model == null)
            {
                using (Brush textBrush = new SolidBrush(Color.Gray))
                {
                    g.DrawString(
                        "还没有表格。点「粘贴 Excel」或「新建表格」开始。",
                        Font,
                        textBrush,
                        new RectangleF(12, 12, Math.Max(60, Width - 24), 60));
                }

                return;
            }

            DrawCells(g);
            DrawHeaders(g);
            DrawSelection(g);
            DrawResizeHint(g);
        }

        private void DrawCells(Graphics g)
        {
            int rowCount = _model.RowCount;
            int columnCount = _model.ColumnCount;

            // 先画格底与文字，再画线，避免线被格底盖住。
            for (int r = 0; r < rowCount; r++)
            {
                for (int c = 0; c < columnCount; c++)
                {
                    MergeRegion merge = _model.FindMerge(r, c);

                    // 合并区只在原点格画一次。
                    if (merge != null && (merge.Row != r || merge.Column != c))
                    {
                        continue;
                    }

                    MmRect rect = TableLayout.GetCellRect(_model, r, c);
                    Rectangle box = ToPixels(rect);

                    if (!box.IntersectsWith(ClientRectangle))
                    {
                        continue;
                    }

                    DrawCellContent(g, r, c, box);
                }
            }

            DrawGridLines(g);
        }

        private void DrawCellContent(Graphics g, int row, int column, Rectangle box)
        {
            CellModel cell = _model.GetCell(row, column);
            if (cell == null || string.IsNullOrEmpty(cell.Text))
            {
                return;
            }

            double fontHeight = cell.HasOwnFontHeight
                ? cell.FontHeight
                : (_model.Style == null ? 3.5 : _model.Style.FontHeight);

            // 字号太小的时候（缩小视图）就不画字了，否则一片黑。
            float pixelFontSize = (float)Math.Max(1.0, fontHeight * _scale);
            bool bold = cell.Bold || (_model.Style != null && _model.Style.Bold);

            Color color = Enabled ? Color.Black : Color.Gray;

            using (Font font = CreateScaledFont(pixelFontSize, bold, cell.Italic))
            using (Brush brush = new SolidBrush(color))
            {
                double margin = _model.Style == null ? 1.0 : _model.Style.TextMargin;
                int marginPx = (int)Math.Max(1.0, margin * _scale);
                Rectangle textRect = Rectangle.Inflate(box, -marginPx, -marginPx);
                if (textRect.Width <= 0 || textRect.Height <= 0)
                {
                    return;
                }

                StringFormat format = new StringFormat();
                format.Alignment = ToStringAlignment(cell.HorizontalAlignment);
                format.LineAlignment = ToLineAlignment(cell.VerticalAlignment);
                format.Trimming = StringTrimming.EllipsisCharacter;

                // 只有单行才允许不换行溢出被截断；多行统一 WordBreak。
                format.FormatFlags = cell.Text.IndexOf('\n') < 0
                    ? (StringFormatFlags)0
                    : StringFormatFlags.LineLimit;

                g.DrawString(cell.Text, font, brush, textRect, format);
                format.Dispose();
            }
        }

        private Font CreateScaledFont(float pixelSize, bool bold, bool italic)
        {
            FontStyle style = FontStyle.Regular;
            if (bold)
            {
                style |= FontStyle.Bold;
            }

            if (italic)
            {
                style |= FontStyle.Italic;
            }

            // 用等比缩放的字体族，避免不同机器上字体缺失。
            FontFamily family = Font.FontFamily;
            if (pixelSize < 1f)
            {
                pixelSize = 1f;
            }

            try
            {
                return new Font(family, pixelSize, style, GraphicsUnit.Pixel);
            }
            catch (ArgumentException)
            {
                return new Font(FontFamily.GenericSansSerif, pixelSize, style, GraphicsUnit.Pixel);
            }
        }

        private void DrawGridLines(Graphics g)
        {
            List<MmSegment> segments = TableLayout.ComputeSegments(_model);

            float width = _model.Style == null
                ? 1f
                : (float)Math.Max(1.0, _model.Style.LineWidth / 0.25);

            using (Pen pen = new Pen(Color.FromArgb(70, 70, 70), width))
            {
                for (int i = 0; i < segments.Count; i++)
                {
                    MmSegment segment = segments[i];
                    g.DrawLine(
                        pen,
                        ToPixelX(segment.X1),
                        ToPixelY(segment.Y1),
                        ToPixelX(segment.X2),
                        ToPixelY(segment.Y2));
                }
            }
        }

        private void DrawHeaders(Graphics g)
        {
            Rectangle rowHeader = new Rectangle(0, 0, RowHeaderWidth, Height);
            Rectangle columnHeader = new Rectangle(RowHeaderWidth, 0, Math.Max(0, Width - RowHeaderWidth), ColumnHeaderHeight);
            Rectangle corner = new Rectangle(0, 0, RowHeaderWidth, ColumnHeaderHeight);

            using (Brush backBrush = new SolidBrush(Color.FromArgb(243, 243, 243)))
            using (Brush textBrush = new SolidBrush(Color.FromArgb(90, 90, 90)))
            using (Pen borderPen = new Pen(Color.FromArgb(200, 200, 200)))
            {
                g.FillRectangle(backBrush, rowHeader);
                g.FillRectangle(backBrush, columnHeader);
                g.FillRectangle(backBrush, corner);

                g.DrawLine(borderPen, RowHeaderWidth, 0, RowHeaderWidth, Height);
                g.DrawLine(borderPen, 0, ColumnHeaderHeight, Width, ColumnHeaderHeight);

                // 列头："序号-列宽"，例如 "3-12" 表示第 3 列、列宽 12mm
                for (int c = 0; c < _model.ColumnCount; c++)
                {
                    double left = _model.GetColumnLeft(c);
                    double right = left + _model.GetColumnWidth(c);
                    float x1 = ToPixelX(left);
                    float x2 = ToPixelX(right);

                    if (x2 < RowHeaderWidth || x1 > Width)
                    {
                        continue;
                    }

                    RectangleF labelRect = new RectangleF(x1, 0, Math.Max(1, x2 - x1), ColumnHeaderHeight);
                    string label = FormatHeaderLabel(c + 1, _model.GetColumnWidth(c));
                    g.DrawString(label, Font, textBrush, labelRect, HeaderFormat());

                    if (x2 >= RowHeaderWidth)
                    {
                        g.DrawLine(borderPen, x2, 0, x2, ColumnHeaderHeight);
                    }
                }

                // 行头："序号-行高"，例如 "1-12" 表示第 1 行、行高 12mm
                for (int r = 0; r < _model.RowCount; r++)
                {
                    double top = _model.GetRowTop(r);
                    double bottom = top + _model.GetRowHeight(r);
                    float y1 = ToPixelY(top);
                    float y2 = ToPixelY(bottom);

                    if (y2 < ColumnHeaderHeight || y1 > Height)
                    {
                        continue;
                    }

                    RectangleF labelRect = new RectangleF(0, y1, RowHeaderWidth, Math.Max(1, y2 - y1));
                    g.DrawString(FormatHeaderLabel(r + 1, _model.GetRowHeight(r)), Font, textBrush, labelRect, HeaderFormat());

                    if (y2 >= ColumnHeaderHeight)
                    {
                        g.DrawLine(borderPen, 0, y2, RowHeaderWidth, y2);
                    }
                }
            }
        }

        private StringFormat HeaderFormat()
        {
            StringFormat format = new StringFormat();
            format.Alignment = StringAlignment.Center;
            format.LineAlignment = StringAlignment.Center;
            format.Trimming = StringTrimming.EllipsisCharacter;
            return format;
        }

        private static string FormatSize(double millimeters)
        {
            return millimeters.ToString("0.##", CultureInfo.CurrentCulture);
        }

        /// <summary>
        /// 表头标签："序号-尺寸"。例如 "3-12" 表示第 3 行/列、尺寸 12mm。
        /// </summary>
        private static string FormatHeaderLabel(int oneBasedIndex, double millimeters)
        {
            return oneBasedIndex.ToString(CultureInfo.CurrentCulture)
                   + "-" + FormatSize(millimeters);
        }

        private void DrawSelection(Graphics g)
        {
            if (!_hasSelection || _model == null)
            {
                return;
            }

            // 逐个合并区涂色，避免合并格被涂两次导致颜色更深。
            for (int r = _selection.Row1; r <= _selection.Row2; r++)
            {
                for (int c = _selection.Column1; c <= _selection.Column2; c++)
                {
                    MergeRegion merge = _model.FindMerge(r, c);
                    if (merge != null && (merge.Row != r || merge.Column != c))
                    {
                        continue;
                    }

                    MmRect rect = TableLayout.GetCellRect(_model, r, c);
                    Rectangle box = ToPixels(rect);
                    using (Brush brush = new SolidBrush(Color.FromArgb(48, 0, 120, 215)))
                    {
                        g.FillRectangle(brush, box);
                    }

                    using (Pen pen = new Pen(Color.FromArgb(0, 120, 215), 2f))
                    {
                        g.DrawRectangle(pen, box);
                    }
                }
            }
        }

        private void DrawResizeHint(Graphics g)
        {
            if (_dragMode != DragMode.ResizeColumn && _dragMode != DragMode.ResizeRow)
            {
                return;
            }

            using (Pen pen = new Pen(Color.OrangeRed, 2f))
            {
                if (_dragMode == DragMode.ResizeColumn && _dragBoundaryIndex >= 0)
                {
                    float x = ToPixelX(_model.GetColumnLeft(_dragBoundaryIndex));
                    g.DrawLine(pen, x, 0, x, Height);
                }
                else if (_dragMode == DragMode.ResizeRow && _dragBoundaryIndex >= 0)
                {
                    float y = ToPixelY(_model.GetRowTop(_dragBoundaryIndex));
                    g.DrawLine(pen, 0, y, Width, y);
                }
            }
        }

        #endregion

        #region 鼠标

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();

            if (_model == null)
            {
                return;
            }

            if (_editMode != EditMode.None)
            {
                CommitEdit();
            }

            if (e.Button == MouseButtons.Middle)
            {
                _dragMode = DragMode.Panning;
                _dragStartPixel = e.X;
                _dragStartRow = e.Y;
                Cursor = Cursors.SizeAll;
                return;
            }

            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            // 列头区域：点分隔线开始拖列宽，否则什么都不做（双击在 OnMouseDoubleClick 处理）。
            if (e.Y <= ColumnHeaderHeight && e.X > RowHeaderWidth)
            {
                int boundary = HitTestColumnBoundary(e.X);
                if (boundary >= 1)
                {
                    BeginResizeColumn(boundary, e.X);
                }

                return;
            }

            // 行头区域
            if (e.X <= RowHeaderWidth && e.Y > ColumnHeaderHeight)
            {
                int boundary = HitTestRowBoundary(e.Y);
                if (boundary >= 1)
                {
                    BeginResizeRow(boundary, e.Y);
                }

                return;
            }

            // 表格区域内：优先判断是否压到分隔线（在表格里直接拖线更符合直觉）。
            int columnBoundary = HitTestColumnBoundary(e.X);
            if (columnBoundary >= 1 && IsInsideTableArea(e.X, e.Y))
            {
                BeginResizeColumn(columnBoundary, e.X);
                return;
            }

            int rowBoundary = HitTestRowBoundary(e.Y);
            if (rowBoundary >= 1 && IsInsideTableArea(e.X, e.Y))
            {
                BeginResizeRow(rowBoundary, e.Y);
                return;
            }

            // 框选
            int row;
            int column;
            if (TryHitTestCell(e.X, e.Y, out row, out column))
            {
                _dragMode = DragMode.Selecting;
                _dragStartRow = row;
                _dragStartColumn = column;
                SelectRange(row, column, row, column);
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);

            if (_model == null)
            {
                return;
            }

            switch (_dragMode)
            {
                case DragMode.Panning:
                    // 往右拖 = 内容跟着往右走 = 相当于把视口往左移，所以偏移要减小。
                    _scrollX -= e.X - _dragStartPixel;
                    _scrollY -= e.Y - _dragStartRow;
                    _dragStartPixel = e.X;
                    _dragStartRow = e.Y;
                    ClampScroll();
                    // 平移改的是字段，不回填滑块的话滑块会停在原处不动。
                    SyncScrollBarValues();
                    Invalidate();
                    return;

                case DragMode.ResizeColumn:
                    ApplyColumnResize(e.X);
                    return;

                case DragMode.ResizeRow:
                    ApplyRowResize(e.Y);
                    return;

                case DragMode.Selecting:
                    int row;
                    int column;
                    if (TryHitTestCell(e.X, e.Y, out row, out column))
                    {
                        SelectRange(_dragStartRow, _dragStartColumn, row, column);
                    }

                    return;
            }

            UpdateHoverCursor(e.X, e.Y);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);

            if (_dragMode == DragMode.ResizeColumn || _dragMode == DragMode.ResizeRow)
            {
                // 按下时克隆的那份，只有宽度/高度真变了才值得占一步撤销。
                if (_resizeSnapshot != null && HasModelChangedSince(_resizeSnapshot))
                {
                    PushSnapshot(_resizeSnapshot);
                }

                _resizeSnapshot = null;
                RaiseModelChanged();
            }

            if (_dragMode == DragMode.Panning)
            {
                Cursor = Cursors.Default;
            }

            _dragMode = DragMode.None;
            _dragBoundaryIndex = -1;
            Invalidate();
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);

            if (_model == null || e.Button != MouseButtons.Left)
            {
                return;
            }

            // 列头：双击输入精确列宽
            if (e.Y <= ColumnHeaderHeight && e.X > RowHeaderWidth)
            {
                int boundary = HitTestColumnBoundary(e.X);
                int column = boundary >= 1 ? boundary - 1 : HitTestColumn(e.X);
                if (column >= 0)
                {
                    BeginEditColumnWidth(column);
                }

                return;
            }

            // 行头：双击输入精确行高
            if (e.X <= RowHeaderWidth && e.Y > ColumnHeaderHeight)
            {
                int boundary = HitTestRowBoundary(e.Y);
                int row = boundary >= 1 ? boundary - 1 : HitTestRow(e.Y);
                if (row >= 0)
                {
                    BeginEditRowHeight(row);
                }

                return;
            }

            int hitRow;
            int hitColumn;
            if (TryHitTestCell(e.X, e.Y, out hitRow, out hitColumn))
            {
                BeginEditCell(hitRow, hitColumn);
            }
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);

            if (_model == null)
            {
                return;
            }

            if (ModifierKeys.HasFlag(Keys.Control))
            {
                double factor = e.Delta > 0 ? 1.15 : 1.0 / 1.15;
                ZoomScale = _scale * factor;
                Invalidate();
                return;
            }

            // 滚轮一格默认 60 px；内容比可视区短时 ScrollBar 不会出现，
            // 此时滚轮无事可做，直接返回免得白刷一帧。
            int step = Math.Max(24, (int)(Math.Abs(e.Delta) / 120.0 * 60));
            if (e.Delta < 0)
            {
                step = -step;
            }

            if (ModifierKeys.HasFlag(Keys.Shift))
            {
                _scrollX += step;
            }
            else
            {
                _scrollY += step;
            }

            ClampScroll();
            SyncScrollBarValues();
            Invalidate();
        }

        /// <summary>
        /// 把 <c>_scrollX/_scrollY</c> 推给滚动条。
        /// <para>
        /// 滚轮和拖拽平移改的是字段本身，不经过滚动条，
        /// 不补这一步滑块位置就会和实际视图脱节（滑块不动、内容却在滚）。
        /// </para>
        /// </summary>
        private void SyncScrollBarValues()
        {
            if (_vScroll == null || _hScroll == null)
            {
                return;
            }

            _syncingScrollBars = true;
            try
            {
                if (_vScroll.Visible)
                {
                    _vScroll.Value = Clamp(_scrollY, _vScroll.Minimum, MaxReachableValue(_vScroll));
                }

                if (_hScroll.Visible)
                {
                    _hScroll.Value = Clamp(_scrollX, _hScroll.Minimum, MaxReachableValue(_hScroll));
                }
            }
            finally
            {
                _syncingScrollBars = false;
            }
        }

        /// <summary>
        /// 滚动条「真正能停在」的最大 Value。
        /// <para>
        /// WinForms 的 <c>Maximum</c> 比可停位置大 <c>LargeChange - 1</c>
        /// （<c>LayoutScrollBars</c> 里正是按这个语义设的），
        /// 所以回填 Value 时不能再拿 <c>Maximum</c> 当上界，
        /// 否则滑块会越过内容末尾、被 <c>ClampScroll</c> 拉回来后看起来"弹一下"。
        /// </para>
        /// </summary>
        private static int MaxReachableValue(ScrollBar bar)
        {
            return Math.Max(bar.Minimum, bar.Maximum - bar.LargeChange + 1);
        }

        private void UpdateHoverCursor(int x, int y)
        {
            if (x > RowHeaderWidth && y <= ColumnHeaderHeight)
            {
                Cursor = HitTestColumnBoundary(x) >= 1 ? Cursors.SizeWE : Cursors.Default;
                return;
            }

            if (y > ColumnHeaderHeight && x <= RowHeaderWidth)
            {
                Cursor = HitTestRowBoundary(y) >= 1 ? Cursors.SizeNS : Cursors.Default;
                return;
            }

            if (!IsInsideTableArea(x, y))
            {
                Cursor = Cursors.Default;
                return;
            }

            bool onColumnLine = HitTestColumnBoundary(x) >= 1;
            bool onRowLine = HitTestRowBoundary(y) >= 1;

            if (onColumnLine && onRowLine)
            {
                Cursor = Cursors.SizeAll;
            }
            else if (onColumnLine)
            {
                Cursor = Cursors.SizeWE;
            }
            else if (onRowLine)
            {
                Cursor = Cursors.SizeNS;
            }
            else
            {
                Cursor = Cursors.Cross;
            }
        }

        /// <summary>
        /// 点是否落在「表格内容区」（不含行头/列头/两条滚动条）。
        /// <para>
        /// 必须排掉滚动条：滚动条是子控件，鼠标事件一般不会漏到画布上，
        /// 但拖拽平移时坐标会越过滚动条区域，不排掉就会出现
        /// "拖到滚动条上还在改列宽"的怪异手感。
        /// </para>
        /// </summary>
        private bool IsInsideTableArea(int x, int y)
        {
            if (x <= RowHeaderWidth || y <= ColumnHeaderHeight)
            {
                return false;
            }

            if (_vScroll != null && _vScroll.Visible && x >= _vScroll.Left)
            {
                return false;
            }

            if (_hScroll != null && _hScroll.Visible && y >= _hScroll.Top)
            {
                return false;
            }

            return true;
        }

        #endregion

        #region 命中测试

        /// <summary>
        /// 找出鼠标压在哪条列边界上。返回边界索引 0..ColumnCount；
        /// 没压到返回 -1。索引 k 表示"第 k 列的左边界"，k>=1 才可拖动。
        /// </summary>
        private int HitTestColumnBoundary(int x)
        {
            if (_model == null)
            {
                return -1;
            }

            for (int k = 0; k <= _model.ColumnCount; k++)
            {
                float px = ToPixelX(_model.GetColumnLeft(k));
                if (Math.Abs(px - x) <= BoundaryHitTolerance)
                {
                    return k;
                }
            }

            return -1;
        }

        private int HitTestRowBoundary(int y)
        {
            if (_model == null)
            {
                return -1;
            }

            for (int k = 0; k <= _model.RowCount; k++)
            {
                float py = ToPixelY(_model.GetRowTop(k));
                if (Math.Abs(py - y) <= BoundaryHitTolerance)
                {
                    return k;
                }
            }

            return -1;
        }

        private int HitTestColumn(int x)
        {
            if (_model == null)
            {
                return -1;
            }

            double local = ToLocalMmX(x);
            if (local < 0.0 || local > _model.TotalWidth)
            {
                return -1;
            }

            double accumulated = 0.0;
            for (int c = 0; c < _model.ColumnCount; c++)
            {
                accumulated += _model.GetColumnWidth(c);
                if (local <= accumulated)
                {
                    return c;
                }
            }

            return _model.ColumnCount - 1;
        }

        private int HitTestRow(int y)
        {
            if (_model == null)
            {
                return -1;
            }

            double local = ToLocalMmY(y);
            if (local < 0.0 || local > _model.TotalHeight)
            {
                return -1;
            }

            double accumulated = 0.0;
            for (int r = 0; r < _model.RowCount; r++)
            {
                accumulated += _model.GetRowHeight(r);
                if (local <= accumulated)
                {
                    return r;
                }
            }

            return _model.RowCount - 1;
        }

        private bool TryHitTestCell(int x, int y, out int row, out int column)
        {
            row = -1;
            column = -1;

            if (_model == null || !IsInsideTableArea(x, y))
            {
                return false;
            }

            int hitRow = HitTestRow(y);
            int hitColumn = HitTestColumn(x);
            if (hitRow < 0 || hitColumn < 0)
            {
                return false;
            }

            row = hitRow;
            column = hitColumn;
            return true;
        }

        #endregion

        #region 拖动调尺寸

        private void BeginResizeColumn(int boundaryIndex, int mouseX)
        {
            if (_model == null || boundaryIndex < 1 || boundaryIndex > _model.ColumnCount)
            {
                return;
            }

            // 拖动过程中 ApplyColumnResize 会被高频调用，快照只在按下这一刻取一次，
            // 否则一次拖动会压出上百步撤销。
            // 但"按下去却没拖动"也很常见（只是点了一下边界），所以先只克隆，
            // 真正松开时由 OnMouseUp 判断有没有变化，再决定要不要入栈。
            _resizeSnapshot = _model.Clone();

            _dragMode = DragMode.ResizeColumn;
            _dragBoundaryIndex = boundaryIndex;
            _dragStartPixel = mouseX;
            _dragStartValue = _model.GetColumnWidth(boundaryIndex - 1);
            Cursor = Cursors.SizeWE;
            Invalidate();
        }

        private void ApplyColumnResize(int mouseX)
        {
            if (_dragBoundaryIndex < 1 || _dragBoundaryIndex > _model.ColumnCount)
            {
                return;
            }

            int deltaPixels = mouseX - _dragStartPixel;
            double deltaMm = deltaPixels / _scale;

            TableStyle style = _model.Style ?? new TableStyle();
            double candidate = _dragStartValue + deltaMm;

            // 按住 Shift 时不吸附，便于微调。
            if (!ModifierKeys.HasFlag(Keys.Shift))
            {
                candidate = TableLayout.SnapSize(candidate, style.SnapStep, style.MinColumnWidth);
            }
            else if (candidate < style.MinColumnWidth)
            {
                candidate = style.MinColumnWidth;
            }

            _model.ColumnWidths[_dragBoundaryIndex - 1] = candidate;

            Invalidate();
            RaiseModelChanged();
        }

        private void BeginResizeRow(int boundaryIndex, int mouseY)
        {
            if (_model == null || boundaryIndex < 1 || boundaryIndex > _model.RowCount)
            {
                return;
            }

            // 同列宽：按下时只克隆，松开时再决定要不要入栈。
            _resizeSnapshot = _model.Clone();

            _dragMode = DragMode.ResizeRow;
            _dragBoundaryIndex = boundaryIndex;
            _dragStartPixel = mouseY;
            _dragStartValue = _model.GetRowHeight(boundaryIndex - 1);
            Cursor = Cursors.SizeNS;
            Invalidate();
        }

        private void ApplyRowResize(int mouseY)
        {
            if (_dragBoundaryIndex < 1 || _dragBoundaryIndex > _model.RowCount)
            {
                return;
            }

            int deltaPixels = mouseY - _dragStartPixel;
            double deltaMm = deltaPixels / _scale;

            TableStyle style = _model.Style ?? new TableStyle();
            double candidate = _dragStartValue + deltaMm;

            if (!ModifierKeys.HasFlag(Keys.Shift))
            {
                candidate = TableLayout.SnapSize(candidate, style.SnapStep, style.MinRowHeight);
            }
            else if (candidate < style.MinRowHeight)
            {
                candidate = style.MinRowHeight;
            }

            _model.RowHeights[_dragBoundaryIndex - 1] = candidate;

            Invalidate();
            RaiseModelChanged();
        }

        #endregion

        #region 内嵌编辑框

        private void EnsureEditBox()
        {
            if (_editBox != null)
            {
                return;
            }

            _editBox = new TextBox();
            _editBox.Multiline = true;
            _editBox.BorderStyle = BorderStyle.FixedSingle;
            _editBox.Visible = false;
            _editBox.AcceptsReturn = false;
            _editBox.KeyDown += EditBoxKeyDown;
            _editBox.Leave += EditBoxLeave;
            Controls.Add(_editBox);
        }

        private void BeginEditColumnWidth(int column)
        {
            if (_model == null || column < 0 || column >= _model.ColumnCount)
            {
                return;
            }

            EnsureEditBox();
            _editMode = EditMode.ColumnWidth;
            _editBoundaryIndex = column;

            float x = ToPixelX(_model.GetColumnLeft(column));
            _editBox.Bounds = new Rectangle((int)x + 1, 2, Math.Max(60, RowHeaderWidth + 40), ColumnHeaderHeight - 4);
            _editBox.Multiline = false;
            _editBox.Text = FormatSize(_model.GetColumnWidth(column));
            _editBox.TextAlign = HorizontalAlignment.Center;
            _editBox.Visible = true;
            _editBox.BringToFront();
            _editBox.Focus();
            _editBox.SelectAll();
        }

        private void BeginEditRowHeight(int row)
        {
            if (_model == null || row < 0 || row >= _model.RowCount)
            {
                return;
            }

            EnsureEditBox();
            _editMode = EditMode.RowHeight;
            _editBoundaryIndex = row;

            float y = ToPixelY(_model.GetRowTop(row));
            _editBox.Bounds = new Rectangle(2, (int)y + 1, RowHeaderWidth - 4, Math.Max(20, Math.Min(24, (int)(_model.GetRowHeight(row) * _scale) - 2)));
            _editBox.Multiline = false;
            _editBox.Text = FormatSize(_model.GetRowHeight(row));
            _editBox.TextAlign = HorizontalAlignment.Center;
            _editBox.Visible = true;
            _editBox.BringToFront();
            _editBox.Focus();
            _editBox.SelectAll();
        }

        private void EditBoxKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape)
            {
                e.SuppressKeyPress = true;
                CancelEdit();
                return;
            }

            if (e.KeyCode == Keys.Enter)
            {
                // Alt+Enter 插入换行（和 Excel 一致），单独 Enter 提交。
                if (e.Alt && _editMode == EditMode.Cell)
                {
                    int position = _editBox.SelectionStart;
                    _editBox.Text = _editBox.Text.Insert(position, Environment.NewLine);
                    _editBox.SelectionStart = position + Environment.NewLine.Length;
                    e.SuppressKeyPress = true;
                    return;
                }

                e.SuppressKeyPress = true;
                CommitEdit();
                MoveSelectionBy(0, 1);
            }
        }

        private void EditBoxLeave(object sender, EventArgs e)
        {
            if (_suppressEditCommit)
            {
                return;
            }

            CommitEdit();
        }

        private void CommitEdit()
        {
            if (_editBox == null || _editMode == EditMode.None || _suppressEditCommit)
            {
                return;
            }

            // 内容没变就不该占一步撤销（点进去又点出来是最常见的误触）。
            // 这里先比一次，真正改动前才压快照。
            if (IsEditChanged())
            {
                PushUndoSnapshot();
            }

            _suppressEditCommit = true;
            try
            {
                switch (_editMode)
                {
                    case EditMode.Cell:
                        CellModel cell = _model == null ? null : _model.GetCell(_editRow, _editColumn);
                        if (cell != null)
                        {
                            cell.Text = _editBox.Text;
                        }

                        break;

                    case EditMode.ColumnWidth:
                        ApplyColumnWidthFromText(_editBoundaryIndex, _editBox.Text);
                        break;

                    case EditMode.RowHeight:
                        ApplyRowHeightFromText(_editBoundaryIndex, _editBox.Text);
                        break;
                }
            }
            finally
            {
                _editBox.Visible = false;
                _editMode = EditMode.None;
                _editRow = -1;
                _editColumn = -1;
                _editBoundaryIndex = -1;
                _suppressEditCommit = false;
            }

            Invalidate();
            RaiseModelChanged();
            Focus();
        }

        private void ApplyColumnWidthFromText(int column, string text)
        {
            double value;
            if (!TryParseSize(text, out value))
            {
                return;
            }

            TableStyle style = _model.Style ?? new TableStyle();
            if (value < style.MinColumnWidth)
            {
                value = style.MinColumnWidth;
            }

            _model.ColumnWidths[column] = value;
        }

        /// <summary>
        /// 当前编辑框里的内容是否与模型不同。
        /// <para>
        /// 用来避免"点进格子又原样离开"也占掉一步撤销。
        /// 尺寸编辑（列宽/行高）同样适用：数字没改就不记历史。
        /// </para>
        /// </summary>
        private bool IsEditChanged()
        {
            if (_model == null || _editBox == null)
            {
                return false;
            }

            switch (_editMode)
            {
                case EditMode.Cell:
                {
                    CellModel cell = _model.GetCell(_editRow, _editColumn);
                    if (cell == null)
                    {
                        return false;
                    }

                    return !string.Equals(cell.Text ?? string.Empty, _editBox.Text ?? string.Empty, StringComparison.Ordinal);
                }

                case EditMode.ColumnWidth:
                {
                    double value;
                    if (!TryParseSize(_editBox.Text, out value))
                    {
                        return false;
                    }

                    return Math.Abs(_model.GetColumnWidth(_editBoundaryIndex) - value) > 1e-6;
                }

                case EditMode.RowHeight:
                {
                    double value;
                    if (!TryParseSize(_editBox.Text, out value))
                    {
                        return false;
                    }

                    return Math.Abs(_model.GetRowHeight(_editBoundaryIndex) - value) > 1e-6;
                }
            }

            return false;
        }

        private void ApplyRowHeightFromText(int row, string text)
        {
            double value;
            if (!TryParseSize(text, out value))
            {
                return;
            }

            TableStyle style = _model.Style ?? new TableStyle();
            if (value < style.MinRowHeight)
            {
                value = style.MinRowHeight;
            }

            _model.RowHeights[row] = value;
        }

        private static bool TryParseSize(string text, out double value)
        {
            value = 0.0;
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            string trimmed = text.Trim();

            // 中文界面下用户可能输入全角逗号或带单位，做一点宽容处理。
            trimmed = trimmed.Replace("mm", string.Empty).Replace("MM", string.Empty);

            // 表头标签已改成 "序号-尺寸"，用户可能把前缀一起带进来，这里剥掉。
            trimmed = StripIndexPrefix(trimmed);

            if (!double.TryParse(trimmed, NumberStyles.Float, CultureInfo.CurrentCulture, out value)
                && !double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out value))
            {
                return false;
            }

            return value > 0.0;
        }

        /// <summary>
        /// 去掉 "序号-" 前缀："3-12" → "12"，"12.5" 原样返回，"-5" 原样返回（由调用方判非法）。
        /// </summary>
        private static string StripIndexPrefix(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text;
            }

            int separator = text.IndexOf('-');
            if (separator <= 0 || separator >= text.Length - 1)
            {
                return text;
            }

            for (int i = 0; i < separator; i++)
            {
                if (!char.IsDigit(text[i]))
                {
                    return text;
                }
            }

            return text.Substring(separator + 1).Trim();
        }

        private void MoveSelectionBy(int rowDelta, int columnDelta)
        {
            if (_model == null || !_hasSelection)
            {
                return;
            }

            int row = Clamp(_selection.Row1 + rowDelta, 0, _model.RowCount - 1);
            int column = Clamp(_selection.Column1 + columnDelta, 0, _model.ColumnCount - 1);
            SelectCell(row, column);
        }

        #endregion

        #region 直接输入（Excel 风格）

        /// <summary>WM_CHAR：按键经键盘布局与输入法转换之后得到的字符。</summary>
        private const int WmChar = 0x0102;

        /// <summary>WM_IME_CHAR：输入法组合完成后回填的字符（DBCS 下一个汉字会拆成两条消息）。</summary>
        private const int WmImeChar = 0x0286;

        /// <summary>
        /// 拦截字符消息，实现 Excel 的"选中后直接打字就覆盖原内容"。
        /// <para>
        /// 为什么放在 <see cref="WndProc"/> 而不是 <c>OnKeyDown</c>：
        /// <c>OnKeyDown</c> 拿到的是虚拟键码（字母是 <c>Keys.A</c>），
        /// 换成字符还要自己处理 Shift、大写锁、键盘布局；
        /// 而 <c>WM_CHAR</c> 是系统已经转换好的字符，直接可用。
        /// 另外字母键在 <see cref="IsInputKey"/> 里返回 <c>false</c>，
        /// 不会进 <c>OnKeyDown</c>，但仍会产生 <c>WM_CHAR</c>，所以这条路径是通的。
        /// </para>
        /// <para>
        /// 返回值语义见 <see cref="TryBeginTypingOver"/>：<c>true</c> 表示"这一下已经当成文字吃掉了"，
        /// 消息不再往下传，避免控件默认处理再响一声。
        /// </para>
        /// </summary>
        protected override void WndProc(ref Message m)
        {
            if ((m.Msg == WmChar || m.Msg == WmImeChar) && TryBeginTypingOver(m.WParam.ToInt32()))
            {
                m.Result = IntPtr.Zero;
                return;
            }

            base.WndProc(ref m);
        }

        /// <summary>
        /// 把一次字符输入转成"覆盖式编辑"。
        /// <para>
        /// 只有"单选一个单元格且当前没在编辑"时才接管：多格选区直接打字没有明确目标，
        /// 交回原有逻辑更安全。
        /// </para>
        /// </summary>
        /// <returns>已接管返回 <c>true</c>，否则返回 <c>false</c> 让消息继续传递。</returns>
        private bool TryBeginTypingOver(int wParam)
        {
            if (_model == null || !_hasSelection || _editMode != EditMode.None)
            {
                return false;
            }

            // 注意不能用 IsSingleCell：合并单元格被 SelectRange 扩展成整个区块后
            // 行列数不再为 1，但它依然是"一个"编辑目标，打字应当覆盖它。
            if (!IsEditableSelection())
            {
                return false;
            }

            char ch = (char)(wParam & 0xFFFF);

            // 控制字符（Ctrl 组合键、回车、Tab、退格、Esc）不是文字输入，交给原键盘逻辑。
            if (ch < ' ' || ch == '\u007F')
            {
                return false;
            }

            // 输入法开着、且这一下是字母时，这个字母只是拼音的起头，并不是用户要写入的内容
            // （真正的中文会在组合完成后才进编辑框）。此时若把字母原样填进去，
            // 提交后就会残留成"c测试"这样的多余字符，所以只清空内容、交出焦点。
            // 数字和标点不会被输入法拿去组字，照常当作内容写进去。
            if (IsImeActive() && IsAsciiLetter(ch))
            {
                BeginEditCell(_selection.Row1, _selection.Column1, string.Empty);
                return true;
            }

            // 其余情况：这个字符就是用户要输入的第一个字，直接覆盖原内容。
            BeginEditCell(_selection.Row1, _selection.Column1, ch.ToString());
            return true;
        }

        private static bool IsAsciiLetter(char ch)
        {
            return (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z');
        }

        [DllImport("imm32.dll")]
        private static extern IntPtr ImmGetContext(IntPtr hWnd);

        [DllImport("imm32.dll")]
        private static extern bool ImmGetOpenStatus(IntPtr himc);

        [DllImport("imm32.dll")]
        private static extern bool ImmReleaseContext(IntPtr hWnd, IntPtr himc);

        /// <summary>本窗口的输入法是否处于打开状态（中文等）。取不到时按"未打开"处理。</summary>
        private bool IsImeActive()
        {
            try
            {
                IntPtr himc = ImmGetContext(Handle);
                if (himc == IntPtr.Zero)
                {
                    return false;
                }

                try
                {
                    return ImmGetOpenStatus(himc);
                }
                finally
                {
                    ImmReleaseContext(Handle, himc);
                }
            }
            catch
            {
                // imm32 不可用（极少数精简环境）时退化成直接输入，不影响主流程。
                return false;
            }
        }

        #endregion

        #region 键盘

        protected override bool IsInputKey(Keys keyData)
        {
            // 让方向键/回车落到 OnKeyDown，而不是被窗体当成导航吃掉。
            switch (keyData & Keys.KeyCode)
            {
                case Keys.Left:
                case Keys.Right:
                case Keys.Up:
                case Keys.Down:
                case Keys.Enter:
                case Keys.F2:
                    return true;
            }

            // Excel 风格"直接打字覆盖"的前提：这些字符键必须先被当成"输入键"。
            // 若这里返回 false，WinForms 会把字母/数字/符号当成导航命令处理，
            // 系统压根不会为它们生成 WM_CHAR，WndProc 那边就永远等不到消息。
            // 带 Ctrl / Alt 的组合键不算输入（Ctrl+A 全选、Ctrl+C 复制要照旧），
            // 所以只在没有任何修饰键时接管。
            if (_model != null
                && _hasSelection
                && IsEditableSelection()
                && _editMode == EditMode.None
                && (keyData & (Keys.Control | Keys.Alt)) == Keys.None
                && IsTypingKey(keyData & Keys.KeyCode))
            {
                return true;
            }

            // Ctrl+Z / Ctrl+Y 也要落到 OnKeyDown：默认它们会被当成菜单快捷键，
            // 直接被 Form 的 KeyPreview 或控件链吃掉，画布收不到。
            // 这里不能排除 Shift：Ctrl+Shift+Z 也是重做，得放进来交给 OnKeyDown 判断；
            // 只排除 Alt（Alt+Ctrl+Z 之类交给系统）。
            // Ctrl+C / Ctrl+V / Ctrl+A 仍交给默认处理（TextBox 与窗体的既有行为）。
            Keys key = keyData & Keys.KeyCode;
            if ((keyData & Keys.Control) == Keys.Control
                && (keyData & Keys.Alt) == Keys.None
                && (key == Keys.Z || key == Keys.Y))
            {
                return true;
            }

            return base.IsInputKey(keyData);
        }

        /// <summary>粗筛"可能产生字符的键"：字母、主键盘与小键盘数字、空格、标点符号键。</summary>
        private static bool IsTypingKey(Keys key)
        {
            if (key >= Keys.A && key <= Keys.Z)
            {
                return true;
            }

            if (key >= Keys.D0 && key <= Keys.D9)
            {
                return true;
            }

            if (key >= Keys.NumPad0 && key <= Keys.NumPad9)
            {
                return true;
            }

            // Oem1(0xBA) … OemBackslash(0xE2) 覆盖 - = [ ] \ ; ' , . / ` 这些符号键，
            // 中间几个未定义的码位不会真的出现在 keyData 里，一并放行没有副作用。
            if (key >= Keys.Oem1 && key <= Keys.OemBackslash)
            {
                return true;
            }

            return key == Keys.Space;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);

            if (_model == null || _editMode != EditMode.None)
            {
                return;
            }

            // Ctrl+Z / Ctrl+Y 先判断，避免掉进下面的 switch 当成普通键。
            if (e.Control && !e.Alt)
            {
                if (e.KeyCode == Keys.Z && !e.Shift)
                {
                    Undo();
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    return;
                }

                // Ctrl+Shift+Z 与 Ctrl+Y 都当重做，两种习惯都照顾。
                if (e.KeyCode == Keys.Y || (e.KeyCode == Keys.Z && e.Shift))
                {
                    Redo();
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    return;
                }
            }

            switch (e.KeyCode)
            {
                case Keys.F2:
                case Keys.Enter:
                    BeginEditSelectedCell();
                    e.Handled = true;
                    break;

                case Keys.Left:
                    MoveSelectionBy(0, -1);
                    e.Handled = true;
                    break;

                case Keys.Right:
                    MoveSelectionBy(0, 1);
                    e.Handled = true;
                    break;

                case Keys.Up:
                    MoveSelectionBy(-1, 0);
                    e.Handled = true;
                    break;

                case Keys.Down:
                    MoveSelectionBy(1, 0);
                    e.Handled = true;
                    break;

                case Keys.Delete:
                    ClearSelectionText();
                    e.Handled = true;
                    break;
            }
        }

        private void ClearSelectionText()
        {
            if (!_hasSelection || _model == null)
            {
                return;
            }

            // 先把要清的格子收集起来。选区本来就全空时直接返回，
            // 否则按一下 Delete 就白占一步撤销，用户按 Ctrl+Z 会"没反应"。
            List<CellModel> targets = new List<CellModel>();
            for (int r = _selection.Row1; r <= _selection.Row2; r++)
            {
                for (int c = _selection.Column1; c <= _selection.Column2; c++)
                {
                    MergeRegion merge = _model.FindMerge(r, c);
                    if (merge != null && (merge.Row != r || merge.Column != c))
                    {
                        continue;
                    }

                    CellModel cell = _model.GetCell(r, c);
                    if (cell != null && !string.IsNullOrEmpty(cell.Text))
                    {
                        targets.Add(cell);
                    }
                }
            }

            if (targets.Count == 0)
            {
                return;
            }

            PushUndoSnapshot();

            for (int i = 0; i < targets.Count; i++)
            {
                targets[i].Text = string.Empty;
            }

            Invalidate();
            RaiseModelChanged();
        }

        #endregion

        #region 辅助

        private void ExpandSelectionOverMerges(ref CellRange range)
        {
            if (_model == null || _model.Merges == null)
            {
                return;
            }

            // 反复扩展直到稳定：选中交界处的两个合并区时，扩展后可能又碰到新的。
            bool changed = true;
            int guard = 0;
            while (changed && guard++ < 64)
            {
                changed = false;

                for (int i = 0; i < _model.Merges.Count; i++)
                {
                    MergeRegion merge = _model.Merges[i];
                    if (merge == null)
                    {
                        continue;
                    }

                    bool touches = merge.Row <= range.Row2 && range.Row1 <= merge.LastRow
                                && merge.Column <= range.Column2 && range.Column1 <= merge.LastColumn;

                    if (!touches)
                    {
                        continue;
                    }

                    if (merge.Row < range.Row1) { range.Row1 = merge.Row; changed = true; }
                    if (merge.LastRow > range.Row2) { range.Row2 = merge.LastRow; changed = true; }
                    if (merge.Column < range.Column1) { range.Column1 = merge.Column; changed = true; }
                    if (merge.LastColumn > range.Column2) { range.Column2 = merge.LastColumn; changed = true; }
                }
            }
        }

        /// <summary>
        /// 把滚动偏移夹回合法范围，并同步两条滚动条的位置、范围和可见性。
        /// <para>
        /// <b>为什么要迭代两次</b>：纵向滚动条出现后会占掉右侧一条宽，
        /// 横向可视宽度因此变小，可能反而需要横向滚动条；横向滚动条又占掉底部一条高，
        /// 同理影响纵向。两者互相牵制，但最多两轮就收敛，
        /// 所以这里固定跑两遍而不是写递归。
        /// </para>
        /// </summary>
        private void ClampScroll()
        {
            if (_model == null)
            {
                _scrollX = 0;
                _scrollY = 0;
                LayoutScrollBars(false, false, 0, 0, 0, 0);
                return;
            }

            int tableWidth = Math.Max(0, (int)Math.Ceiling(_model.TotalWidth * _scale));
            int tableHeight = Math.Max(0, (int)Math.Ceiling(_model.TotalHeight * _scale));

            int barWidth = SystemInformation.VerticalScrollBarWidth;
            int barHeight = SystemInformation.HorizontalScrollBarHeight;

            // 不含滚动条时的可视尺寸（行头、列头本身不参与滚动）
            int rawViewWidth = Math.Max(1, Width - RowHeaderWidth);
            int rawViewHeight = Math.Max(1, Height - ColumnHeaderHeight);

            bool needV = false;
            bool needH = false;

            for (int pass = 0; pass < 2; pass++)
            {
                int viewWidth = Math.Max(1, rawViewWidth - (needV ? barWidth : 0));
                int viewHeight = Math.Max(1, rawViewHeight - (needH ? barHeight : 0));

                bool nextV = tableHeight > viewHeight;
                bool nextH = tableWidth > viewWidth;

                if (nextV == needV && nextH == needH)
                {
                    break;
                }

                needV = nextV;
                needH = nextH;
            }

            int finalViewWidth = Math.Max(1, rawViewWidth - (needV ? barWidth : 0));
            int finalViewHeight = Math.Max(1, rawViewHeight - (needH ? barHeight : 0));

            int maxScrollX = Math.Max(0, tableWidth - finalViewWidth);
            int maxScrollY = Math.Max(0, tableHeight - finalViewHeight);

            _scrollX = Clamp(_scrollX, ScrollPadding, maxScrollX);
            _scrollY = Clamp(_scrollY, ScrollPadding, maxScrollY);

            LayoutScrollBars(needV, needH, maxScrollX, maxScrollY, finalViewWidth, finalViewHeight);
        }

        /// <summary>
        /// 摆好两条滚动条并写入范围。
        /// <para>
        /// WinForms 滚动条的 <c>Maximum</c> 语义是"能滚到的最大值 + LargeChange - 1"，
        /// 不是内容总长，所以这里必须按 <c>maxScroll + largeChange - 1</c> 换算，
        /// 否则永远差最后一屏滚不到底。
        /// </para>
        /// <para>
        /// <b>坑：LargeChange 的 getter 会被旧 Maximum 截断。</b>
        /// <c>ScrollBar.LargeChange</c> 取值时返回
        /// <c>Math.Min(设定值, Maximum - Minimum + 1)</c>，
        /// 而 <c>Maximum</c> 的 setter 反向也会把放不下的 <c>LargeChange</c> 压小。
        /// 所以写完 <c>LargeChange</c> 再读回来算 <c>Maximum</c>，
        /// 拿到的是被旧 <c>Maximum</c> 截过的值 —— 算出的 <c>Maximum</c> 偏小，
        /// 滑块长度等于整条轨道（看起来"全满"），
        /// 可停位置 <c>Maximum - LargeChange + 1</c> 塌成 0（拖不动）。
        /// 正确做法：<c>largeChange</c> 只存在局部变量里，<c>Maximum</c> 用它算，
        /// 全程不读 <c>bar.LargeChange</c> 属性。
        /// </para>
        /// </summary>
        private void LayoutScrollBars(
            bool needV, bool needH, int maxScrollX, int maxScrollY, int viewWidth, int viewHeight)
        {
            if (_vScroll == null || _hScroll == null)
            {
                return;
            }

            int barWidth = SystemInformation.VerticalScrollBarWidth;
            int barHeight = SystemInformation.HorizontalScrollBarHeight;

            _syncingScrollBars = true;
            try
            {
                _vScroll.Visible = needV;
                if (needV)
                {
                    _vScroll.Bounds = new Rectangle(
                        Width - barWidth,
                        ColumnHeaderHeight,
                        barWidth,
                        Math.Max(1, Height - ColumnHeaderHeight - (needH ? barHeight : 0)));

                    int largeChangeV = Math.Max(1, viewHeight);

                    _vScroll.Minimum = 0;
                    _vScroll.LargeChange = largeChangeV;
                    // Maximum 必须用局部变量算：读 _vScroll.LargeChange 会拿到被旧 Maximum 截断的值。
                    _vScroll.Maximum = maxScrollY + largeChangeV - 1;
                    _vScroll.SmallChange = Math.Max(1, largeChangeV / 8);
                    _vScroll.Value = Clamp(_scrollY, 0, maxScrollY);
                }

                _hScroll.Visible = needH;
                if (needH)
                {
                    _hScroll.Bounds = new Rectangle(
                        RowHeaderWidth,
                        Height - barHeight,
                        Math.Max(1, Width - RowHeaderWidth - (needV ? barWidth : 0)),
                        barHeight);

                    int largeChangeH = Math.Max(1, viewWidth);

                    _hScroll.Minimum = 0;
                    _hScroll.LargeChange = largeChangeH;
                    // 同上：Maximum 用局部变量算，不要回读 LargeChange 属性。
                    _hScroll.Maximum = maxScrollX + largeChangeH - 1;
                    _hScroll.SmallChange = Math.Max(1, largeChangeH / 8);
                    _hScroll.Value = Clamp(_scrollX, 0, maxScrollX);
                }
            }
            finally
            {
                _syncingScrollBars = false;
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            ClampScroll();
            Invalidate();
        }

        private void RaiseModelChanged()
        {
            EventHandler handler = ModelChanged;
            if (handler != null)
            {
                handler(this, EventArgs.Empty);
            }
        }

        private void RaiseSelectionChanged()
        {
            EventHandler handler = SelectionChanged;
            if (handler != null)
            {
                handler(this, EventArgs.Empty);
            }
        }

        private static int Clamp(int value, int min, int max)
        {
            if (value < min) { return min; }
            if (value > max) { return max; }
            return value;
        }

        private static double Clamp(double value, double min, double max)
        {
            if (value < min) { return min; }
            if (value > max) { return max; }
            return value;
        }

        private static HorizontalAlignment ToTextAlign(CellHorizontalAlign align)
        {
            switch (align)
            {
                case CellHorizontalAlign.Left:
                    return HorizontalAlignment.Left;
                case CellHorizontalAlign.Right:
                    return HorizontalAlignment.Right;
                default:
                    return HorizontalAlignment.Center;
            }
        }

        private static StringAlignment ToStringAlignment(CellHorizontalAlign align)
        {
            switch (align)
            {
                case CellHorizontalAlign.Left:
                    return StringAlignment.Near;
                case CellHorizontalAlign.Right:
                    return StringAlignment.Far;
                default:
                    return StringAlignment.Center;
            }
        }

        private static StringAlignment ToLineAlignment(CellVerticalAlign align)
        {
            switch (align)
            {
                case CellVerticalAlign.Top:
                    return StringAlignment.Near;
                case CellVerticalAlign.Bottom:
                    return StringAlignment.Far;
                default:
                    return StringAlignment.Center;
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _editBox != null)
            {
                _editBox.KeyDown -= EditBoxKeyDown;
                _editBox.Leave -= EditBoxLeave;
                _editBox.Dispose();
                _editBox = null;
            }

            // 滚动条是手动 Add 到 Controls 里的，先摘掉事件再交给基类释放，
            // 否则 Dispose 过程中 ValueChanged 可能回调到已释放的 _model。
            if (disposing)
            {
                if (_vScroll != null)
                {
                    _vScroll.ValueChanged -= OnVerticalScroll;
                    _vScroll = null;
                }

                if (_hScroll != null)
                {
                    _hScroll.ValueChanged -= OnHorizontalScroll;
                    _hScroll = null;
                }
            }

            base.Dispose(disposing);
        }

        #endregion
    }
}
