using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using EasyExcelTool.Models;
using EasyExcelTool.Services;

namespace EasyExcelTool.Forms
{
    /// <summary>
    /// 表格编辑器窗口。
    /// <para>
    /// 设计要点：
    /// <list type="bullet">
    ///   <item>窗口里一行 EPLAN API 都没有 —— 图纸写入由 <see cref="TableBuilder"/> 负责，
    ///         这样窗体可以脱离 EPLAN 单独调试（用一个临时 WinForms 程序 new 一个就行）。</item>
    ///   <item>模型对象进来时先 <see cref="TableModel.Clone"/>，确定后把克隆件交回给调用方；
    ///         用户点"取消"时调用方手里的对象一个字节都不会变。</item>
    ///   <item>表格级属性（线宽、图层）直接改 <see cref="TableStyle"/>；
    ///         单元格级属性（字号、粗体、斜体）只作用于当前选区。</item>
    /// </list>
    /// </para>
    /// </summary>
    public sealed class TableEditorForm : Form
    {
        private const int PropertyPanelWidth = 240;

        #region 控件字段

        private readonly GridCanvas _canvas;

        private Label _statusLabel;

        private NumericUpDown _columnWidthBox;
        private NumericUpDown _rowHeightBox;

        private NumericUpDown _cellFontBox;
        private CheckBox _cellBoldBox;
        private CheckBox _cellItalicBox;

        private NumericUpDown _lineWidthBox;
        private TextBox _layerBox;
        private ComboBox _fontIndexBox;

        private ToolStripButton _deleteRowButton;
        private ToolStripButton _deleteColumnButton;
        private ToolStripButton _mergeButton;
        private ToolStripButton _unmergeButton;
        private ToolStripButton _distributeColumnsButton;
        private ToolStripButton _distributeRowsButton;

        /// <summary>刷新界面期间置真，挡住控件事件回头改模型造成的递归。</summary>
        private bool _updating;

        #endregion

        #region 结果

        /// <summary>点"确定"后为编辑结果的副本；取消或直接关窗时为 null。</summary>
        public TableModel ResultModel { get; private set; }

        #endregion

        #region 构造

        /// <summary>插入模式：从空白 3×4 表格开始。</summary>
        public TableEditorForm()
            : this(null, null)
        {
        }

        /// <summary>
        /// 通用构造。
        /// </summary>
        /// <param name="model">初始模型；null 表示新建空白表格。</param>
        /// <param name="caption">窗口标题；空则用默认标题。</param>
        public TableEditorForm(TableModel model, string caption)
        {
            string title = string.IsNullOrEmpty(caption) ? "easyExcel — 表格编辑器" : caption;
            if (model != null && !string.IsNullOrEmpty(model.Name))
            {
                title = title + " — " + model.Name;
            }

            Text = title;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(1000, 660);
            MinimumSize = new Size(760, 500);
            ShowInTaskbar = false;
            KeyPreview = true;
            Font = SystemFonts.MessageBoxFont;

            _canvas = new GridCanvas();
            _canvas.Dock = DockStyle.Fill;
            _canvas.ModelChanged += OnCanvasModelChanged;
            _canvas.SelectionChanged += OnCanvasSelectionChanged;

            ToolStrip toolStrip = BuildToolStrip();
            Panel toolStripGap = BuildToolStripGap();
            Panel propertyPanel = BuildPropertyPanel();
            Panel bottomPanel = BuildBottomPanel();

            // Dock 布局是按 z-order 逆序处理的：先加入 Fill 控件，再加入四周控件，
            // 这样四周先占掉自己的边，Fill 最后填剩下的中间区域。
            // toolStripGap 必须在 toolStrip 之后加入，才会落在工具栏的下方。
            Controls.Add(_canvas);
            Controls.Add(propertyPanel);
            Controls.Add(bottomPanel);
            Controls.Add(toolStripGap);
            Controls.Add(toolStrip);

            TableModel initial = model != null ? model.Clone() : TableModel.CreateEmpty(3, 4);
            initial.EnsureConsistent();
            _canvas.Model = initial;

            RefreshInfo();

            // 构造时窗体还没有真实尺寸，ZoomToFit 算出来的比例不准，
            // 等真正显示出来再适配一次。
            Shown += delegate
            {
                _canvas.FitToWindow();
                RefreshInfo();
            };
        }

        #endregion

        #region 界面构建

        private ToolStrip BuildToolStrip()
        {
            ToolStrip strip = new ToolStrip();
            strip.Dock = DockStyle.Top;
            strip.GripStyle = ToolStripGripStyle.Hidden;

            // Professional 渲染比 System 渲染有渐变背景和明显的悬停态，
            // 但默认配色偏蓝，这里换一张中性灰的配色表，避免抢走画布的注意力。
            ToolStripProfessionalRenderer renderer = new ToolStripProfessionalRenderer(new TableEditorColorTable());
            renderer.RoundedEdges = false;
            strip.Renderer = renderer;

            // 固定高度 + 较大的 ItemPadding：让每条指令之间有留白，
            // 不再挤成一条密集的文字带。
            strip.AutoSize = false;
            strip.Height = 46;
            strip.Padding = new Padding(8, 5, 8, 5);
            strip.ImageScalingSize = new Size(16, 16);
            strip.ShowItemToolTips = true;

            // 第 1 组：数据导入
            strip.Items.Add(CreateButton("粘贴Excel", "从剪贴板读取 Excel 复制的内容，含合并单元格与列宽行高", OnPasteExcel));
            strip.Items.Add(CreateButton("新建…", "丢弃当前内容，重建一个指定行列数的空表格", OnNewTable));

            // 第 2 组：行列增删
            strip.Items.Add(new ToolStripSeparator());
            strip.Items.Add(CreateButton("插行", "在选中行的上方插入一行", OnInsertRow));
            _deleteRowButton = CreateButton("删行", "删除选中的行", OnDeleteRow);
            strip.Items.Add(_deleteRowButton);

            strip.Items.Add(CreateButton("插列", "在选中列的左侧插入一列", OnInsertColumn));
            _deleteColumnButton = CreateButton("删列", "删除选中的列", OnDeleteColumn);
            strip.Items.Add(_deleteColumnButton);

            // 第 3 组：合并与均分
            strip.Items.Add(new ToolStripSeparator());
            _mergeButton = CreateButton("合并", "把选中的多个格子合并成一个", OnMerge);
            strip.Items.Add(_mergeButton);
            _unmergeButton = CreateButton("拆分", "拆开选中的合并单元格", OnUnmerge);
            strip.Items.Add(_unmergeButton);
            _distributeColumnsButton = CreateButton("均分列", "让选中的列宽度相同", OnDistributeColumns);
            strip.Items.Add(_distributeColumnsButton);
            _distributeRowsButton = CreateButton("均分行", "让选中的行高度相同", OnDistributeRows);
            strip.Items.Add(_distributeRowsButton);

            // 第 4 组：模板与清空
            strip.Items.Add(new ToolStripSeparator());

            ToolStripDropDownButton templateButton = new ToolStripDropDownButton("模板");
            templateButton.DisplayStyle = ToolStripItemDisplayStyle.Text;
            templateButton.ToolTipText = "把当前表格存成模板，或载入已有模板";
            templateButton.Padding = ButtonPadding;
            templateButton.Margin = ButtonMargin;
            templateButton.DropDownOpening += OnTemplateMenuOpening;
            strip.Items.Add(templateButton);

            strip.Items.Add(CreateButton("清空", "保留行列结构与合并关系，只清除文字", OnClearContent));

            // 第 5 组：显示比例
            strip.Items.Add(new ToolStripSeparator());
            strip.Items.Add(CreateButton("放大", "放大显示", delegate { _canvas.ZoomIn(); RefreshStatus(); }));
            strip.Items.Add(CreateButton("缩小", "缩小显示", delegate { _canvas.ZoomOut(); RefreshStatus(); }));
            strip.Items.Add(CreateButton("适应", "缩放到刚好显示整张表", delegate { _canvas.FitToWindow(); RefreshStatus(); }));

            return strip;
        }

        /// <summary>
        /// 工具栏与画布之间的分隔带：8px 空白 + 一条底边线，
        /// 让"指令区域"和"画布区域"在视觉上明确分开。
        /// </summary>
        private static Panel BuildToolStripGap()
        {
            Panel gap = new Panel();
            gap.Dock = DockStyle.Top;
            gap.Height = 8;
            gap.BackColor = Color.FromArgb(238, 238, 238);
            gap.Paint += delegate(object sender, PaintEventArgs e)
            {
                using (Pen pen = new Pen(Color.FromArgb(196, 196, 196)))
                {
                    int y = gap.Height - 1;
                    e.Graphics.DrawLine(pen, 0, y, gap.Width, y);
                }
            };

            return gap;
        }

        /// <summary>中性灰的工具栏配色，比默认的蓝色配置更素净。</summary>
        private sealed class TableEditorColorTable : ProfessionalColorTable
        {
            public override Color ToolStripGradientBegin
            {
                get { return Color.FromArgb(252, 252, 252); }
            }

            public override Color ToolStripGradientMiddle
            {
                get { return Color.FromArgb(247, 247, 247); }
            }

            public override Color ToolStripGradientEnd
            {
                get { return Color.FromArgb(238, 238, 238); }
            }

            public override Color ToolStripBorder
            {
                get { return Color.FromArgb(196, 196, 196); }
            }

            public override Color ButtonSelectedGradientBegin
            {
                get { return Color.FromArgb(221, 234, 247); }
            }

            public override Color ButtonSelectedGradientEnd
            {
                get { return Color.FromArgb(203, 223, 243); }
            }

            public override Color ButtonSelectedBorder
            {
                get { return Color.FromArgb(153, 186, 220); }
            }

            public override Color ButtonPressedGradientBegin
            {
                get { return Color.FromArgb(197, 220, 243); }
            }

            public override Color ButtonPressedGradientMiddle
            {
                get { return Color.FromArgb(197, 220, 243); }
            }

            public override Color ButtonPressedGradientEnd
            {
                get { return Color.FromArgb(181, 211, 240); }
            }

            public override Color SeparatorDark
            {
                get { return Color.FromArgb(198, 198, 198); }
            }

            public override Color SeparatorLight
            {
                get { return Color.FromArgb(250, 250, 250); }
            }

            public override Color ToolStripDropDownBackground
            {
                get { return Color.FromArgb(252, 252, 252); }
            }

            public override Color ImageMarginGradientBegin
            {
                get { return Color.FromArgb(247, 247, 247); }
            }

            public override Color ImageMarginGradientMiddle
            {
                get { return Color.FromArgb(247, 247, 247); }
            }

            public override Color ImageMarginGradientEnd
            {
                get { return Color.FromArgb(247, 247, 247); }
            }
        }

        private Panel BuildPropertyPanel()
        {
            Panel panel = new Panel();
            panel.Dock = DockStyle.Right;
            panel.Width = PropertyPanelWidth;
            panel.BackColor = SystemColors.Control;
            panel.AutoScroll = true;

            panel.Controls.Add(BuildSizeGroup());
            panel.Controls.Add(BuildCellGroup());
            panel.Controls.Add(BuildTableGroup());

            return panel;
        }

        private GroupBox BuildSizeGroup()
        {
            GroupBox group = new GroupBox();
            group.Text = "尺寸（作用于选中区域）";
            group.SetBounds(8, 6, 220, 104);

            Label columnLabel = new Label();
            columnLabel.Text = "列宽 mm";
            columnLabel.SetBounds(10, 24, 66, 20);

            _columnWidthBox = CreateSizeBox(2.0M, 500.0M);
            _columnWidthBox.SetBounds(80, 21, 76, 24);
            _columnWidthBox.ValueChanged += OnColumnWidthChanged;

            Label rowLabel = new Label();
            rowLabel.Text = "行高 mm";
            rowLabel.SetBounds(10, 54, 66, 20);

            _rowHeightBox = CreateSizeBox(2.0M, 500.0M);
            _rowHeightBox.SetBounds(80, 51, 76, 24);
            _rowHeightBox.ValueChanged += OnRowHeightChanged;

            Label hint = new Label();
            hint.Text = "提示：也可以直接拖分隔线";
            hint.ForeColor = SystemColors.GrayText;
            hint.SetBounds(10, 78, 200, 20);

            group.Controls.AddRange(new Control[]
            {
                columnLabel, _columnWidthBox, rowLabel, _rowHeightBox, hint
            });

            return group;
        }

        private GroupBox BuildCellGroup()
        {
            GroupBox group = new GroupBox();
            group.Text = "文字（作用于选中区域）";
            group.SetBounds(8, 116, 220, 108);

            Label fontLabel = new Label();
            fontLabel.Text = "字号 mm";
            fontLabel.SetBounds(10, 24, 66, 20);

            _cellFontBox = CreateSizeBox(0.0M, 50.0M);
            _cellFontBox.SetBounds(80, 21, 76, 24);
            _cellFontBox.ValueChanged += OnCellFontChanged;

            _cellBoldBox = new CheckBox();
            _cellBoldBox.Text = "粗体";
            _cellBoldBox.SetBounds(10, 52, 70, 22);
            _cellBoldBox.CheckedChanged += OnCellBoldChanged;

            _cellItalicBox = new CheckBox();
            _cellItalicBox.Text = "斜体";
            _cellItalicBox.SetBounds(86, 52, 70, 22);
            _cellItalicBox.CheckedChanged += OnCellItalicChanged;

            Label hint = new Label();
            hint.Text = "字号填 0 表示跟随表格整体";
            hint.ForeColor = SystemColors.GrayText;
            hint.SetBounds(10, 78, 200, 20);

            group.Controls.AddRange(new Control[]
            {
                fontLabel, _cellFontBox, _cellBoldBox, _cellItalicBox, hint
            });

            return group;
        }

        private GroupBox BuildTableGroup()
        {
            GroupBox group = new GroupBox();
            group.Text = "表格整体与字体";
            group.SetBounds(8, 230, 220, 172);

            Label lineLabel = new Label();
            lineLabel.Text = "线宽 mm";
            lineLabel.SetBounds(10, 24, 66, 20);

            _lineWidthBox = CreateSizeBox(0.1M, 5.0M);
            _lineWidthBox.SetBounds(80, 21, 76, 24);
            _lineWidthBox.ValueChanged += OnLineWidthChanged;

            Label fontLabel = new Label();
            fontLabel.Text = "字体";
            fontLabel.SetBounds(10, 54, 66, 20);

            _fontIndexBox = new ComboBox();
            _fontIndexBox.DropDownStyle = ComboBoxStyle.DropDownList;
            _fontIndexBox.SetBounds(80, 51, 126, 24);
            BuildFontIndexItems(_fontIndexBox);
            _fontIndexBox.SelectedIndexChanged += OnFontIndexChanged;

            Label layerLabel = new Label();
            layerLabel.Text = "图层名";
            layerLabel.SetBounds(10, 84, 66, 20);

            _layerBox = new TextBox();
            _layerBox.SetBounds(80, 81, 126, 24);
            _layerBox.Leave += OnLayerNameCommit;
            _layerBox.KeyDown += OnLayerBoxKeyDown;

            Label hint = new Label();
            hint.Text = "字体取自项目设置的 字体1…字体10";
            hint.ForeColor = SystemColors.GrayText;
            hint.SetBounds(10, 110, 200, 18);

            Label hint2 = new Label();
            hint2.Text = "改动整表生效；图层留空 = 页面默认";
            hint2.ForeColor = SystemColors.GrayText;
            hint2.SetBounds(10, 130, 200, 18);

            Label hint3 = new Label();
            hint3.Text = "改完图层名请按回车或移开焦点";
            hint3.ForeColor = SystemColors.GrayText;
            hint3.SetBounds(10, 148, 200, 18);

            group.Controls.AddRange(new Control[]
            {
                lineLabel, _lineWidthBox, fontLabel, _fontIndexBox,
                layerLabel, _layerBox, hint, hint2, hint3
            });

            return group;
        }

        /// <summary>往字体下拉框里填「字体1…字体10」，索引 0 对应 EPLAN 的字体1。</summary>
        private static void BuildFontIndexItems(ComboBox box)
        {
            if (box == null)
            {
                return;
            }

            box.Items.Clear();
            for (int i = TableStyle.MinFontIndex; i <= TableStyle.MaxFontIndex; i++)
            {
                box.Items.Add("字体" + i.ToString(CultureInfo.CurrentCulture));
            }
        }

        private Panel BuildBottomPanel()
        {
            Panel panel = new Panel();
            panel.Dock = DockStyle.Bottom;
            panel.Height = 48;
            panel.Padding = new Padding(10, 8, 10, 8);
            panel.BackColor = SystemColors.Control;

            _statusLabel = new Label();
            _statusLabel.Dock = DockStyle.Fill;
            _statusLabel.TextAlign = ContentAlignment.MiddleLeft;
            _statusLabel.AutoEllipsis = true;

            Panel buttonPanel = new Panel();
            buttonPanel.Dock = DockStyle.Right;
            buttonPanel.Width = 190;

            Button cancelButton = new Button();
            cancelButton.Text = "取消";
            cancelButton.DialogResult = DialogResult.Cancel;
            cancelButton.Dock = DockStyle.Right;
            cancelButton.Width = 86;
            cancelButton.Margin = new Padding(0, 0, 6, 0);

            Button okButton = new Button();
            okButton.Text = "确定";
            okButton.DialogResult = DialogResult.OK;
            okButton.Dock = DockStyle.Right;
            okButton.Width = 86;
            okButton.Click += OnConfirm;

            // Dock=Right 的控件按加入顺序从右往左排，先加的在最右边。
            buttonPanel.Controls.Add(cancelButton);
            buttonPanel.Controls.Add(okButton);

            panel.Controls.Add(_statusLabel);
            panel.Controls.Add(buttonPanel);

            // 刻意不设 AcceptButton。
            // 这个窗体里有一堆 NumericUpDown（列宽/行高/字号/线宽），用户改数字时
            // 习惯按回车表示"这个数填完了"，并不是要确认整张表。一旦把回车绑到
            // 「确定」上，参数还没调完就直接进插入表格了。
            // 回车因此只交给各输入框自己处理（见 OnSizeBoxKeyDown / OnLayerBoxKeyDown），
            // 真正确认时点「确定」按钮即可。
            CancelButton = cancelButton;

            return panel;
        }

        /// <summary>文字按钮的内边距，撑开条目内部的留白。</summary>
        private static readonly Padding ButtonPadding = new Padding(7, 3, 7, 3);

        /// <summary>相邻按钮之间再留一点空隙。</summary>
        private static readonly Padding ButtonMargin = new Padding(1, 2, 1, 2);

        private static ToolStripButton CreateButton(string text, string tooltip, EventHandler onClick)
        {
            ToolStripButton button = new ToolStripButton(text);
            button.DisplayStyle = ToolStripItemDisplayStyle.Text;
            button.ToolTipText = tooltip;
            button.AutoToolTip = false;
            button.Padding = ButtonPadding;
            button.Margin = ButtonMargin;
            button.Click += onClick;
            return button;
        }

        private static NumericUpDown CreateSizeBox(decimal minimum, decimal maximum)
        {
            NumericUpDown box = new NumericUpDown();
            box.DecimalPlaces = 2;
            box.Increment = 0.5M;
            box.Minimum = minimum;
            box.Maximum = maximum;
            box.TextAlign = HorizontalAlignment.Right;

            // 回车在数字框里只表示"这个数字填完了"，绝不能冒泡到窗体的 AcceptButton，
            // 否则用户改完列宽顺手回车，就直接跳到插入表格，参数还没调完。
            // 这里把回车吃掉，顺便把焦点撤走，让 ValueChanged / Leave 先跑完。
            box.KeyDown += OnSizeBoxKeyDown;
            return box;
        }

        /// <summary>
        /// 数字框里的回车：只表示"这个数字填完了"——提交本次编辑、把焦点交给
        /// 下一个可编辑控件，不确认整张表格。
        /// <para>
        /// 窗体本身没有设 <c>AcceptButton</c>，回车不会跳到「确定」；
        /// 这里再显式吃掉按键，一是让焦点按 Tab 顺序移到下一个参数，
        /// 二是保证 <c>ValueChanged</c> / <c>Leave</c> 先把新值提交给模型。
        /// </para>
        /// </summary>
        private static void OnSizeBoxKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter && e.KeyCode != Keys.Return)
            {
                return;
            }

            e.Handled = true;
            e.SuppressKeyPress = true;

            Control control = sender as Control;
            if (control == null || control.Parent == null)
            {
                return;
            }

            // 把焦点交给下一个可编辑控件，用户接着改别的参数；
            // 失去焦点也会让数字框把刚输入的值提交给模型。
            control.Parent.SelectNextControl(control, true, true, true, true);
        }

        #endregion

        #region 画布事件与界面刷新

        private void OnCanvasModelChanged(object sender, EventArgs e)
        {
            RefreshInfo();
        }

        private void OnCanvasSelectionChanged(object sender, EventArgs e)
        {
            RefreshInfo();
        }

        private void RefreshInfo()
        {
            TableModel model = _canvas.Model;

            _updating = true;
            try
            {
                bool hasModel = model != null;
                CellRange range = _canvas.Selection;
                bool hasSelection = hasModel && _canvas.HasSelection;

                if (_deleteRowButton != null)
                {
                    _deleteRowButton.Enabled = hasSelection && model.RowCount > 1;
                }

                if (_deleteColumnButton != null)
                {
                    _deleteColumnButton.Enabled = hasSelection && model.ColumnCount > 1;
                }

                if (_mergeButton != null)
                {
                    MergeRegion covering = hasSelection
                        ? model.FindMerge(range.Row1, range.Column1)
                        : null;
                    bool isExactMerge = covering != null
                        && covering.Row == range.Row1
                        && covering.Column == range.Column1
                        && covering.LastRow == range.Row2
                        && covering.LastColumn == range.Column2;

                    // 选区大于一格时"合并"可用；如果选区正好就是一个合并区，
                    // 按钮文字改成"拆分"更直观，但这里保持文字稳定，只切换可用性。
                    _mergeButton.Enabled = hasSelection && !range.IsSingleCell && !isExactMerge;
                }

                if (_unmergeButton != null)
                {
                    MergeRegion covering = hasSelection
                        ? model.FindMerge(range.Row1, range.Column1)
                        : null;
                    _unmergeButton.Enabled = covering != null && !covering.IsSingleCell;
                }

                if (_distributeColumnsButton != null)
                {
                    _distributeColumnsButton.Enabled = hasSelection && range.ColumnCount > 1;
                }

                if (_distributeRowsButton != null)
                {
                    _distributeRowsButton.Enabled = hasSelection && range.RowCount > 1;
                }

                if (hasModel)
                {
                    if (hasSelection && range.Column1 < model.ColumnCount)
                    {
                        SetNumeric(_columnWidthBox, model.GetColumnWidth(range.Column1));
                    }

                    if (hasSelection && range.Row1 < model.RowCount)
                    {
                        SetNumeric(_rowHeightBox, model.GetRowHeight(range.Row1));
                    }

                    if (hasSelection)
                    {
                        int row = range.Row1;
                        int column = range.Column1;
                        MergeRegion covering = model.FindMerge(row, column);
                        if (covering != null)
                        {
                            // 合并区只有左上角持有格式，其余成员读出来都是默认值。
                            row = covering.Row;
                            column = covering.Column;
                        }

                        CellModel cell = model.GetCell(row, column);
                        if (cell != null)
                        {
                            SetNumeric(_cellFontBox, cell.HasOwnFontHeight ? cell.FontHeight : 0.0);
                            _cellBoldBox.Checked = cell.Bold;
                            _cellItalicBox.Checked = cell.Italic;
                        }
                    }

                    if (model.Style != null)
                    {
                        SetNumeric(_lineWidthBox, model.Style.LineWidth);
                        _layerBox.Text = model.Style.LayerName ?? string.Empty;

                        if (_fontIndexBox != null)
                        {
                            int fontIndex = model.Style.FontIndex;
                            if (fontIndex < TableStyle.MinFontIndex || fontIndex > TableStyle.MaxFontIndex)
                            {
                                fontIndex = TableStyle.DefaultFontIndex;
                            }

                            // ComboBox 从 0 开始，EPLAN 字体编号从 1 开始。
                            int selected = fontIndex - TableStyle.MinFontIndex;
                            if (selected >= 0 && selected < _fontIndexBox.Items.Count
                                && _fontIndexBox.SelectedIndex != selected)
                            {
                                _fontIndexBox.SelectedIndex = selected;
                            }
                        }
                    }
                }
            }
            finally
            {
                _updating = false;
            }

            RefreshStatus();
        }

        private void RefreshStatus()
        {
            TableModel model = _canvas.Model;
            if (model == null)
            {
                _statusLabel.Text = "无表格";
                return;
            }

            // 状态栏空间有限，只在真正有历史时才提撤销，平时只留输入提示。
            string hint = _canvas.CanUndo ? "    Ctrl+Z 撤销 / Ctrl+Y 重做" : string.Empty;
            string text = string.Format(
                "{0} 行 × {1} 列    总尺寸 {2:0.#} × {3:0.#} mm    缩放 {4:0}%"
                + "    单击后直接打字即覆盖，双击或 F2 编改原内容{5}",
                model.RowCount,
                model.ColumnCount,
                model.TotalWidth,
                model.TotalHeight,
                _canvas.ZoomScale * 100.0,
                hint);

            if (_canvas.HasSelection)
            {
                CellRange range = _canvas.Selection;
                text += string.Format(
                    "    选中 {0}:{1}",
                    CellName(range.Row1, range.Column1),
                    CellName(range.Row2, range.Column2));

                MergeRegion merge = model.FindMerge(range.Row1, range.Column1);
                if (merge != null && !merge.IsSingleCell)
                {
                    text += string.Format("（合并 {0} 行 × {1} 列）", merge.RowSpan, merge.ColumnSpan);
                }
            }

            _statusLabel.Text = text;
        }

        private static void SetNumeric(NumericUpDown box, double value)
        {
            if (box == null || double.IsNaN(value) || double.IsInfinity(value))
            {
                return;
            }

            decimal candidate;
            try
            {
                candidate = (decimal)value;
            }
            catch (OverflowException)
            {
                return;
            }

            if (candidate < box.Minimum)
            {
                candidate = box.Minimum;
            }

            if (candidate > box.Maximum)
            {
                candidate = box.Maximum;
            }

            if (box.Value != candidate)
            {
                box.Value = candidate;
            }
        }

        private static string CellName(int row, int column)
        {
            return GetColumnName(column) + (row + 1).ToString();
        }

        private static string GetColumnName(int column)
        {
            if (column < 0)
            {
                return "?";
            }

            string name = string.Empty;
            int value = column;
            do
            {
                name = (char)('A' + (value % 26)) + name;
                value = (value / 26) - 1;
            }
            while (value >= 0);

            return name;
        }

        #endregion

        #region 尺寸与格式

        private void OnColumnWidthChanged(object sender, EventArgs e)
        {
            if (_updating)
            {
                return;
            }

            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            double value = (double)_columnWidthBox.Value;
            if (value <= 0.0)
            {
                return;
            }

            CellRange range = _canvas.Selection;

            // NumericUpDown 的上下箭头每动一格就触发一次 Changed。
            // 值没变（比如被 RefreshInfo 回写一次）就不该占一步撤销。
            bool changed = false;
            for (int c = range.Column1; c <= range.Column2 && c < model.ColumnCount; c++)
            {
                if (Math.Abs(model.ColumnWidths[c] - value) > 1e-6)
                {
                    changed = true;
                    break;
                }
            }

            if (!changed)
            {
                return;
            }

            // 这里是用户用属性面板改列宽，属于一次独立编辑，先压撤销快照。
            _canvas.PushUndoSnapshot();

            for (int c = range.Column1; c <= range.Column2 && c < model.ColumnCount; c++)
            {
                model.ColumnWidths[c] = value;
            }

            _canvas.NotifyModelChanged();
        }

        private void OnRowHeightChanged(object sender, EventArgs e)
        {
            if (_updating)
            {
                return;
            }

            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            double value = (double)_rowHeightBox.Value;
            if (value <= 0.0)
            {
                return;
            }

            CellRange range = _canvas.Selection;

            bool changed = false;
            for (int r = range.Row1; r <= range.Row2 && r < model.RowCount; r++)
            {
                if (Math.Abs(model.RowHeights[r] - value) > 1e-6)
                {
                    changed = true;
                    break;
                }
            }

            if (!changed)
            {
                return;
            }

            _canvas.PushUndoSnapshot();

            for (int r = range.Row1; r <= range.Row2 && r < model.RowCount; r++)
            {
                model.RowHeights[r] = value;
            }

            _canvas.NotifyModelChanged();
        }

        private void OnCellFontChanged(object sender, EventArgs e)
        {
            if (_updating)
            {
                return;
            }

            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            double value = (double)_cellFontBox.Value;
            double target = value <= 0.0 ? CellModel.InheritFontHeight : value;
            ApplyToSelectedCells(model, delegate(CellModel cell)
            {
                if (Math.Abs(cell.FontHeight - target) < 1e-6)
                {
                    return false;
                }

                cell.FontHeight = target;
                return true;
            });
        }

        private void OnCellBoldChanged(object sender, EventArgs e)
        {
            if (_updating)
            {
                return;
            }

            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            bool bold = _cellBoldBox.Checked;
            ApplyToSelectedCells(model, delegate(CellModel cell)
            {
                if (cell.Bold == bold)
                {
                    return false;
                }

                cell.Bold = bold;
                return true;
            });
        }

        private void OnCellItalicChanged(object sender, EventArgs e)
        {
            if (_updating)
            {
                return;
            }

            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            bool italic = _cellItalicBox.Checked;
            ApplyToSelectedCells(model, delegate(CellModel cell)
            {
                if (cell.Italic == italic)
                {
                    return false;
                }

                cell.Italic = italic;
                return true;
            });
        }

        /// <summary>
        /// 把改动应用到选区内所有真正的格子（跳过多余的合并占位格）。
        /// <para>
        /// <paramref name="apply"/> 只在<b>值确实不同</b>时才写回并返回 <c>true</c>，
        /// 相同就返回 <c>false</c> 不做任何修改。
        /// </para>
        /// <para>
        /// 全部格子都没变时什么也不做、不占撤销步——数值框被 <see cref="RefreshInfo"/>
        /// 回写、或用户把开关拨回原位，都不该让用户按一次 Ctrl+Z 却像没反应。
        /// </para>
        /// </summary>
        private void ApplyToSelectedCells(TableModel model, Func<CellModel, bool> apply)
        {
            CellRange range = _canvas.Selection;

            // 快照必须在改动之前取，所以先克隆一份；没变化就把它丢掉。
            TableModel before = model.Clone();

            bool changed = false;
            for (int r = range.Row1; r <= range.Row2; r++)
            {
                for (int c = range.Column1; c <= range.Column2; c++)
                {
                    if (model.FindMerge(r, c) != null && !model.IsMergeOrigin(r, c))
                    {
                        continue;
                    }

                    CellModel cell = model.GetCell(r, c);
                    if (cell != null && apply(cell))
                    {
                        changed = true;
                    }
                }
            }

            if (!changed)
            {
                return;
            }

            _canvas.PushSnapshot(before);
            _canvas.NotifyModelChanged();
        }

        private void OnFontIndexChanged(object sender, EventArgs e)
        {
            if (_updating)
            {
                return;
            }

            TableModel model = _canvas.Model;
            if (model == null || model.Style == null || _fontIndexBox == null)
            {
                return;
            }

            // ComboBox 的 SelectedIndex 从 0 开始，EPLAN 的字体编号从 1 开始。
            int index = _fontIndexBox.SelectedIndex + TableStyle.MinFontIndex;
            if (index < TableStyle.MinFontIndex || index > TableStyle.MaxFontIndex)
            {
                return;
            }

            if (index == model.Style.FontIndex)
            {
                return;
            }

            _canvas.PushUndoSnapshot();
            model.Style.FontIndex = index;
            _canvas.NotifyModelChanged();
        }

        private void OnLineWidthChanged(object sender, EventArgs e)
        {
            if (_updating)
            {
                return;
            }

            TableModel model = _canvas.Model;
            if (model == null || model.Style == null)
            {
                return;
            }

            _canvas.PushUndoSnapshot();
            model.Style.LineWidth = (double)_lineWidthBox.Value;
            _canvas.NotifyModelChanged();
        }

        private void OnLayerBoxKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                ApplyLayerName();
            }
        }

        private void OnLayerNameCommit(object sender, EventArgs e)
        {
            ApplyLayerName();
        }

        private void ApplyLayerName()
        {
            if (_updating)
            {
                return;
            }

            TableModel model = _canvas.Model;
            if (model == null || model.Style == null)
            {
                return;
            }

            string name = (_layerBox.Text ?? string.Empty).Trim();
            string current = model.Style.LayerName ?? string.Empty;
            if (string.Equals(name, current, StringComparison.Ordinal))
            {
                return;
            }

            _canvas.PushUndoSnapshot();
            model.Style.LayerName = name;
            _canvas.NotifyModelChanged();
        }

        #endregion

        #region 粘贴与新建

        private void OnPasteExcel(object sender, EventArgs e)
        {
            ClipboardParseResult parsed = ClipboardParser.ParseFromClipboard();
            if (parsed == null || !parsed.Success)
            {
                string message = parsed != null && !string.IsNullOrEmpty(parsed.Message)
                    ? parsed.Message
                    : "剪贴板里没有找到表格数据。\r\n请先在 Excel 里选中区域并按 Ctrl+C。";
                MessageBox.Show(this, message, "粘贴 Excel", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            TableModel incoming = parsed.Table;
            TableModel current = _canvas.Model;

            if (current != null && HasAnyContent(current))
            {
                string question = string.Format(
                    "用剪贴板的 {0} 行 × {1} 列替换当前表格的内容吗？\r\n（表格样式与位置会保留）",
                    incoming.RowCount,
                    incoming.ColumnCount);

                if (MessageBox.Show(this, question, "粘贴 Excel",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                {
                    return;
                }
            }

            if (current != null)
            {
                // 样式、标识、位置沿用当前表格，只换内容与行列结构。
                incoming.TableId = current.TableId;
                incoming.Name = current.Name;
                incoming.OriginX = current.OriginX;
                incoming.OriginY = current.OriginY;
                if (current.Style != null)
                {
                    incoming.Style = current.Style.Clone();
                }
            }

            incoming.EnsureConsistent();
            // 快照要在替换之前压栈，撤销时才能回到替换前的表。
            _canvas.PushUndoSnapshot();
            _canvas.Model = incoming;
            RefreshInfo();

            string source = string.IsNullOrEmpty(parsed.Source) ? "剪贴板" : parsed.Source;
            string info = string.Format("已从{0}粘贴：{1} 行 × {2} 列",
                source, incoming.RowCount, incoming.ColumnCount);
            if (incoming.Merges.Count > 0)
            {
                info += "，合并 " + incoming.Merges.Count + " 处";
            }
            else if (string.Equals(source, "HTML", StringComparison.OrdinalIgnoreCase))
            {
                // HTML 解析成功却没有合并，说明源表格本来就没合并，
                // 或者 HTML 里没写 rowspan/colspan —— 这两者都不是"纯文本来源"。
                info += "（HTML 来源，未发现合并信息）";
            }
            else
            {
                info += "（纯文本来源，没有合并信息）";
            }

            DiagnosticLogger.Info(info);
        }

        private static bool HasAnyContent(TableModel model)
        {
            for (int r = 0; r < model.RowCount; r++)
            {
                TableRow row = model.Rows[r];
                if (row == null || row.Cells == null)
                {
                    continue;
                }

                for (int c = 0; c < row.Cells.Count; c++)
                {
                    CellModel cell = row.Cells[c];
                    if (cell != null && !cell.IsEmpty)
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        private void OnNewTable(object sender, EventArgs e)
        {
            int rowCount;
            int columnCount;
            if (!AskNewSize(out rowCount, out columnCount))
            {
                return;
            }

            TableModel model = TableModel.CreateEmpty(rowCount, columnCount);
            TableModel current = _canvas.Model;
            if (current != null)
            {
                model.TableId = current.TableId;
                model.Name = current.Name;
                model.OriginX = current.OriginX;
                model.OriginY = current.OriginY;
                if (current.Style != null)
                {
                    model.Style = current.Style.Clone();
                }
            }

            _canvas.Model = model;
            // 整张表换掉了，旧的历史快照已经对不上，直接清空。
            _canvas.ClearHistory();
            RefreshInfo();
        }

        private bool AskNewSize(out int rowCount, out int columnCount)
        {
            rowCount = 0;
            columnCount = 0;

            using (Form dialog = new Form())
            {
                dialog.Text = "新建表格";
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.StartPosition = FormStartPosition.CenterParent;
                dialog.MinimizeBox = false;
                dialog.MaximizeBox = false;
                dialog.ShowInTaskbar = false;
                dialog.ClientSize = new Size(268, 150);
                dialog.Font = Font;

                Label rowLabel = new Label();
                rowLabel.Text = "行数：";
                rowLabel.SetBounds(18, 18, 60, 22);

                NumericUpDown rowBox = new NumericUpDown();
                rowBox.Minimum = 1;
                rowBox.Maximum = 200;
                rowBox.Value = 3;
                rowBox.SetBounds(86, 15, 80, 24);

                Label columnLabel = new Label();
                columnLabel.Text = "列数：";
                columnLabel.SetBounds(18, 52, 60, 22);

                NumericUpDown columnBox = new NumericUpDown();
                columnBox.Minimum = 1;
                columnBox.Maximum = 200;
                columnBox.Value = 4;
                columnBox.SetBounds(86, 49, 80, 24);

                Button ok = new Button();
                ok.Text = "确定";
                ok.DialogResult = DialogResult.OK;
                ok.SetBounds(96, 100, 74, 28);

                Button cancel = new Button();
                cancel.Text = "取消";
                cancel.DialogResult = DialogResult.Cancel;
                cancel.SetBounds(178, 100, 74, 28);

                dialog.Controls.AddRange(new Control[]
                {
                    rowLabel, rowBox, columnLabel, columnBox, ok, cancel
                });
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;

                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return false;
                }

                rowCount = (int)rowBox.Value;
                columnCount = (int)columnBox.Value;
                return true;
            }
        }

        #endregion

        #region 行列增删

        private void OnInsertRow(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null)
            {
                return;
            }

            CellRange range = _canvas.Selection;
            int index = _canvas.HasSelection ? range.Row1 : model.RowCount;
            double height = AverageRowHeight(model);

            // index 来自选区或表尾，必然合法，InsertRow 不会失败。
            _canvas.PushUndoSnapshot();
            model.InsertRow(index, height);

            _canvas.NotifyModelChanged();
            _canvas.SelectRange(index, range.Column1, index, range.Column2);
            // 插在末尾时新行通常在视野外，滚过去才知道插成功了。
            _canvas.EnsureCellVisible(index, range.Column1);
        }

        private void OnDeleteRow(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            CellRange range = _canvas.Selection;
            int removeCount = Math.Min(range.RowCount, model.RowCount - 1);
            if (removeCount <= 0)
            {
                MessageBox.Show(this, "表格至少要保留一行。", "删除行",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (removeCount < range.RowCount)
            {
                string question = string.Format(
                    "选中的 {0} 行里有 {1} 行无法删除（表格至少要保留一行），只删除前 {2} 行，继续吗？",
                    range.RowCount, range.RowCount - removeCount, removeCount);
                if (MessageBox.Show(this, question, "删除行",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                {
                    return;
                }
            }

            _canvas.PushUndoSnapshot();
            for (int i = 0; i < removeCount; i++)
            {
                model.RemoveRow(range.Row1);
            }

            _canvas.NotifyModelChanged();

            int row = Math.Min(range.Row1, model.RowCount - 1);
            _canvas.SelectRange(row, range.Column1, row, range.Column2);
        }

        private void OnInsertColumn(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null)
            {
                return;
            }

            CellRange range = _canvas.Selection;
            int index = _canvas.HasSelection ? range.Column1 : model.ColumnCount;
            double width = AverageColumnWidth(model);

            // index 来自选区或表尾，必然合法，InsertColumn 不会失败。
            _canvas.PushUndoSnapshot();
            model.InsertColumn(index, width);

            _canvas.NotifyModelChanged();
            _canvas.SelectRange(range.Row1, index, range.Row2, index);
            // 插在末尾时新列通常在视野外，滚过去才知道插成功了。
            _canvas.EnsureCellVisible(range.Row1, index);
        }

        private void OnDeleteColumn(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            CellRange range = _canvas.Selection;
            int removeCount = Math.Min(range.ColumnCount, model.ColumnCount - 1);
            if (removeCount <= 0)
            {
                MessageBox.Show(this, "表格至少要保留一列。", "删除列",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (removeCount < range.ColumnCount)
            {
                string question = string.Format(
                    "选中的 {0} 列里有 {1} 列无法删除（表格至少要保留一列），只删除前 {2} 列，继续吗？",
                    range.ColumnCount, range.ColumnCount - removeCount, removeCount);
                if (MessageBox.Show(this, question, "删除列",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                {
                    return;
                }
            }

            _canvas.PushUndoSnapshot();
            for (int i = 0; i < removeCount; i++)
            {
                model.RemoveColumn(range.Column1);
            }

            _canvas.NotifyModelChanged();

            int column = Math.Min(range.Column1, model.ColumnCount - 1);
            _canvas.SelectRange(range.Row1, column, range.Row2, column);
        }

        private static double AverageRowHeight(TableModel model)
        {
            if (model.RowHeights == null || model.RowHeights.Count == 0)
            {
                return TableModel.DefaultRowHeight;
            }

            double total = 0.0;
            for (int i = 0; i < model.RowHeights.Count; i++)
            {
                total += model.RowHeights[i];
            }

            return total / model.RowHeights.Count;
        }

        private static double AverageColumnWidth(TableModel model)
        {
            if (model.ColumnWidths == null || model.ColumnWidths.Count == 0)
            {
                return TableModel.DefaultColumnWidth;
            }

            double total = 0.0;
            for (int i = 0; i < model.ColumnWidths.Count; i++)
            {
                total += model.ColumnWidths[i];
            }

            return total / model.ColumnWidths.Count;
        }

        #endregion

        #region 合并与均分

        private void OnMerge(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            CellRange range = _canvas.Selection;
            if (range.IsSingleCell)
            {
                MessageBox.Show(this, "请先框选两个以上的格子再合并。", "合并单元格",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // 选区正好等于已有的一个合并区时，点"合并"其实是用户想拆分。
            MergeRegion existing = model.FindMerge(range.Row1, range.Column1);
            if (existing != null
                && existing.Row == range.Row1
                && existing.Column == range.Column1
                && existing.LastRow == range.Row2
                && existing.LastColumn == range.Column2)
            {
                OnUnmerge(sender, e);
                return;
            }

            if (HasContentOutsideOrigin(model, range))
            {
                string question = "合并后只有左上角格子的内容会保留，" +
                                  "其余格子的内容会被清除。继续吗？";
                if (MessageBox.Show(this, question, "合并单元格",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Warning,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                {
                    return;
                }
            }

            // Merge 内部会先做合法性检查，可能失败；先克隆一份，
            // 真合并成功了才压栈，失败就不占撤销步。
            TableModel before = model.Clone();
            if (model.Merge(range.Row1, range.Column1, range.Row2, range.Column2))
            {
                _canvas.PushSnapshot(before);
                _canvas.NotifyModelChanged();
                _canvas.SelectRange(range.Row1, range.Column1, range.Row2, range.Column2);
            }
        }

        private void OnUnmerge(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            CellRange range = _canvas.Selection;
            bool changed = false;

            // 从后往前删，避免下标失效。一般只会命中一个。
            for (int i = model.Merges.Count - 1; i >= 0; i--)
            {
                MergeRegion merge = model.Merges[i];
                if (merge.Row > range.Row2 || merge.LastRow < range.Row1)
                {
                    continue;
                }

                if (merge.Column > range.Column2 || merge.LastColumn < range.Column1)
                {
                    continue;
                }

                // 只在真正要拆第一处时才压快照，避免"点了但没变化"白占一步。
                if (!changed)
                {
                    _canvas.PushUndoSnapshot();
                }

                model.Merges.RemoveAt(i);
                changed = true;
            }

            if (changed)
            {
                _canvas.NotifyModelChanged();
            }
        }

        private static bool HasContentOutsideOrigin(TableModel model, CellRange range)
        {
            for (int r = range.Row1; r <= range.Row2; r++)
            {
                for (int c = range.Column1; c <= range.Column2; c++)
                {
                    if (r == range.Row1 && c == range.Column1)
                    {
                        continue;
                    }

                    CellModel cell = model.GetCell(r, c);
                    if (cell != null && !cell.IsEmpty)
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        private void OnDistributeColumns(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            CellRange range = _canvas.Selection;

            // 已经等宽时"均分"什么都不会变，压快照只会让 Ctrl+Z 白按一次。
            TableModel before = model.Clone();
            TableLayout.DistributeColumns(model, range.Column1, range.Column2);
            if (!_canvas.HasModelChangedSince(before))
            {
                return;
            }

            _canvas.PushSnapshot(before);
            _canvas.NotifyModelChanged();
            _canvas.SelectRange(range.Row1, range.Column1, range.Row2, range.Column2);
        }

        private void OnDistributeRows(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null || !_canvas.HasSelection)
            {
                return;
            }

            CellRange range = _canvas.Selection;

            TableModel before = model.Clone();
            TableLayout.DistributeRows(model, range.Row1, range.Row2);
            if (!_canvas.HasModelChangedSince(before))
            {
                return;
            }

            _canvas.PushSnapshot(before);
            _canvas.NotifyModelChanged();
            _canvas.SelectRange(range.Row1, range.Column1, range.Row2, range.Column2);
        }

        private void OnClearContent(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null)
            {
                return;
            }

            // 整表本来就一个字都没有时，弹确认再压一步空快照纯属浪费，
            // 用户按 Ctrl+Z 还会以为功能坏了。先探一遍。
            if (!HasAnyContent(model))
            {
                MessageBox.Show(this, "所有单元格本来就是空的。", "清空内容",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string question = "清除所有单元格的文字内容？行列结构与合并关系会保留。";
            if (MessageBox.Show(this, question, "清空内容",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                return;
            }

            _canvas.PushUndoSnapshot();
            for (int r = 0; r < model.RowCount; r++)
            {
                TableRow row = model.Rows[r];
                if (row == null || row.Cells == null)
                {
                    continue;
                }

                for (int c = 0; c < row.Cells.Count; c++)
                {
                    CellModel cell = row.Cells[c];
                    if (cell != null)
                    {
                        // 只清文字，保留字号/粗体等格式设置。
                        cell.Text = string.Empty;
                    }
                }
            }

            _canvas.NotifyModelChanged();
        }

        #endregion

        #region 模板

        private void OnTemplateMenuOpening(object sender, EventArgs e)
        {
            ToolStripDropDownButton button = sender as ToolStripDropDownButton;
            if (button == null)
            {
                return;
            }

            button.DropDownItems.Clear();

            ToolStripMenuItem saveItem = new ToolStripMenuItem("保存为模板…");
            saveItem.Click += OnSaveTemplate;
            button.DropDownItems.Add(saveItem);

            button.DropDownItems.Add(new ToolStripSeparator());

            List<string> names = TableStore.ListTemplates();
            if (names.Count == 0)
            {
                ToolStripMenuItem empty = new ToolStripMenuItem("（还没有模板）");
                empty.Enabled = false;
                button.DropDownItems.Add(empty);
            }
            else
            {
                for (int i = 0; i < names.Count; i++)
                {
                    ToolStripMenuItem item = new ToolStripMenuItem("载入：" + names[i]);
                    item.Tag = names[i];
                    item.Click += OnLoadTemplate;
                    button.DropDownItems.Add(item);
                }
            }

            button.DropDownItems.Add(new ToolStripSeparator());

            ToolStripMenuItem deleteItem = new ToolStripMenuItem("删除模板…");
            deleteItem.Enabled = names.Count > 0;
            deleteItem.Click += OnDeleteTemplate;
            button.DropDownItems.Add(deleteItem);
        }

        private void OnSaveTemplate(object sender, EventArgs e)
        {
            TableModel model = _canvas.Model;
            if (model == null)
            {
                return;
            }

            string name = AskTemplateName("保存为模板", model.Name);
            if (string.IsNullOrEmpty(name))
            {
                return;
            }

            // 模板里存的是当前表格，位置信息没有意义，归零以免载入时带到别处。
            TableModel snapshot = model.Clone();
            snapshot.OriginX = 0.0;
            snapshot.OriginY = 0.0;
            snapshot.Name = name;

            if (TableStore.SaveTemplate(name, snapshot))
            {
                model.Name = name;
                MessageBox.Show(this, "已保存模板：" + name, "保存模板",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                RefreshStatus();
            }
            else
            {
                MessageBox.Show(this, "模板保存失败，详见日志。", "保存模板",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void OnLoadTemplate(object sender, EventArgs e)
        {
            ToolStripMenuItem item = sender as ToolStripMenuItem;
            if (item == null)
            {
                return;
            }

            string name = item.Tag as string;
            TableModel loaded = TableStore.LoadTemplate(name);
            if (loaded == null)
            {
                MessageBox.Show(this, "模板读取失败：" + name, "载入模板",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            TableModel current = _canvas.Model;
            if (current != null)
            {
                loaded.TableId = current.TableId;
                loaded.OriginX = current.OriginX;
                loaded.OriginY = current.OriginY;
            }

            loaded.EnsureConsistent();
            // 载入模板也是整表替换，但用户可能只是想试试看，留一步撤销更友好。
            _canvas.PushUndoSnapshot();
            _canvas.Model = loaded;
            RefreshInfo();
        }

        private void OnDeleteTemplate(object sender, EventArgs e)
        {
            string name = AskTemplateToDelete();
            if (string.IsNullOrEmpty(name))
            {
                return;
            }

            if (TableStore.DeleteTemplate(name))
            {
                MessageBox.Show(this, "已删除模板：" + name, "删除模板",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show(this, "删除失败，详见日志。", "删除模板",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private string AskTemplateName(string title, string initial)
        {
            using (Form dialog = new Form())
            {
                dialog.Text = title;
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.StartPosition = FormStartPosition.CenterParent;
                dialog.MinimizeBox = false;
                dialog.MaximizeBox = false;
                dialog.ShowInTaskbar = false;
                dialog.ClientSize = new Size(330, 120);
                dialog.Font = Font;

                Label label = new Label();
                label.Text = "模板名称：";
                label.SetBounds(16, 16, 80, 22);

                TextBox box = new TextBox();
                box.SetBounds(100, 13, 210, 24);
                box.Text = initial ?? string.Empty;

                Button ok = new Button();
                ok.Text = "确定";
                ok.DialogResult = DialogResult.OK;
                ok.SetBounds(152, 62, 74, 28);

                Button cancel = new Button();
                cancel.Text = "取消";
                cancel.DialogResult = DialogResult.Cancel;
                cancel.SetBounds(236, 62, 74, 28);

                dialog.Controls.AddRange(new Control[] { label, box, ok, cancel });
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;

                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return null;
                }

                string name = (box.Text ?? string.Empty).Trim();
                return name.Length == 0 ? null : name;
            }
        }

        private string AskTemplateToDelete()
        {
            List<string> names = TableStore.ListTemplates();
            if (names.Count == 0)
            {
                return null;
            }

            using (Form dialog = new Form())
            {
                dialog.Text = "删除模板";
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.StartPosition = FormStartPosition.CenterParent;
                dialog.MinimizeBox = false;
                dialog.MaximizeBox = false;
                dialog.ShowInTaskbar = false;
                dialog.ClientSize = new Size(330, 300);
                dialog.Font = Font;

                ListBox list = new ListBox();
                list.SetBounds(14, 12, 302, 216);
                for (int i = 0; i < names.Count; i++)
                {
                    list.Items.Add(names[i]);
                }

                if (list.Items.Count > 0)
                {
                    list.SelectedIndex = 0;
                }

                Button ok = new Button();
                ok.Text = "删除";
                ok.DialogResult = DialogResult.OK;
                ok.SetBounds(152, 244, 74, 28);

                Button cancel = new Button();
                cancel.Text = "取消";
                cancel.DialogResult = DialogResult.Cancel;
                cancel.SetBounds(236, 244, 74, 28);

                dialog.Controls.AddRange(new Control[] { list, ok, cancel });
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;

                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return null;
                }

                return list.SelectedItem as string;
            }
        }

        #endregion

        #region 确定

        private void OnConfirm(object sender, EventArgs e)
        {
            // 兜底：AcceptButton 被 Enter 触发时不一定先让编辑框失焦。
            _canvas.CommitPendingEdit();

            TableModel model = _canvas.Model;
            if (model == null)
            {
                ResultModel = null;
                DialogResult = DialogResult.Cancel;
                return;
            }

            model.EnsureConsistent();
            ResultModel = model.Clone();
        }

        #endregion
    }
}
