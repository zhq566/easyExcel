using System;
using System.Collections.Generic;
using System.Text;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel;
using Eplan.EplApi.DataModel.Graphics;
using Eplan.EplApi.HEServices;
using EasyExcelTool.Services;

namespace EasyExcelTool.Probe
{
    /// <summary>
    /// 共用的工程/页定位与异常隔离工具。
    /// <para>
    /// 定位逻辑来自原插件里已经跑通的代码：优先 <see cref="SelectionSet.CurrentlyEdited"/>，
    /// 退化到 <see cref="SelectionSet.OpenedPages"/> 的第一页；两条退路在 EPLAN 2.9.4 上实测可用。
    /// </para>
    /// </summary>
    internal static class ProbeContext
    {
        /// <summary>本次探针运行中失败的项目数，Execute 结束时用于判定整体结果。</summary>
        public static int FailureCount;

        public static Project GetCurrentProject()
        {
            try
            {
                return new SelectionSet().GetCurrentProject(true);
            }
            catch
            {
                return null;
            }
        }

        public static Page GetCurrentPage(Project project)
        {
            try
            {
                SelectionSet selectionSet = new SelectionSet();

                Page edited = selectionSet.CurrentlyEdited as Page;
                if (edited != null)
                {
                    return edited;
                }

                Page[] opened = selectionSet.OpenedPages;
                if (opened == null || opened.Length == 0)
                {
                    return null;
                }

                foreach (Page candidate in opened)
                {
                    if (candidate == null)
                    {
                        continue;
                    }

                    try
                    {
                        if (project == null || candidate.Project == project)
                        {
                            return candidate;
                        }
                    }
                    catch
                    {
                        // 页已关闭时访问 Project 属性会抛异常，跳过即可
                    }
                }

                return opened[0];
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 每一项验证都独立 try/catch：探针的价值在于一次运行拿到全部结论，
        /// 任何单项失败都不能中断后续项。
        /// </summary>
        public static bool Run(string title, System.Action body)
        {
            try
            {
                body();
                DiagnosticLogger.Info("[PASS] " + title);
                return true;
            }
            catch (Exception ex)
            {
                FailureCount++;
                DiagnosticLogger.Error("[FAIL] " + title, ex);
                return false;
            }
        }
    }

    /// <summary>
    /// 只描述一格的合并信息，探针里用来验证“合并单元格能正确画出来”。
    /// 正式的合并模型在第 3 步的 Models 里实现。
    /// </summary>
    internal sealed class ProbeMerge
    {
        public int Row;
        public int Column;
        public int RowSpan = 1;
        public int ColumnSpan = 1;

        public bool Covers(int row, int column)
        {
            return row >= Row && row < Row + RowSpan
                && column >= Column && column < Column + ColumnSpan;
        }
    }

    /// <summary>
    /// API 原型验证动作（第 2 步）。
    /// <para>
    /// 在页面上画一个 3×3、带一个 2 列合并的表格，逐项验证并写日志：
    /// Line 创建与线宽、Text 创建与中文内容、Justification 对齐、FontInfo 字体、
    /// Group 成组与成员读回、自定义图层隐藏、Text 内容长度上限、UndoStep 事务。
    /// </para>
    /// <para>
    /// 菜单：工具 → 表格 API 探针（写入测试表）。
    /// 验证结果看 %APPDATA%\easyExcel\logs\easyExcel.log。
    /// </para>
    /// </summary>
    public class ApiProbeAction : IEplAction
    {
        public const string ActionName = "Action_EasyExcelApiProbe";

        /// <summary>探针专用图层名。正式实现用 TableStyle.LayerName 或页面当前图层。</summary>
        internal const string ProbeLayerName = "EASYEXCEL_PROBE";

        /// <summary>探针表格相对页原点的放置点（mm）。</summary>
        private static readonly PointD ProbeOrigin = new PointD(30.0, 200.0);

        private static readonly double[] ColumnWidths = { 30.0, 40.0, 30.0 };
        private static readonly double[] RowHeights = { 8.0, 8.0, 8.0 };

        /// <summary>顶部第一行、第 0~1 列合并成一格。</summary>
        private static readonly ProbeMerge[] Merges =
        {
            new ProbeMerge { Row = 0, Column = 0, RowSpan = 1, ColumnSpan = 2 }
        };

        public bool OnRegister(ref string Name, ref int Ordinal)
        {
            Name = ActionName;
            Ordinal = 90;
            return true;
        }

        public void GetActionProperties(ref ActionProperties actionProperties)
        {
            // EPLAN 2.9.4 的 ActionProperties 没有可写的描述字段，保持默认实现。
        }

        public bool Execute(ActionCallingContext ctx)
        {
            ProbeContext.FailureCount = 0;

            DiagnosticLogger.Section("表格 API 探针开始");
            DiagnosticLogger.Info("日志文件：" + (DiagnosticLogger.LogPath ?? "(不可写)"));

            try
            {
                Project project = ProbeContext.GetCurrentProject();
                if (project == null)
                {
                    DiagnosticLogger.Warn("未取得当前工程");
                    return false;
                }

                Page page = ProbeContext.GetCurrentPage(project);
                if (page == null)
                {
                    DiagnosticLogger.Warn("未取得当前页");
                    return false;
                }

                DiagnosticLogger.Info("目标页：" + SafePageName(page));

                Group probeGroup = BuildTable(page);
                ReportPageContent(page);

                // 必须在统计之后立刻清理：探针对象（尤其 20000 字符的长文本）
                // 留在页上会让 GED 每次重绘都处理它们，实测导致 EPLAN 卡顿。
                CleanupProbe(page, probeGroup);

                DiagnosticLogger.Info(string.Format(
                    "表格 API 探针结束，失败项 {0} 个，完整结论见日志", ProbeContext.FailureCount));
                return ProbeContext.FailureCount == 0;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("表格 API 探针未处理异常", ex);
                return false;
            }
        }

        #region 绘制

        /// <summary>
        /// 画出探针表格并逐项验证。返回成组后的 <see cref="Group"/>（失败时为 null），
        /// 供 <see cref="CleanupProbe"/> 整体删除。
        /// </summary>
        private static Group BuildTable(Page page)
        {
            // xEdge：纵向网格线的 X 坐标；yEdge：横向网格线的 Y 坐标。
            // EPLAN 的 Y 轴向上，所以第 0 行位于最大 Y 处，往下递减。
            double[] xEdge = new double[ColumnWidths.Length + 1];
            xEdge[0] = ProbeOrigin.X;
            for (int i = 0; i < ColumnWidths.Length; i++)
            {
                xEdge[i + 1] = xEdge[i] + ColumnWidths[i];
            }

            double totalHeight = 0.0;
            foreach (double h in RowHeights)
            {
                totalHeight += h;
            }

            double[] yEdge = new double[RowHeights.Length + 1];
            yEdge[0] = ProbeOrigin.Y + totalHeight;
            for (int r = 0; r < RowHeights.Length; r++)
            {
                yEdge[r + 1] = yEdge[r] - RowHeights[r];
            }

            DiagnosticLogger.Info(string.Format(
                "探针表格范围：X {0:0.##}~{1:0.##}，Y {2:0.##}~{3:0.##} mm",
                xEdge[0], xEdge[xEdge.Length - 1], yEdge[yEdge.Length - 1], yEdge[0]));

            List<Placement> created = new List<Placement>();
            Group probeGroup = null;

            // LockingStep 必须包住整个写入过程：未锁定工程时创建图形对象会抛异常，
            // 而且逐对象解锁会导致多次重绘和多次撤销步。
            using (LockingStep locking = new LockingStep())
            {
                GraphicalLayer probeLayer = EnsureProbeLayer(page);

                ProbeContext.Run("Line.Create(Page, PointD, PointD) + Width", () =>
                {
                    List<Line> lines = CreateGridLines(page, xEdge, yEdge, probeLayer);
                    DiagnosticLogger.Info("  实际创建线段：" + lines.Count + " 条");
                    created.AddRange(lines);
                });

                ProbeContext.Run("Text.Create(Page, String, Height) + 中文内容", () =>
                {
                    List<Text> texts = CreateCellTexts(page, xEdge, yEdge, probeLayer);
                    DiagnosticLogger.Info("  实际创建文字：" + texts.Count + " 个");
                    created.AddRange(texts);
                });

                ProbeContext.Run("Text.Justification / Font", () =>
                {
                    VerifyTextFormatting(page, xEdge, yEdge, probeLayer, created);
                });

                ProbeContext.Run("Group.Create + SubPlacements 读回", () =>
                {
                    probeGroup = VerifyGroup(page, created);
                });

                ProbeContext.Run("自定义图层 isVisible=false", () =>
                {
                    VerifyLayer(probeLayer);
                });

                ProbeContext.Run("Text 内容长度上限", () =>
                {
                    VerifyTextLengthLimit(page, created);
                });
            }

            // UndoStep 单独验证：LockingStep 可能已经隐式开了撤销步，
            // 这里再开一个可能冲突，所以只记录结果，不影响上面的结论。
            ProbeContext.Run("UndoManager + UndoStep", () => VerifyUndoStep(page));

            return probeGroup;
        }

        /// <summary>
        /// 取得（必要时创建）探针专用的图形图层。
        /// 这里验证「新建图层并设为不可见」这个 API 能力本身是否可用
        /// （结论：可以建、可以设，但 2.9.4 上对已生成图元常不生效，正式实现已不再依赖它）。
        /// </summary>
        private static GraphicalLayer EnsureProbeLayer(Page page)
        {
            GraphicalLayer existing = null;
            try
            {
                GraphicalLayerTable table = page.Project.LayerTable;

                // 索引器 Layer[string] 在 C# 里的写法就是 table["名称"]；
                // 写成 table.Layer["名称"] 编译不过（索引器是实例成员，不是返回属性）。
                if (table != null)
                {
                    existing = table[ProbeLayerName];
                }
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("读取图层表失败：" + ex.Message);
            }

            if (existing != null)
            {
                DiagnosticLogger.Info("图层已存在：" + ProbeLayerName + "，Id=" + existing.Id);
                return existing;
            }

            try
            {
                MultiLangString description = new MultiLangString();
                description.SetAsString("easyExcel 探针图层");
                GraphicalLayer created = page.Project.LayerTable.AddLayer(ProbeLayerName, description);
                DiagnosticLogger.Info("已创建图层：" + ProbeLayerName + "，Id=" + created.Id);
                return created;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("创建图层失败，线段将放在默认图层上：" + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 画网格线。合并区域内部的竖线要断开，这是“合并单元格”能正确呈现的关键；
        /// 探针里先验证这套分段逻辑在 EPLAN 里画出来是否正常。
        /// </summary>
        private static List<Line> CreateGridLines(
            Page page, double[] xEdge, double[] yEdge, GraphicalLayer layer)
        {
            List<Line> result = new List<Line>();

            // 横向线：每一行边界都是整条
            for (int j = 0; j < yEdge.Length; j++)
            {
                result.Add(CreateLine(page, layer,
                    new PointD(xEdge[0], yEdge[j]),
                    new PointD(xEdge[xEdge.Length - 1], yEdge[j])));
            }

            // 纵向线：按行分段，跳过被合并跨过的段
            for (int i = 0; i < xEdge.Length; i++)
            {
                for (int r = 0; r < RowHeights.Length; r++)
                {
                    if (IsVerticalEdgeHidden(r, i))
                    {
                        continue;
                    }

                    result.Add(CreateLine(page, layer,
                        new PointD(xEdge[i], yEdge[r]),
                        new PointD(xEdge[i], yEdge[r + 1])));
                }
            }

            return result;
        }

        /// <summary>
        /// 第 r 行的第 i 条竖线是否应该被合并吃掉。
        /// 只有“内部”竖线（i 在 1..列数-1）才可能被合并隐藏，左右外框永远保留。
        /// </summary>
        private static bool IsVerticalEdgeHidden(int row, int verticalEdgeIndex)
        {
            if (verticalEdgeIndex <= 0 || verticalEdgeIndex >= ColumnWidths.Length)
            {
                return false;
            }

            foreach (ProbeMerge merge in Merges)
            {
                // 竖线 i 是“第 i-1 列与第 i 列之间”的分界；
                // 若合并区域跨越了这个分界，且当前行在合并行范围内，则该段竖线隐藏。
                if (merge.Covers(row, verticalEdgeIndex - 1)
                    && merge.Covers(row, verticalEdgeIndex))
                {
                    return true;
                }
            }

            return false;
        }

        private static Line CreateLine(Page page, GraphicalLayer layer, PointD start, PointD end)
        {
            Line line = new Line();
            line.Create(page, start, end);
            line.Width = 0.25;

            // Pen 是独立对象，单独 new 再赋给 Line 是 EPLAN 的常规用法。
            Pen pen = new Pen();
            pen.Width = 0.25;
            line.Pen = pen;

            if (layer != null)
            {
                line.Layer = layer;
            }

            return line;
        }

        /// <summary>
        /// 每个格子写一个居中的文字标签；合并格写 MERGED，并占满整个合并区域。
        /// </summary>
        private static List<Text> CreateCellTexts(
            Page page, double[] xEdge, double[] yEdge, GraphicalLayer layer)
        {
            List<Text> result = new List<Text>();

            for (int r = 0; r < RowHeights.Length; r++)
            {
                for (int c = 0; c < ColumnWidths.Length; c++)
                {
                    ProbeMerge merge = FindMergeOrigin(r, c);
                    if (merge == null && IsInsideAnyMerge(r, c))
                    {
                        // 属于某个合并区域的非起始格，跳过
                        continue;
                    }

                    int rowSpan = merge == null ? 1 : merge.RowSpan;
                    int colSpan = merge == null ? 1 : merge.ColumnSpan;

                    double left = xEdge[c];
                    double right = xEdge[c + colSpan];
                    double top = yEdge[r];
                    double bottom = yEdge[r + rowSpan];

                    string label = merge == null
                        ? string.Format("R{0}C{1}", r + 1, c + 1)
                        : "MERGED";

                    result.Add(CreateCellText(page, layer, left, top, right, bottom, label));
                }
            }

            return result;
        }

        private static Text CreateCellText(
            Page page, GraphicalLayer layer,
            double left, double top, double right, double bottom, string label)
        {
            Text text = new Text();
            text.Create(page, label, 3.0);

            // MiddleCenter：锚点位于文字外框中心，Location 取单元格中心即可实现居中。
            text.Justification = TextBase.JustificationType.MiddleCenter;
            text.Location = new PointD((left + right) / 2.0, (top + bottom) / 2.0);
            text.Font = CreateFont(false, false);

            if (layer != null)
            {
                text.Layer = layer;
            }

            return text;
        }

        /// <summary>
        /// 构造字体信息。
        /// <para>
        /// 关键结论（反射 dump 证实）：TextBase+FontInfo 的 Bold/Index/Italic/Name/Strikeout/Underline
        /// 全部只有 getter，没有任何 setter，所以 font.Name = "Arial" 这类写法编译不过。
        /// 唯一可写入口是构造函数：
        /// （a）无参 .ctor()；（b）带参 .ctor(Int32, Boolean, Boolean, Boolean, Boolean)。
        /// 探针按 EPLAN 惯例假设参数顺序为 (index, bold, italic, underline, strikeout)，
        /// 并在 VerifyTextFormatting 里读回校验；若假设不成立，日志会给出告警但不判失败。
        /// 同时也说明：字体“名称”无法直接写入，只能通过 index 引用工程字体表，
        /// 正式实现需要改为“按字体表索引选字体”，或统一沿用默认字体。
        /// </para>
        /// </summary>
        private static TextBase.FontInfo CreateFont(bool bold, bool italic)
        {
            return new TextBase.FontInfo(1, bold, italic, false, false);
        }

        private static ProbeMerge FindMergeOrigin(int row, int column)
        {
            foreach (ProbeMerge merge in Merges)
            {
                if (merge.Row == row && merge.Column == column)
                {
                    return merge;
                }
            }

            return null;
        }

        private static bool IsInsideAnyMerge(int row, int column)
        {
            foreach (ProbeMerge merge in Merges)
            {
                if (merge.Covers(row, column))
                {
                    return true;
                }
            }

            return false;
        }

        #endregion

        #region 验证

        private static void VerifyTextFormatting(
            Page page, double[] xEdge, double[] yEdge, GraphicalLayer layer, List<Placement> created)
        {
            // 用右上角那格（未合并）做格式验证，避免与合并逻辑耦合。
            double left = xEdge[2];
            double right = xEdge[3];
            double top = yEdge[0];
            double bottom = yEdge[1];

            Text text = new Text();
            text.Create(page, "格式验证 ABC 123", 3.5);
            text.Justification = TextBase.JustificationType.MiddleCenter;
            text.Location = new PointD((left + right) / 2.0, (top + bottom) / 2.0);
            text.Height = 3.5;
            text.Font = CreateFont(true, false);

            // TextColorId 是 Int16，顺带验证文字颜色可写（0 表示沿用图层/默认）。
            text.TextColorId = 0;

            DiagnosticLogger.Info(
                "  创建时请求：Justification=MiddleCenter，Height=3.5，font(1,bold=true)");

            TextBase.FontInfo readFont = text.Font;
            DiagnosticLogger.Info(string.Format(
                "  读回：Justification={0}，Height={1:0.###}，Font.Name={2}，Font.Index={3}，Bold={4}，Italic={5}，TextColorId={6}",
                text.Justification,
                text.Height,
                readFont == null ? "(null)" : (readFont.Name ?? "(null)"),
                readFont == null ? -1 : readFont.Index,
                readFont != null && readFont.Bold,
                readFont != null && readFont.Italic,
                text.TextColorId));

            if (text.Justification != TextBase.JustificationType.MiddleCenter)
            {
                throw new InvalidOperationException(
                    "Justification 读回不一致：" + text.Justification);
            }

            if (readFont == null)
            {
                throw new InvalidOperationException("Font 读回为 null，说明 set_Font 未生效");
            }

            if (!readFont.Bold)
            {
                // 不判失败：构造函数参数顺序尚未确认，先把事实记录下来供下一步定论。
                DiagnosticLogger.Warn(
                    "  Bold 读回为 false：FontInfo 构造参数顺序可能不是 (index,bold,italic,underline,strikeout)");
            }

            if (string.IsNullOrEmpty(readFont.Name))
            {
                DiagnosticLogger.Warn(
                    "  Font.Name 读回为空：字体名不能通过 FontInfo 写入，正式实现需改用字体表索引");
            }

            created.Add(text);
        }

        private static Group VerifyGroup(Page page, List<Placement> created)
        {
            if (created.Count == 0)
            {
                throw new InvalidOperationException("没有可成组的对象");
            }

            Group group = new Group();
            group.Create(created.ToArray());

            Placement[] members = group.SubPlacements;
            DiagnosticLogger.Info("  Group 成员数：" + (members == null ? 0 : members.Length));

            if (members == null || members.Length != created.Count)
            {
                throw new InvalidOperationException(string.Format(
                    "成员数不一致：期望 {0}，实际 {1}",
                    created.Count, members == null ? 0 : members.Length));
            }

            PointD[] box = group.GetBoundingBox();
            if (box != null && box.Length >= 2)
            {
                DiagnosticLogger.Info(string.Format(
                    "  Group 包围盒：({0:0.##}, {1:0.##}) ~ ({2:0.##}, {3:0.##})",
                    box[0].X, box[0].Y, box[1].X, box[1].Y));
            }
            else
            {
                DiagnosticLogger.Warn("  GetBoundingBox 返回空");
            }

            DiagnosticLogger.Info("  IsGroupValid=" + group.IsGroupValid()
                + "，IsEditable=" + group.IsEditable());

            int textCount = 0;
            int lineCount = 0;
            foreach (Placement member in members)
            {
                if (member is Text)
                {
                    textCount++;
                }
                else if (member is Line)
                {
                    lineCount++;
                }
            }

            DiagnosticLogger.Info(string.Format("  成员构成：Line {0}，Text {1}", lineCount, textCount));

            // 关键验证：成组后逐个成员仍能读回自身内容 —— 第 4 点“识别已插入表格”依赖这一点。
            int printed = 0;
            foreach (Placement member in members)
            {
                Text memberText = member as Text;
                if (memberText == null)
                {
                    continue;
                }

                // 关键：不能用 GetAsString()。它返回的是 EPLAN 内部多语言序列化格式
                // （实测形如 "??_??@MERGED;"，其中问号是当前语言标记的显示形态），
                // 直接拿来比较/反序列化都会失败。必须用 GetString(语言) 取纯文本。
                string contents = ReadText(memberText);
                DiagnosticLogger.Info("  成组后读回文字：" + (contents ?? "(null)"));

                if (++printed >= 3)
                {
                    break;
                }
            }

            return group;
        }

        private static void VerifyLayer(GraphicalLayer layer)
        {
            if (layer == null)
            {
                throw new InvalidOperationException("图层未创建，无法验证");
            }

            layer.isVisible = false;
            layer.isPrinted = false;
            bool stored = layer.Store();

            DiagnosticLogger.Info(string.Format(
                "  图层 {0}：isVisible={1}，isPrinted={2}，isCustom={3}，Store={4}，isLocked={5}",
                layer.Name, layer.isVisible, layer.isPrinted, layer.isCustom, stored, layer.isLocked));

            if (layer.isVisible)
            {
                throw new InvalidOperationException("isVisible=false 未生效");
            }
        }

        /// <summary>
        /// Text 内容长度上限探针。这里测 100/1000/5000/20000 四档，
        /// 用于确认长文本读写是否无损（元数据方案虽已废弃，该能力结论仍有参考价值）。
        /// </summary>
        private static void VerifyTextLengthLimit(Page page, List<Placement> created)
        {
            int[] lengths = { 100, 1000, 5000, 20000 };
            double y = ProbeOrigin.Y - 12.0;

            foreach (int length in lengths)
            {
                StringBuilder builder = new StringBuilder(length);
                const string unit = "EASYEXCEL0123456789";
                while (builder.Length < length)
                {
                    builder.Append(unit);
                }

                string payload = builder.ToString(0, length);

                try
                {
                    Text text = new Text();
                    text.Create(page, payload, 2.0);
                    text.Justification = TextBase.JustificationType.BottomLeft;
                    text.Location = new PointD(ProbeOrigin.X, y);

                    // 必须登记，否则 20000 字符的测试对象会永远留在页上拖慢 GED。
                    created.Add(text);

                    string readBack = ReadText(text);
                    int readLength = readBack == null ? -1 : readBack.Length;

                    DiagnosticLogger.Info(string.Format(
                        "  长度 {0}：写入成功，读回 {1} 字符，一致={2}",
                        length, readLength, readLength == length));
                }
                catch (Exception ex)
                {
                    DiagnosticLogger.Warn(string.Format(
                        "  长度 {0}：写入失败 -> {1}", length, ex.Message));
                }

                y -= 6.0;
            }
        }

        private static void VerifyUndoStep(Page page)
        {
            UndoManager undoManager = null;
            try
            {
                undoManager = new UndoManager();
                using (UndoStep undoStep = undoManager.CreateUndoStep())
                {
                    undoStep.SetUndoDescription("easyExcel 探针");

                    Text text = new Text();
                    text.Create(page, "UNDO-PROBE", 2.5);
                    text.Location = new PointD(ProbeOrigin.X, ProbeOrigin.Y - 40.0);

                    undoStep.CloseUndo();
                    DiagnosticLogger.Info("  UndoStep 创建并提交成功，描述已设置");
                }
            }
            finally
            {
                if (undoManager != null)
                {
                    undoManager.Dispose();
                }
            }
        }

        /// <summary>
        /// 写完以后从页上反查：确认所有新建对象都真实落到页里，
        /// 并且能按类型统计出来 —— 这是第 4 点“识别已插入表格”的数据来源。
        /// </summary>
        private static void ReportPageContent(Page page)
        {
            ProbeContext.Run("Page.AllGraphicalPlacements 反查", () =>
            {
                GraphicalPlacement[] all = page.AllGraphicalPlacements;
                int lines = 0;
                int texts = 0;
                int groups = 0;

                if (all != null)
                {
                    foreach (GraphicalPlacement placement in all)
                    {
                        // Group 的基类是 Placement 而不是 GraphicalPlacement，
                        // 所以成组对象不会出现在 AllGraphicalPlacements 里。
                        if (placement is Line)
                        {
                            lines++;
                        }
                        else if (placement is Text)
                        {
                            texts++;
                        }
                    }
                }

                // 组要从第一层对象里数，AllFirstLevelPlacements 才会包含 Group。
                Placement[] firstLevel = page.AllFirstLevelPlacements;
                if (firstLevel != null)
                {
                    foreach (Placement placement in firstLevel)
                    {
                        if (placement is Group)
                        {
                            groups++;
                        }
                    }
                }

                DiagnosticLogger.Info(string.Format(
                    "  页内图形：Line {0}，Text {1}，Group {2}", lines, texts, groups));
            });
        }

        /// <summary>
        /// 读取 Text 的纯文本内容。
        /// <para>
        /// 坑：<c>MultiLangString.GetAsString()</c> 返回的是 EPLAN 内部多语言序列化形式，
        /// 实测为 "??_??@MERGED;" 这种带语言标记的样子（问号是当前语言标记渲染结果），
        /// 既不能用于显示也不能用于相等比较。正确做法是用 <c>GetString(Language)</c>：
        /// 先试中文，取不到再退回界面语言，最后才降级到 GetAsString()。
        /// </para>
        /// <para>
        /// 正式实现写元数据时同理：写入用 SetAsString（它会按当前语言填充），
        /// 读取必须用 GetString，且要容忍语言标记变化。
        /// </para>
        /// </summary>
        internal static string ReadText(TextBase text)
        {
            if (text == null)
            {
                return null;
            }

            MultiLangString contents = text.Contents;
            if (contents == null)
            {
                return null;
            }

            // EPLAN 2.9.4 的枚举实际类型是 ISOCode.Language（反射确认），
            // 老文档里写作 Language，两者是同一个类型。
            ISOCode.Language[] preferred =
            {
                ISOCode.Language.L_zh_CN,
                ISOCode.Language.L___,
                ISOCode.Language.L_en_US
            };

            foreach (ISOCode.Language language in preferred)
            {
                try
                {
                    string value = contents.GetString(language);
                    if (!string.IsNullOrEmpty(value))
                    {
                        return value;
                    }
                }
                catch
                {
                    // 该语言没有内容时 GetString 可能抛异常，换下一个。
                }
            }

            // 兜底：内部串虽然带标记，但至少能看出是空还是非空。
            try
            {
                return contents.GetAsString();
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 删除探针画出来的全部对象。
        /// <para>
        /// 之前不做清理，导致每次执行都往页上堆一张表 + 一个 20000 字符的长文本，
        /// 用户在 GED 里缩放/平移时 EPLAN 明显卡顿。清理必须包在 LockingStep 里，
        /// 否则删除会抛异常，且会为每个对象生成一次撤销步。
        /// </para>
        /// </summary>
        private static void CleanupProbe(Page page, Group probeGroup)
        {
            ProbeContext.Run("清理探针对象", () =>
            {
                int removed = 0;

                using (LockingStep locking = new LockingStep())
                {
                    // 先删组：组内成员由 Remove 一并处理，避免重复删除引发异常。
                    if (probeGroup != null)
                    {
                        RemoveSafely(probeGroup);
                        removed++;
                    }

                    // 再兜底扫一遍页内残留：Length 测试文字、UNDO-PROBE、格式验证文字
                    // 这些对象不一定进了组，必须按“位置靠近探针原点”逐个清掉。
                    GraphicalPlacement[] all = page.AllGraphicalPlacements;
                    if (all != null)
                    {
                        foreach (GraphicalPlacement placement in all)
                        {
                            TextBase text = placement as TextBase;
                            if (text == null)
                            {
                                continue;
                            }

                            if (IsProbeText(text))
                            {
                                RemoveSafely(text);
                                removed++;
                            }
                        }
                    }
                }

                DiagnosticLogger.Info("  已清理探针对象：" + removed + " 个");
            });
        }

        /// <summary>
        /// 判断某个文字是否属于探针产物。按“位于探针表格/测试文字带内”判定，
        /// 不按内容判定 —— 内容判据在用户页面上可能误伤。
        /// </summary>
        private static bool IsProbeText(TextBase text)
        {
            try
            {
                // PointD 是值类型（base=System.ValueType），不能判 null。
                // 读取失败时会抛异常，由外层 catch 兜住并返回 false。
                PointD location = text.Location;
                if (double.IsNaN(location.X) || double.IsNaN(location.Y))
                {
                    return false;
                }

                // 探针表格 X 30~130、Y 200~224；长度测试在 Y 188~200；UNDO 探针在 Y 160。
                bool inTableBand = location.X >= ProbeOrigin.X - 5.0
                    && location.X <= ProbeOrigin.X + 110.0
                    && location.Y >= ProbeOrigin.Y - 45.0
                    && location.Y <= ProbeOrigin.Y + 30.0;

                return inTableBand;
            }
            catch
            {
                return false;
            }
        }

        private static void RemoveSafely(Placement placement)
        {
            try
            {
                placement.Remove();
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("  删除探针对象失败：" + ex.Message);
            }
        }

        private static string SafePageName(Page page)
        {
            try
            {
                return page.Name;
            }
            catch
            {
                return "(未知页)";
            }
        }

        #endregion
    }
}
