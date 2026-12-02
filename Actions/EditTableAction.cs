using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel;
using Eplan.EplApi.HEServices;
using EasyExcelTool.Forms;
using EasyExcelTool.Models;
using EasyExcelTool.Services;

namespace EasyExcelTool.Actions
{
    /// <summary>
    /// 编辑选中表格动作：<b>读选择集 → 反算成表格模型 → 打开编辑器 → 删原表 → 跟随鼠标重新放置</b>。
    /// <para>
    /// <b>为什么不走「导出临时宏再读回来」</b>：<c>.ema</c> 只是那批线和文字的打包格式，
    /// 信息量不比图上的图元多；而且 2.9.4 没有公开的宏读取 API。
    /// 难点在「把一堆线和文字认回网格」，这一步绕不开，所以直接读选中的图元，
    /// 少一次落盘、少一条撤销记录。反算细节见 <see cref="TableRecognizer"/>。
    /// </para>
    /// <para>
    /// <b>替换策略（用户选定）</b>：先删掉原表，再像「插入表格」那样让新表跟着鼠标走。
    /// 这样做的好处是位置由用户重新点选，想微调也不必二次挪动；
    /// 代价是删除发生在放置之前 —— 放置时按 Esc 取消，旧表不会自己回来。
    /// 因此：
    /// </para>
    /// <list type="bullet">
    /// <item>删除前弹一次确认，把 Esc 的后果讲清楚，用户不点确认就什么都不动；</item>
    /// <item>删除单独占一个撤销步，误按 Esc 后一次 Ctrl+Z 就能把原表撤回来；</item>
    /// <item>窗口宏那条路完全起不来时，退回 <see cref="TableBuilder"/> 直接画在原来的左上角，
    /// 保证"删了却没东西画上去"这种最坏情况不会发生。</item>
    /// </list>
    /// <para>
    /// <b>只删识别过的图元</b>：<see cref="TableRecognitionResult.TablePlacements"/> 里只有
    /// 参与构成这张表的横线、竖线和文字，选择集里顺手带上的符号、导线一概不碰。
    /// </para>
    /// </summary>
    public class EditTableAction : IEplAction
    {
        /// <summary>动作名，必须与菜单项绑定的名称完全一致。</summary>
        public const string ActionName = "Action_EasyExcelEditTable";

        public bool OnRegister(ref string Name, ref int Ordinal)
        {
            Name = ActionName;
            Ordinal = 21;

            // 记一笔"动作被登记了"。菜单项是单独注册的（见 AddIn.RegisterMenu），
            // 菜单挂上去了不等于动作登记成功；菜单显示成灰色正是这个区别：
            // EPLAN 找不到菜单绑定的动作时，项还在，但点不动。
            // 所以这里必须留下痕迹，出问题时能一眼分辨"动作没登记"还是"选择集不对"。
            DiagnosticLogger.Info("动作已登记：" + ActionName + "（Ordinal " + Ordinal + "）");
            return true;
        }

        public void GetActionProperties(ref ActionProperties actionProperties)
        {
            // EPLAN 2.9.4 的 ActionProperties 没有描述字段，菜单文本由 Menu.AddMenuItem 决定。
        }

        public bool Execute(ActionCallingContext ctx)
        {
            DiagnosticLogger.Section("编辑表格：Execute 开始");

            try
            {
                Project project = GetCurrentProject();
                if (project == null)
                {
                    ShowWarning("请先打开一个 EPLAN 工程后再执行本功能。");
                    return false;
                }

                Page page = GetCurrentPage(project);
                if (page == null)
                {
                    ShowWarning("未找到已打开的图纸页，请先在图形编辑器中打开一页原理图。");
                    return false;
                }

                DiagnosticLogger.Info("目标页：" + SafePageName(page));

                // 1) 选择集必须在弹窗之前读完：编辑窗体是模态的，
                //    对话框打开后选择集可能已经被清掉。
                Placement[] selection = ReadSelectionPlacements();
                if (selection.Length == 0)
                {
                    ShowWarning("请先在图纸上框选要编辑的整张表格（连同线和文字一起选中）。");
                    return false;
                }

                DiagnosticLogger.Info("选中 " + selection.Length + " 个图元，开始识别表格");

                // 2) 反算。失败一律给明确原因，绝不硬猜 ——
                //    猜错就意味着按错误的结构覆盖原图（原图这一刻已经被删了）。
                TableRecognitionResult recognition = TableRecognizer.Recognize(selection);
                if (recognition == null || !recognition.Success || recognition.Model == null)
                {
                    string reason = recognition == null
                        ? "识别表格失败（未返回结果）。"
                        : (recognition.Reason ?? "识别表格失败。");

                    DiagnosticLogger.Warn("编辑表格：识别失败 —— " + reason);
                    ShowWarning(reason + Environment.NewLine + Environment.NewLine
                        + "日志：" + (DiagnosticLogger.LogPath ?? "(不可写)"));
                    return false;
                }

                for (int i = 0; i < recognition.Warnings.Count; i++)
                {
                    DiagnosticLogger.Warn("识别提示：" + recognition.Warnings[i]);
                }

                DiagnosticLogger.Info(string.Format(
                    "识别完成：{0} 行 x {1} 列，线 {2} 条，文字 {3} 个",
                    recognition.Model.RowCount, recognition.Model.ColumnCount,
                    recognition.LineCount, recognition.TextCount));

                // 3) 记下原表左上角，作为放置失败时的兜底落点。
                double oldOriginX = recognition.Model.OriginX;
                double oldOriginY = recognition.Model.OriginY;

                // 4) 打开编辑器。窗体内部自己 Clone，返回用户确认后的独立副本。
                TableModel edited;
                using (TableEditorForm form =
                    new TableEditorForm(recognition.Model, "easyExcel — 编辑表格"))
                {
                    if (form.ShowDialog() != DialogResult.OK)
                    {
                        DiagnosticLogger.Info("用户取消了编辑表格（原表未做任何改动）");
                        return false;
                    }

                    edited = form.ResultModel;
                }

                if (edited == null)
                {
                    DiagnosticLogger.Warn("编辑器返回了空模型，中止编辑");
                    return false;
                }

                // 5) 不再弹「是否继续」的二次确认（用户要求去掉），改为写日志留痕。
                //    这一步之后原表就没了，所以日志里必须把后果写清楚，
                //    出问题时能凭日志还原「用户当时点了确定」这个事实。
                DiagnosticLogger.Info(string.Format(
                    "已确认替换：编辑器点「确定」，即将删除原表格（{0} 行 x {1} 列）后跟随鼠标重新放置。"
                    + "此后按 Esc 放弃放置不会自动恢复原表，可用一次 Ctrl+Z 撤销删除。",
                    recognition.Model.RowCount, recognition.Model.ColumnCount));

                // 6) 记住这次内容，下次「插入表格」/「编辑表格」直接带出来。
                TableStore.SaveLast(edited);

                // 7) 删原表：单独一个撤销步，误操作一次 Ctrl+Z 就能回来。
                int removed = RemoveTable(recognition, selection);
                DiagnosticLogger.Info(string.Format(
                    "已删除原表格图元 {0} 个（可通过一次 Ctrl+Z 撤销）", removed));

                // 8) 优先走「跟着鼠标放」，复用插入流程的那条原生交互。
                string macroOutcome;
                if (MacroInserter.TryStartPlacement(page, edited, out macroOutcome))
                {
                    DiagnosticLogger.Info(
                        "已启动窗口宏插入交互：新表格将跟随鼠标，点击确定左上角，Esc 取消"
                        + "（取消后可用一次 Ctrl+Z 恢复原表）");
                    return true;
                }

                // 9) 宏这条路起不来时，直接画在原来的左上角。
                //    宁可表格回到原位，也不要出现"删掉了却没画上来"的空页。
                DiagnosticLogger.Warn("窗口宏插入不可用，新表格改画在原位置："
                    + (macroOutcome ?? "(无原因)"));

                edited.OriginX = oldOriginX;
                edited.OriginY = oldOriginY;

                TableBuildResult buildResult;
                UndoManager undoManager = new UndoManager();
                using (UndoStep undoStep = undoManager.CreateUndoStep())
                {
                    buildResult = TableBuilder.Build(page, edited);
                }

                if (buildResult == null || !buildResult.Success)
                {
                    DiagnosticLogger.Error("编辑表格：生成图元失败（未返回组）");
                    ShowWarning("新表格生成失败，原表格已被删除。" + Environment.NewLine
                        + "请按一次 Ctrl+Z 撤销删除，恢复原来的表格。" + Environment.NewLine
                        + "详情请查看日志：" + (DiagnosticLogger.LogPath ?? "(不可写)"));
                    return false;
                }

                DiagnosticLogger.Info(string.Format(
                    "编辑完成（原位重画）：线条 {0} 条，文字 {1} 个",
                    buildResult.LineCount, buildResult.TextCount));

                ReportWarnings(buildResult);
                return true;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("编辑表格：未处理异常", ex);
                MessageBox.Show(
                    "执行编辑表格时发生异常：" + Environment.NewLine + ex.Message
                    + Environment.NewLine + Environment.NewLine
                    + "如果原表已被删除，可按一次 Ctrl+Z 撤销。" + Environment.NewLine
                    + "日志：" + (DiagnosticLogger.LogPath ?? "(不可写)"),
                    "easyExcel",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }
        }

        #region 删除

        /// <summary>
        /// 删除构成原表的图元。<b>返回实际删除的数量</b>，仅用于日志。
        /// <para>
        /// 顺序是「先逐个删成员，再删组」：<c>Group.Remove()</c> 在不同 EPLAN 版本上
        /// 对成员的连带删除行为不一致，实测过只删掉组壳、把线和文字留在页上的情况
        /// （<see cref="MacroInserter"/> 里删临时表格也是同一个道理）。
        /// 逐个删干净之后再删组，代价可忽略（一张表几十个图元）。
        /// </para>
        /// <para>
        /// 只删 <see cref="TableRecognitionResult.TablePlacements"/> 里的对象：
        /// 选择集里夹带的符号、导线不参与识别，也就不在这里被删。
        /// </para>
        /// <para>
        /// <b>组不能见着就删</b>：框选整张表时，旁边不相干的图元组很容易被一起圈进来，
        /// 若无条件 <c>group.Remove()</c> 就会连人家的组一起删掉 —— 删错即数据丢失。
        /// 所以组的成员 id 在<b>删除任何对象之前</b>先快照下来，
        /// 只有当「全部成员都属于这张表（也就是已经被删掉）」时才删这个组。
        /// 这样既清掉了原表留下的空壳组，也绝不会碰别人的组。
        /// </para>
        /// </summary>
        private static int RemoveTable(TableRecognitionResult recognition, Placement[] selection)
        {
            Placement[] targets = recognition.TablePlacements;

            // 「已清除」的 id：识别出的线、文字，加上随后删掉的组自身。
            HashSet<long> cleared = new HashSet<long>();
            for (int i = 0; i < targets.Length; i++)
            {
                long id = TryGetObjectId(targets[i]);
                if (id != 0)
                {
                    cleared.Add(id);
                }
            }

            // 组成员必须在删除之前快照：对象删掉后再读 SubPlacements
            // 可能抛异常，也可能返回已经失效的对象。
            List<GroupEntry> groups = new List<GroupEntry>();
            CollectGroups(selection, groups, 0);

            // 深的先删：内层组清掉之后，外层组才可能变成「成员全部已清除」。
            groups.Sort(delegate(GroupEntry a, GroupEntry b)
            {
                return b.Depth.CompareTo(a.Depth);
            });

            int removed = 0;

            UndoManager undoManager = new UndoManager();
            using (UndoStep undoStep = undoManager.CreateUndoStep())
            {
                using (LockingStep lockingStep = new LockingStep())
                {
                    for (int i = 0; i < targets.Length; i++)
                    {
                        if (RemoveSafely(targets[i]))
                        {
                            removed++;
                        }
                    }

                    // 组壳如果不删，页面上会留下一个不含任何成员的孤儿组，
                    // 用户下次框选时还会把它选进来。
                    for (int i = 0; i < groups.Count; i++)
                    {
                        GroupEntry entry = groups[i];
                        if (entry.Group == null)
                        {
                            continue;
                        }

                        if (!IsFullyCleared(entry, cleared))
                        {
                            DiagnosticLogger.Info(
                                "编辑表格：跳过与表格无关的组（成员不属于这张表）");
                            continue;
                        }

                        long groupId = TryGetObjectId(entry.Group);
                        try
                        {
                            entry.Group.Remove();
                            removed++;

                            if (groupId != 0)
                            {
                                // 外层组把内层组当成员，登记后外层才判得出"已清除"。
                                cleared.Add(groupId);
                            }
                        }
                        catch (Exception ex)
                        {
                            DiagnosticLogger.Warn("编辑表格：删除原组失败（可手动删除）：" + ex.Message);
                        }
                    }
                }
            }

            return removed;
        }

        /// <summary>
        /// 组的全部成员是否都已清除（属于这张表或已被删除）。
        /// <para>
        /// 空壳组算已清除；成员 id 读不到（<c>MembersKnown == false</c>）时返回 false，
        /// 宁可留一个空壳组，也不误删别人的组。
        /// </para>
        /// </summary>
        private static bool IsFullyCleared(GroupEntry entry, HashSet<long> cleared)
        {
            if (!entry.MembersKnown)
            {
                return false;
            }

            if (entry.MemberIds.Count == 0)
            {
                return true;
            }

            foreach (long id in entry.MemberIds)
            {
                if (!cleared.Contains(id))
                {
                    return false;
                }
            }

            return true;
        }

        /// <summary>读对象 id；对象已失效或类型不支持时返回 0（调用方按"读不到"处理）。</summary>
        private static long TryGetObjectId(Placement placement)
        {
            if (placement == null)
            {
                return 0;
            }

            try
            {
                return placement.ObjectIdentifier;
            }
            catch
            {
                return 0;
            }
        }

        /// <summary>组及其成员 id 的快照：删除前采集，删除时只做集合判断，不再读对象。</summary>
        private sealed class GroupEntry
        {
            public Group Group;

            public int Depth;

            public HashSet<long> MemberIds = new HashSet<long>();

            /// <summary>成员列表是否成功读取。读失败时该组一律不删。</summary>
            public bool MembersKnown = true;
        }

        /// <summary>
        /// 递归收集选择集里的组，并顺手快照成员 id。组成员要展开，
        /// 因为用户框选一个组时 <see cref="SelectionSet"/> 可能只给出最外层那个组。
        /// </summary>
        private static void CollectGroups(
            IEnumerable<Placement> source, List<GroupEntry> groups, int depth)
        {
            CollectGroups(source, groups, new HashSet<long>(), depth);
        }

        private static void CollectGroups(
            IEnumerable<Placement> source, List<GroupEntry> groups,
            HashSet<long> seenGroupIds, int depth)
        {
            if (source == null || depth > 8)
            {
                return;
            }

            foreach (Placement placement in source)
            {
                Group group = placement as Group;
                if (group == null)
                {
                    continue;
                }

                // 组和它的父组可能同时出现在选择集里，去重避免同一个组被删两次。
                long groupId = TryGetObjectId(group);
                if (groupId != 0 && !seenGroupIds.Add(groupId))
                {
                    continue;
                }

                GroupEntry entry = new GroupEntry();
                entry.Group = group;
                entry.Depth = depth;

                Placement[] members = null;
                try
                {
                    members = group.SubPlacements;
                }
                catch (Exception ex)
                {
                    entry.MembersKnown = false;
                    DiagnosticLogger.Warn("编辑表格：读取组成员失败：" + ex.Message);
                }

                if (members != null)
                {
                    for (int i = 0; i < members.Length; i++)
                    {
                        long memberId = TryGetObjectId(members[i]);
                        if (memberId != 0)
                        {
                            entry.MemberIds.Add(memberId);
                        }
                    }
                }

                groups.Add(entry);

                if (members != null && members.Length > 0)
                {
                    CollectGroups(members, groups, seenGroupIds, depth + 1);
                }
            }
        }

        /// <summary>删单个图元：删不掉就记日志继续，不让一个对象拖垮整次替换。</summary>
        private static bool RemoveSafely(Placement placement)
        {
            if (placement == null)
            {
                return false;
            }

            try
            {
                placement.Remove();
                return true;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("编辑表格：删除图元失败：" + ex.Message);
                return false;
            }
        }

        #endregion

        #region 交互与提示

        /// <summary>把非致命的构建提示写进日志，不弹窗打断（与插入流程一致）。</summary>
        private static void ReportWarnings(TableBuildResult buildResult)
        {
            if (buildResult == null || buildResult.WarnMessages == null)
            {
                return;
            }

            for (int i = 0; i < buildResult.WarnMessages.Count; i++)
            {
                DiagnosticLogger.Warn("构建提示：" + buildResult.WarnMessages[i]);
            }
        }

        private static void ShowWarning(string message)
        {
            MessageBox.Show(message, "easyExcel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        #endregion

        #region 选择集、工程与页

        /// <summary>读取选择集里的图元（<see cref="Placement"/>），非图元项直接跳过。</summary>
        private static Placement[] ReadSelectionPlacements()
        {
            StorableObject[] raw;
            try
            {
                raw = new SelectionSet().Selection;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("读取选择集失败：" + ex.Message);
                return new Placement[0];
            }

            if (raw == null || raw.Length == 0)
            {
                return new Placement[0];
            }

            List<Placement> placements = new List<Placement>(raw.Length);
            for (int i = 0; i < raw.Length; i++)
            {
                Placement placement = raw[i] as Placement;
                if (placement != null)
                {
                    placements.Add(placement);
                }
            }

            return placements.ToArray();
        }

        private static Project GetCurrentProject()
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

        /// <summary>
        /// 取当前页：优先取图形编辑器正在编辑的对象，
        /// 其次取已打开页中属于当前工程的第一页。
        /// </summary>
        private static Page GetCurrentPage(Project project)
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
                        // 页已关闭时 Project 属性会抛异常，跳过
                    }
                }

                return opened[0];
            }
            catch
            {
                return null;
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
