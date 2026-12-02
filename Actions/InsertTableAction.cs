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
    /// 插入表格动作：<b>读上次表格 → 打开编辑器 → 存回「上次表格」 → 跟随鼠标放置 → 写到图纸</b>。
    /// <para>
    /// <b>放置策略（已推翻早期结论）</b>：早期版本自己继承 <c>Ged.InsertInteraction</c>、
    /// 打 <c>[Interaction]</c> 特性，指望宿主自动登记交互名，再用
    /// <c>XGedStartInteractionAction /Name:EasyExcelIaPlaceTable</c> 拉起。
    /// 实跑日志证明这条命令<b>每次都返回 False</b>（交互根本没被登记），
    /// 于是每次都静默退回自动落点，用户看到的就是"表格自己跑到固定位置、没有确认环节"。
    /// </para>
    /// <para>
    /// 现在改走 EPLAN <b>原生</b>的窗口宏插入交互
    /// <c>XGedStartInteractionAction /Name:XMIaInsertMacro /filename:"…" /variant:…</c>
    /// （命令摘自 <c>CFG\MFTools.xml</c>，是宿主真实注册过的动作）：
    /// 由 <see cref="MacroInserter"/> 先把表格临时画到页上、存成 <c>.ema</c>、删掉临时图元，
    /// 再拉起这条交互，表格就会跟着鼠标走，点一下决定左上角，Esc 取消。
    /// 只有宏这条路真的失败时，才退回 <see cref="PlacementPlanner"/> 自动扫描空位。
    /// </para>
    /// <para>
    /// <b>Undo</b>：自动落点路径里，写入过程在 <see cref="TableBuilder.Build"/> 内部的
    /// <c>LockingStep</c> 里完成，<see cref="UndoStep"/> 包在调用方，
    /// 这样一次 Ctrl+Z 就能撤掉整张表。
    /// </para>
    /// <para>
    /// 注意：Add-in 里注册动作<b>不能</b>用 <c>[DeclareAction]</c>，那是 EPLAN Scripting 专用特性。
    /// 正确做法是实现 <see cref="IEplAction"/> 并在 <see cref="OnRegister"/> 里返回动作名。
    /// </para>
    /// </summary>
    public class InsertTableAction : IEplAction
    {
        /// <summary>动作名，必须与菜单项绑定的名称完全一致。</summary>
        public const string ActionName = "Action_EasyExcelInsertTable";

        public bool OnRegister(ref string Name, ref int Ordinal)
        {
            Name = ActionName;
            Ordinal = 20;

            // 见 EditTableAction.OnRegister 的说明：动作登记与菜单注册是两件事，
            // 分开记录才能在出问题时分辨是哪一步没成。
            DiagnosticLogger.Info("动作已登记：" + ActionName + "（Ordinal " + Ordinal + "）");
            return true;
        }

        public void GetActionProperties(ref ActionProperties actionProperties)
        {
            // EPLAN 2.9.4 的 ActionProperties 没有描述字段，菜单文本由 Menu.AddMenuItem 决定。
        }

        public bool Execute(ActionCallingContext ctx)
        {
            DiagnosticLogger.Section("插入表格：Execute 开始");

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

                // 0) 先记下当前选择集。编辑窗体是模态的，弹窗后再读可能已经被对话框吃掉，
                //    所以趁这时候把用户"指"的位置拿到手。没选中也没关系，后面会退回自动排位。
                Placement[] selection = ReadSelectionPlacements();
                DiagnosticLogger.Info(selection.Length == 0
                    ? "当前没有选中图元，落点将自动扫描空位。"
                    : string.Format("当前选中 {0} 个图元，落点将贴着选中内容放置。", selection.Length));

                // 1) 把上次的表格带出来；没有就新建一个 3x4 的空表。
                TableModel seed = LoadSeed();
                if (seed == null)
                {
                    DiagnosticLogger.Warn("读取上次表格失败，改为新建空表");
                    seed = TableModel.CreateEmpty(3, 4);
                }

                // 2) 打开编辑器。窗体内部自己 Clone，返回的是用户确认后的独立副本。
                TableModel result;
                using (TableEditorForm form = new TableEditorForm(seed, "easyExcel — 插入表格"))
                {
                    if (form.ShowDialog() != DialogResult.OK)
                    {
                        DiagnosticLogger.Info("用户取消了插入表格");
                        return false;
                    }

                    result = form.ResultModel;
                }

                if (result == null)
                {
                    DiagnosticLogger.Warn("编辑器返回了空模型，中止插入");
                    return false;
                }

                // 3) 无论后面放置成功与否，都记住这次内容，下次「插入表格」直接带出来。
                TableStore.SaveLast(result);

                // 4) 优先走「跟着鼠标放」：把表格临时做成 .ema 窗口宏，
                //    再拉起 EPLAN 内置的 XMIaInsertMacro 交互，由宿主画布接管鼠标。
                //    交互是异步的：Execute 到这里就结束，真正的放置由 EPLAN 自己完成，
                //    用户点一下落点、Esc 取消。
                string macroOutcome;
                if (MacroInserter.TryStartPlacement(page, result, out macroOutcome))
                {
                    DiagnosticLogger.Info("已启动窗口宏插入交互：表格将跟随鼠标，点击确定左上角，Esc 取消");
                    return true;
                }

                // 5) 宏这条路失败（建宏失败、宿主拒绝启动交互等）时退回自动落点，
                //    宁可插在猜出来的空位上，也不要什么都不发生。
                DiagnosticLogger.Warn("窗口宏插入不可用，退回自动落点：" + (macroOutcome ?? "(无原因)"));

                PlacementAdvice advice = PlacementPlanner.ResolvePlacement(page, result, selection);
                result.OriginX = advice.OriginX;
                result.OriginY = advice.OriginY;

                DiagnosticLogger.Info(string.Format(
                    "自动落点：({0:0.##}, {1:0.##})，尺寸 {2:0.##}x{3:0.##}，来源={4}，冲突={5}{6}",
                    advice.OriginX, advice.OriginY, result.TotalWidth, result.TotalHeight,
                    advice.Source, advice.HasConflict,
                    advice.SelectionInfo == null ? "" : "，选中=" + advice.SelectionInfo));

                // 6) 写入图纸。整张表在一次撤销步内完成。
                //    撤销步必须从 UndoManager 获取（探针第 7 项已实测这条路径可用）；
                //    直接 new UndoStep() 在 EPLAN 2.9.4 里不会注册到撤销栈。
                TableBuildResult buildResult;
                UndoManager undoManager = new UndoManager();
                using (UndoStep undoStep = undoManager.CreateUndoStep())
                {
                    buildResult = TableBuilder.Build(page, result);
                }

                if (buildResult == null || !buildResult.Success)
                {
                    DiagnosticLogger.Error("插入表格：生成图元失败（未返回组）");
                    ShowWarning("表格生成失败，没有写入任何图元。" + Environment.NewLine
                        + "详情请查看日志：" + (DiagnosticLogger.LogPath ?? "(不可写)"));
                    return false;
                }

                DiagnosticLogger.Info(string.Format(
                    "插入完成（自动落点）：线条 {0} 条，文字 {1} 个",
                    buildResult.LineCount, buildResult.TextCount));

                // 插入成功后不再弹窗打断操作：结果全部写日志。
                // 用户此刻眼睛就在图纸上，表格插在哪儿一眼就能看到。
                ReportWarnings(buildResult);

                return true;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("插入表格：未处理异常", ex);
                MessageBox.Show(
                    "执行插入表格时发生异常：" + Environment.NewLine + ex.Message
                    + Environment.NewLine + Environment.NewLine
                    + "日志：" + (DiagnosticLogger.LogPath ?? "(不可写)"),
                    "easyExcel",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }
        }

        /// <summary>
        /// 读取选择集里的图元（<see cref="Placement"/>）。
        /// <para>
        /// <see cref="Group"/> 本身也是 <see cref="Placement"/>，且 EPLAN 会给出整组的包围盒，
        /// 所以整组选中也能直接参与落点计算，不必展开子元素。
        /// 选中项里夹着图纸页、工程、符号定义之类无法算包围盒的对象时直接跳过。
        /// 任何异常都返回空数组，让落点退回自动扫描。
        /// </para>
        /// </summary>
        private static Placement[] ReadSelectionPlacements()
        {
            StorableObject[] raw;
            try
            {
                raw = new SelectionSet().Selection;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("读取选择集失败，落点改为自动扫描：" + ex.Message);
                return new Placement[0];
            }

            if (raw == null || raw.Length == 0)
            {
                return new Placement[0];
            }

            List<Placement> placements = new List<Placement>(raw.Length);
            int skipped = 0;
            for (int i = 0; i < raw.Length; i++)
            {
                Placement placement = raw[i] as Placement;
                if (placement != null)
                {
                    placements.Add(placement);
                }
                else
                {
                    skipped++;
                }
            }

            if (skipped > 0)
            {
                DiagnosticLogger.Info(string.Format(
                    "选择集共 {0} 项，其中 {1} 项不是图元（已在落点计算中忽略）。",
                    raw.Length, skipped));
            }

            return placements.ToArray();
        }

        /// <summary>读上次表格；异常一律吞掉返回 null，由调用方退回空表。</summary>
        private static TableModel LoadSeed()
        {
            try
            {
                return TableStore.LoadLast();
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("读取上次表格异常：" + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 把 TableBuilder 收集的非致命问题写进日志。
        /// <para>
        /// 特意<b>不</b>弹窗：插入成功后弹一个"表格已插入但有下面这些情况"的对话框，
        /// 每次都打断操作，而这些提示大多是图层自动创建、字体回落之类看完就忘的信息。
        /// 真出问题（一个图元都没写进去）走的是失败分支，那里仍然会弹窗。
        /// </para>
        /// </summary>
        private static void ReportWarnings(TableBuildResult buildResult)
        {
            if (buildResult == null || buildResult.WarnMessages.Count == 0)
            {
                return;
            }

            for (int i = 0; i < buildResult.WarnMessages.Count; i++)
            {
                DiagnosticLogger.Warn("构建提示：" + buildResult.WarnMessages[i]);
            }
        }

        #region 工程与页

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

        /// <summary>
        /// 只在<b>失败</b>路径上弹窗：工程/页取不到、图元一个都没写进去。
        /// <para>
        /// 成功路径一律不弹窗（见 <see cref="ReportWarnings"/>）——
        /// 插完表格立刻弹一个"已插入"对话框只会打断用户，
        /// 而失败必须让人知道，否则会以为是插件没反应。
        /// </para>
        /// </summary>
        private static void ShowWarning(string message)
        {
            MessageBox.Show(message, "easyExcel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
