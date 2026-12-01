using System;
using System.Collections.Generic;
using System.IO;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel;
using Eplan.EplApi.DataModel.MasterData;
using EasyExcelTool.Models;

namespace EasyExcelTool.Services
{
    /// <summary>
    /// 「跟着鼠标放表格」——走 EPLAN 内置的窗口宏插入交互。
    /// <para>
    /// <b>为什么不用自定义交互</b>：早期版本继承 <c>Ged.InsertInteraction</c> 并打
    /// <c>[Interaction]</c> 特性，指望宿主自动登记交互名，再用
    /// <c>XGedStartInteractionAction /Name:EasyExcelIaPlaceTable</c> 拉起。
    /// 实测日志（<c>%APPDATA%\easyExcel\logs\easyExcel.log</c>）里这条命令
    /// <b>每次</b>都返回 <c>False</c>：
    /// <see cref="Eplan.EplApi.Base"/> 侧根本没有把插件里的交互登记进交互表，
    /// 于是每次都静默退回自动落点，用户体验就是"表格自己跑到固定位置"。
    /// 这条路已废弃，<c>Interactions/PlaceTableInteraction.cs</c> 一并删除。
    /// </para>
    /// <para>
    /// <b>现在的做法</b>：EPLAN 自己的「插入 → 窗口宏」菜单用的是
    /// <c>XGedStartInteractionAction /Name:XMIaInsertMacro /filename:"?" /variant:0</c>
    /// （这条命令在 <c>CFG\MFTools.xml</c> 里能直接找到，是宿主真实注册过的动作）。
    /// 所以只要把表格先做成一个临时 <c>.ema</c> 窗口宏，再拉起这条内置交互，
    /// 表格就会跟随鼠标，由用户点一下决定左上角落点，Esc 取消，全部由 EPLAN 负责。
    /// </para>
    /// <para>
    /// <b>临时图元必须删掉</b>：<see cref="WindowMacro.Create"/> 要求传入<b>活着的</b>
    /// <c>Placement</c>，所以只能真把表格画到当前页上、存成宏、再把这张临时表格删掉。
    /// 全过程包在一次 <see cref="UndoStep"/> 里，用户按一次 Ctrl+Z 不会留下残留。
    /// </para>
    /// </summary>
    public static class MacroInserter
    {
        /// <summary>EPLAN 内置的窗口宏插入交互（来自 <c>CFG\MFTools.xml</c>）。</summary>
        private const string InteractionExpression = "XGedStartInteractionAction /Name:XMIaInsertMacro";

        /// <summary>宏变体号。命令行里 <c>/variant:0</c> 与 <c>/variant:1</c> 都指第一个变体，这里统一用 1。</summary>
        private const int MacroVariant = 1;

        /// <summary>
        /// 首选表示类型。表格是纯 <c>Line</c> + <c>Text</c>，没有功能，
        /// 所以按"图形宏"（<c>Graphics</c>）存；万一宿主拒绝，再退到 <c>Neutral</c>。
        /// </summary>
        private static readonly WindowMacro.Enums.RepresentationType[] RepresentationCandidates =
        {
            WindowMacro.Enums.RepresentationType.Graphics,
            WindowMacro.Enums.RepresentationType.Neutral
        };

        /// <summary>临时宏目录：<c>%APPDATA%\easyExcel\temp</c>。</summary>
        public static string TempDirectory
        {
            get { return Path.Combine(TableStore.DataDirectory, "temp"); }
        }

        /// <summary>
        /// 把表格做成临时窗口宏，并拉起 EPLAN 内置的"插入宏"交互，让表格跟着鼠标放。
        /// <para>
        /// 返回 <c>false</c> 时页面状态与调用前一致（临时图元已回滚或已删除），
        /// 调用方应退回 <see cref="PlacementPlanner"/> 自动落点。
        /// 这里<b>不抛异常</b>，所有失败原因写进 <paramref name="outcome"/> 与日志。
        /// </para>
        /// </summary>
        /// <param name="page">目标图纸页（当前打开的页）。</param>
        /// <param name="model">用户确认过的表格模型。</param>
        /// <param name="outcome">失败原因或成功说明，供调用方写日志。</param>
        public static bool TryStartPlacement(Page page, TableModel model, out string outcome)
        {
            outcome = null;

            if (page == null)
            {
                outcome = "没有目标图纸页";
                return false;
            }

            if (model == null)
            {
                outcome = "没有要插入的表格模型";
                return false;
            }

            string emaPath = null;

            try
            {
                CleanupOldMacros();

                string tempDir = TempDirectory;
                Directory.CreateDirectory(tempDir);

                // 用 GUID 命名，避免同一会话里多次插入时 EPLAN 命中上一次的宏缓存。
                emaPath = Path.Combine(
                    tempDir,
                    "easyExcel_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff") + "_"
                        + Guid.NewGuid().ToString("N").Substring(0, 8) + ".ema");

                DiagnosticLogger.Info("宏插入：准备临时宏文件 " + emaPath);

                string macroReason;
                if (!CreateMacroFile(page, model, emaPath, out macroReason))
                {
                    outcome = macroReason;
                    return false;
                }

                // 宏文件已生成，页面上的临时表格也已删掉，现在把控制权交给 EPLAN。
                string expression = string.Format(
                    "{0} /filename:\"{1}\" /variant:{2}",
                    InteractionExpression,
                    emaPath,
                    MacroVariant);

                DiagnosticLogger.Info("宏插入：执行 " + expression);

                CommandLineInterpreter interpreter = new CommandLineInterpreter();
                bool executed = interpreter.Execute(expression);

                DiagnosticLogger.Info("宏插入：命令返回 " + executed);

                if (!executed)
                {
                    outcome = "EPLAN 拒绝启动内置宏插入交互（命令返回 False）：" + expression;
                    DeleteQuietly(emaPath);
                    return false;
                }

                outcome = "已启动内置宏插入交互，宏文件 " + emaPath;
                return true;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("宏插入：未处理异常", ex);
                outcome = ex.Message;
                DeleteQuietly(emaPath);
                return false;
            }
        }

        /// <summary>
        /// 在当前页上临时画出表格 → 存成 <c>.ema</c> → 删掉临时图元。
        /// <para>
        /// <b>必须用副本</b>：临时表格只是建宏的跳板，用户真正落点在 EPLAN 交互里点，
        /// 所以要在副本上把原点改到页面内的安全位置（否则表格可能被画到图框外，
        /// <see cref="TableBuilder.Build"/> 会因坐标越界失败，或者和已有图元重叠影响宏内容）。
        /// 直接改调用方传进来的模型会把"上次表格"的位置也一起改掉。
        /// </para>
        /// <para>
        /// 输出文件已存在时 <see cref="WindowMacro.Create"/> 会失败，所以这里先删一次。
        /// 整个"画 + 删"包在同一个 <see cref="UndoStep"/> 里，用户连按 Ctrl+Z 也不会看到中间态。
        /// </para>
        /// </summary>
        private static bool CreateMacroFile(Page page, TableModel source, string emaPath, out string reason)
        {
            reason = null;

            DeleteQuietly(emaPath);

            // 副本 + 页面内安全落点。ResolvePlacement 在页面上找第一个不冲突的位置，
            // 找不到也会给一个页内坐标，正好适合当"临时画布位置"。
            TableModel model = source.Clone();
            try
            {
                PlacementAdvice advice = PlacementPlanner.ResolvePlacement(page, model, null);
                model.OriginX = advice.OriginX;
                model.OriginY = advice.OriginY;
                DiagnosticLogger.Info(string.Format(
                    "宏插入：临时表格画在页面内安全位置 ({0:0.##}, {1:0.##})，来源={2}",
                    advice.OriginX, advice.OriginY, advice.Source));
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("宏插入：临时落点计算失败，沿用模型自带原点：" + ex.Message);
            }

            TableBuildResult build = null;

            try
            {
                UndoManager undoManager = new UndoManager();
                using (UndoStep undoStep = undoManager.CreateUndoStep())
                {
                    build = TableBuilder.Build(page, model);

                    if (build == null || !build.Success || build.Group == null)
                    {
                        reason = "临时表格创建失败，没有可用的图元";
                        return false;
                    }

                    Placement[] placements = ResolvePlacements(build);
                    if (placements == null || placements.Length == 0)
                    {
                        reason = "临时表格没有可取出的图元（Group.SubPlacements 为空）";
                        return false;
                    }

                    DiagnosticLogger.Info(string.Format(
                        "宏插入：临时表格已生成，用于建宏的图元 {0} 个", placements.Length));

                    // 参考点 = 表格左上角。LocalToPage 里 localY=0 对应 pageY=OriginY，
                    // 所以页面坐标 (OriginX, OriginY) 正好是左上角，插入时鼠标点即左上角。
                    PointD referencePoint = new PointD(model.OriginX, model.OriginY);

                    MultiLangString description = new MultiLangString();
                    try
                    {
                        description.SetAsString("easyExcel 表格");
                    }
                    catch
                    {
                        // 描述写不进去不影响建宏
                    }

                    string createReason;
                    if (!TryCreateMacro(emaPath, placements, referencePoint, description, out createReason))
                    {
                        reason = createReason;
                        return false;
                    }
                }

                return true;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("宏插入：生成临时宏失败", ex);
                reason = "生成临时宏失败：" + ex.Message;
                return false;
            }
            finally
            {
                // 无论成功与否，页面上的临时表格都必须消失。
                RemoveTemporary(build, page);
            }
        }

        /// <summary>
        /// 逐个表示类型尝试建宏，第一个成功即返回。
        /// <para>
        /// 表示类型是硬约束：<c>Graphics</c> 要求纯图形，<c>Neutral</c> 最宽松。
        /// 具体哪一个能被 2.9.4 接受只能实跑，所以这里按候选列表试，失败原因逐条记日志。
        /// </para>
        /// </summary>
        private static bool TryCreateMacro(
            string emaPath,
            Placement[] placements,
            PointD referencePoint,
            MultiLangString description,
            out string reason)
        {
            reason = null;
            List<string> failures = new List<string>();

            for (int i = 0; i < RepresentationCandidates.Length; i++)
            {
                WindowMacro.Enums.RepresentationType repType = RepresentationCandidates[i];

                try
                {
                    WindowMacro macro = new WindowMacro();
                    macro.Create(emaPath, repType, MacroVariant, placements, description, referencePoint);

                    FileInfo info = new FileInfo(emaPath);
                    if (!info.Exists || info.Length <= 0)
                    {
                        failures.Add(repType + "：Create 未抛异常但没有生成文件");
                        continue;
                    }

                    DiagnosticLogger.Info(string.Format(
                        "宏插入：建宏成功（表示类型 {0}，变体 {1}，{2} 字节）",
                        repType, MacroVariant, info.Length));
                    return true;
                }
                catch (Exception ex)
                {
                    failures.Add(repType + "：" + ex.Message);
                    DiagnosticLogger.Warn("宏插入：表示类型 " + repType + " 建宏失败：" + ex.Message);
                }
            }

            reason = "所有表示类型都建宏失败 → " + string.Join("；", failures.ToArray());
            return false;
        }

        /// <summary>
        /// 把临时表格从页上删掉。任何异常都吞掉：删不掉比抛异常打断插入好。
        /// <para>
        /// 先逐个删成员再删组：<c>Group.Remove()</c> 在不同 EPLAN 版本上对成员的连带删除
        /// 行为不一致，实测过只删掉组壳、把线和文字留在页上的情况。
        /// 逐个删干净再删组的开销可忽略（一张表几十个图元）。
        /// </para>
        /// </summary>
        private static void RemoveTemporary(TableBuildResult build, Page page)
        {
            if (build == null || build.Group == null)
            {
                return;
            }

            try
            {
                using (LockingStep lockingStep = new LockingStep())
                {
                    try
                    {
                        Placement[] members = build.Group.SubPlacements;
                        if (members != null)
                        {
                            for (int i = 0; i < members.Length; i++)
                            {
                                try
                                {
                                    if (members[i] != null)
                                    {
                                        members[i].Remove();
                                    }
                                }
                                catch
                                {
                                    // 单个图元删不掉不影响其余图元
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        DiagnosticLogger.Warn("宏插入：读取临时表格成员失败：" + ex.Message);
                    }

                    build.Group.Remove();
                }

                DiagnosticLogger.Info("宏插入：页面上的临时表格已删除");
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("宏插入：删除临时表格失败（用户可手动删除）：" + ex.Message);
            }
        }

        /// <summary>
        /// 取出可交给 <see cref="WindowMacro.Create"/> 的图元。
        /// 优先用组内成员；组没接管成员时退回组本身。
        /// </summary>
        private static Placement[] ResolvePlacements(TableBuildResult build)
        {
            try
            {
                Placement[] sub = build.Group.SubPlacements;
                if (sub != null && sub.Length > 0)
                {
                    return sub;
                }
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("宏插入：读取 Group.SubPlacements 失败：" + ex.Message);
            }

            return new Placement[] { build.Group };
        }

        /// <summary>清理一天前的临时宏，避免 <c>%APPDATA%</c> 里越堆越多。</summary>
        private static void CleanupOldMacros()
        {
            try
            {
                string dir = TempDirectory;
                if (!Directory.Exists(dir))
                {
                    return;
                }

                DateTime threshold = DateTime.Now.AddDays(-1);
                string[] files = Directory.GetFiles(dir, "*.ema");
                for (int i = 0; i < files.Length; i++)
                {
                    try
                    {
                        if (File.GetLastWriteTime(files[i]) < threshold)
                        {
                            File.Delete(files[i]);
                        }
                    }
                    catch
                    {
                        // 单个文件删不掉不影响本次插入
                    }
                }
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Warn("宏插入：清理旧临时宏失败：" + ex.Message);
            }
        }

        private static void DeleteQuietly(string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return;
            }

            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch
            {
                // 删不掉就让下一次 Create 自己报错
            }
        }
    }
}
