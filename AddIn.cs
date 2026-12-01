using System;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Gui;
using EasyExcelTool.Actions;
using EasyExcelTool.Services;

namespace EasyExcelTool
{
    /// <summary>
    /// EPLAN 2.9.4 插件入口。
    /// <para>
    /// 注意：2.9.4 的 API 没有 RibbonBar / RibbonTab / RibbonCommandGroup，
    /// 界面入口只能通过 <see cref="Menu"/>（或 Toolbar）注册。
    /// </para>
    /// <para>
    /// 正式菜单只有一项：<b>插入表格</b> → <see cref="InsertTableAction"/>。
    /// 「编辑选中表格」以及它依赖的元数据文字机制<b>已整体移除</b>：
    /// 那条隐藏元数据文字在 2.9.4 上会显形，在图纸上糊出一串
    /// <c>##EASYEXCEL##v1|H4sIAAAA…</c> 的乱码。现在优先保证核心功能可用：
    /// 插入、行高列宽拖动、自动编号、Excel 粘贴、字体选择。
    /// 插入后要改内容，整组删掉重新插入即可。
    /// </para>
    /// <para>
    /// 第 2 步用的「表格 API 探针」（<c>Probe/ApiProbeAction</c>）已完成使命，
    /// 源码保留在工程里便于日后回归验证，但<b>不再注册菜单</b>。
    /// </para>
    /// </summary>
    public class AddIn : IEplAddIn
    {
        private const string InsertTableMenuText = "插入表格";

        /// <summary>
        /// 持有的 <see cref="Menu"/> 实例，故意<b>不</b> Dispose。
        /// <para>
        /// 踩过的坑：曾经在注册后立刻 <c>menu.Dispose()</c> 做"资源清理"，
        /// 结果菜单项在界面上直接消失（日志里注册是成功的）。
        /// <c>Menu</c> 是 EPLAN 侧的菜单表句柄，Dispose 会连带释放刚挂上去的项，
        /// 所以这里用一个静态实例持有它，进程内只创建一次。
        /// </para>
        /// </summary>
        private static Menu _menu;

        public bool OnRegister(ref bool bLoadOnStart)
        {
            bLoadOnStart = true;
            return true;
        }

        public bool OnInit()
        {
            try
            {
                // 日志只保留本次 EPLAN 运行：先清空上次留下的内容，再写本次记录。
                DiagnosticLogger.BeginSession();
                DiagnosticLogger.Section("插件初始化");
                DiagnosticLogger.Info("版本：" + typeof(AddIn).Assembly.GetName().Version);
                DiagnosticLogger.Info("进程启动时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                DiagnosticLogger.Info("日志文件：" + (DiagnosticLogger.LogPath ?? "(不可写)"));
            }
            catch
            {
                // 初始化日志失败不应阻止插件加载
            }

            return true;
        }

        public bool OnInitGui()
        {
            RegisterInsertMenu();
            return true;
        }

        public bool OnUnregister()
        {
            try
            {
                Menu().RemoveMenuItem(InsertTableMenuText, InsertTableAction.ActionName);
            }
            catch
            {
                // 卸载时菜单项不存在属于正常情况
            }

            return true;
        }

        public bool OnExit()
        {
            return true;
        }

        /// <summary>取（或创建）菜单表句柄。整个进程只创建一次，不 Dispose。</summary>
        private static Menu Menu()
        {
            if (_menu == null)
            {
                _menu = new Menu();
            }

            return _menu;
        }

        /// <summary>
        /// 注册「插入表格」菜单项。
        /// <para>
        /// 用最简重载 <c>AddMenuItem(text, actionName)</c>：命令 ID 交给 EPLAN 自动分配。
        /// 之前为了"修灰菜单"改成显式 commandId + 注册后自检 + 失败重试，
        /// 结果反而把菜单搞没了 —— 显式 ID 与 EPLAN 内部 ID 空间冲突时，
        /// 注册会"成功"但项不可见。回到最简写法是最稳的。
        /// </para>
        /// <para>
        /// <b>先删后加</b>：上一版用显式 commandId 注册过，旧项可能还留在 EPLAN 的菜单表里
        /// （ID 与新版不同，同名）。直接 Add 会因重复而失败，所以这里先无条件删一次
        /// （项不存在会抛异常，忽略即可），再加。
        /// </para>
        /// </summary>
        private static void RegisterInsertMenu()
        {
            try
            {
                Menu().RemoveMenuItem(InsertTableMenuText, InsertTableAction.ActionName);
            }
            catch
            {
                // 没有同名旧项属于正常情况，忽略
            }

            try
            {
                Menu().AddMenuItem(InsertTableMenuText, InsertTableAction.ActionName);
                DiagnosticLogger.Info("菜单已注册：" + InsertTableMenuText
                    + " → " + InsertTableAction.ActionName
                    + "（最简重载，commandId 由 EPLAN 分配）");
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("菜单注册失败：" + InsertTableMenuText
                    + " → " + ex.Message
                    + "。可绕过菜单直接执行动作名：" + InsertTableAction.ActionName);
            }
        }
    }
}
