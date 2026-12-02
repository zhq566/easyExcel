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
    /// 正式菜单两项：
    /// <b>插入表格</b> → <see cref="InsertTableAction"/>，
    /// <b>编辑选中表格</b> → <see cref="EditTableAction"/>。
    /// </para>
    /// <para>
    /// 「编辑选中表格」<b>不再依赖隐藏元数据文字</b>。早期版本把表格模型序列化后
    /// 塞进一条隐藏文字，指望编辑时读回来；那条文字在 2.9.4 上会显形，在图纸上糊出
    /// <c>##EASYEXCEL##v1|H4sIAAAA…</c> 的乱码，该机制已整体删除。
    /// 现在的做法是<b>直接读选中的图元</b>，把线和文字反算回表格结构
    /// （<see cref="TableRecognizer"/>），因此图纸上不会有任何隐藏内容。
    /// </para>
    /// <para>
    /// 第 2 步用的「表格 API 探针」（<c>Probe/ApiProbeAction</c>）已完成使命，
    /// 源码保留在工程里便于日后回归验证，但<b>不再注册菜单</b>。
    /// </para>
    /// </summary>
    public class AddIn : IEplAddIn
    {
        private const string InsertTableMenuText = "插入表格";

        private const string EditTableMenuText = "编辑选中表格";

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
            RegisterMenu(InsertTableMenuText, InsertTableAction.ActionName);
            RegisterMenu(EditTableMenuText, EditTableAction.ActionName);

            DiagnosticLogger.Info("菜单注册完毕。若菜单项显示为灰色，说明 EPLAN 没有登记对应的动作："
                + "升级 DLL 后必须先在「工具 → API 附加模块」里卸载再重新加载本插件（否则新动作不会被登记），"
                + "也可以直接执行动作名 Action_EasyExcelInsertTable / Action_EasyExcelEditTable 验证动作是否存在。");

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

            try
            {
                Menu().RemoveMenuItem(EditTableMenuText, EditTableAction.ActionName);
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
        /// 注册一个「菜单文本 → 动作名」的菜单项。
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
        /// <para>
        /// 两个菜单项各自独立注册：一项失败不能拖累另一项，
        /// 所以 try/catch 放在方法内部而不是调用处。
        /// </para>
        /// </summary>
        private static void RegisterMenu(string menuText, string actionName)
        {
            try
            {
                Menu().RemoveMenuItem(menuText, actionName);
            }
            catch
            {
                // 没有同名旧项属于正常情况，忽略
            }

            try
            {
                Menu().AddMenuItem(menuText, actionName);
                DiagnosticLogger.Info("菜单已注册：" + menuText
                    + " → " + actionName
                    + "（最简重载，commandId 由 EPLAN 分配）");
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("菜单注册失败：" + menuText
                    + " → " + ex.Message
                    + "。可绕过菜单直接执行动作名：" + actionName);
            }
        }
    }
}
