using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace EasyExcelTool.Services
{
    /// <summary>
    /// 极简诊断日志。
    /// <para>
    /// 为什么需要它：EPLAN 插件运行在 EPLAN 宿主进程里，<c>MessageBox</c> 之外的输出
    /// （<c>Console</c>、<c>Debug</c>）在宿主中全部丢失，插件一抛异常就只剩"动作执行失败"
    /// 一句提示，完全无法定位问题。所有关键步骤都写日志文件，联调时只看一个文件即可。
    /// </para>
    /// <para>
    /// <b>只保留本次启动</b>：<see cref="BeginSession"/> 在插件初始化时把旧日志整个清空，
    /// 文件里只有当前这次 EPLAN 运行记录，翻日志不用再往下翻历史。
    /// 因此不需要按大小轮转（旧日志本来就不留），只保留 <c>MaxBytes</c> 作为
    /// 单次运行内的失控保护上限。
    /// </para>
    /// <para>
    /// 日志路径：<c>%APPDATA%\easyExcel\logs\easyExcel.log</c>。
    /// 目录不可写时自动降级为"不记录"，绝不因为写日志失败而影响插件主流程。
    /// </para>
    /// </summary>
    public static class DiagnosticLogger
    {
        private static readonly object Gate = new object();

        /// <summary>
        /// 会话开始前写入的记录（暂存）。
        /// <para>
        /// <b>为什么需要暂存</b>：EPLAN 先调 <c>IEplAction.OnRegister</c>（两个动作各写一行
        /// 「动作已登记：…」），之后才调 <c>IEplAddIn.OnInit</c>，而 <see cref="BeginSession"/>
        /// 会删掉整个日志文件。如果不暂存，动作登记这几行会被插件自己的初始化清掉，
        /// 日志里只剩菜单注册，"动作到底有没有被登记"这个关键判断就失去了依据。
        /// </para>
        /// <para>
        /// 暂存只发生在 <see cref="BeginSession"/> 之前，之后置为 <c>null</c>，写入直接落盘。
        /// </para>
        /// </summary>
        private static List<string> _pending = new List<string>();

        /// <summary>
        /// 单次运行内的日志上限（字节）。到达上限后停止写入，防止某个疯狂循环把磁盘写满。
        /// 因为每次启动都会清空日志，这个上限只对"本次运行"生效。
        /// </summary>
        private const long MaxBytes = 4L * 1024L * 1024L;

        /// <summary>超过上限后是否已停写，避免每条日志都去查文件大小。</summary>
        private static bool _full;

        private static readonly string LogDirectory;
        private static readonly string LogFilePath;

        static DiagnosticLogger()
        {
            try
            {
                LogDirectory = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "easyExcel",
                    "logs");
                Directory.CreateDirectory(LogDirectory);
                LogFilePath = Path.Combine(LogDirectory, "easyExcel.log");
            }
            catch
            {
                // 目录不可写（权限/策略限制）时不记录日志，但插件仍要能工作。
                LogDirectory = null;
                LogFilePath = null;
            }
        }

        /// <summary>日志文件完整路径；不可写时为 <c>null</c>。</summary>
        public static string LogPath
        {
            get { return LogFilePath; }
        }

        /// <summary>
        /// 日志目录；不可写时为 <c>null</c>。
        /// 需要把诊断用的附带文件（比如剪贴板原始 HTML）放到同一目录时用这个。
        /// </summary>
        public static string LogFolder
        {
            get { return LogDirectory; }
        }

        /// <summary>
        /// 开启本次运行的日志：清空上一次运行留下的内容。
        /// <para>
        /// 由 <c>AddIn.OnInit</c> 在插件加载时调用一次。清空失败（文件被占用等）
        /// 只降级为"继续往后追加"，不影响主流程。
        /// </para>
        /// <para>
        /// <b>暂存必须冲刷出来</b>：调用本方法之前写过的内容（主要是
        /// <c>IEplAction.OnRegister</c> 里的「动作已登记」）被删文件时一并没了，
        /// 所以先清空文件、再把暂存的行按原顺序补写回去。
        /// </para>
        /// </summary>
        public static void BeginSession()
        {
            if (LogFilePath == null)
            {
                return;
            }

            lock (Gate)
            {
                try
                {
                    if (File.Exists(LogFilePath))
                    {
                        File.Delete(LogFilePath);
                    }

                    // 旧版本按 4MB 轮转留下的 .1 文件也一并清掉，避免误导。
                    string backup = LogFilePath + ".1";
                    if (File.Exists(backup))
                    {
                        File.Delete(backup);
                    }

                    _full = false;
                }
                catch
                {
                    // 文件被别的进程占用时只能继续追加，不能因此让插件加载失败。
                }

                // 把会话开始前的记录补回去（清空文件不用重新判断大小，直接追加）。
                if (_pending != null && _pending.Count > 0)
                {
                    try
                    {
                        File.AppendAllText(LogFilePath, string.Concat(_pending), Encoding.UTF8);
                    }
                    catch
                    {
                        // 写不进去就放弃，不能因此让插件加载失败。
                    }
                }

                // 之后的写入一律直接落盘，不再暂存。
                _pending = null;
            }
        }

        /// <summary>写一条分节标题，用于把一次动作执行的内容与其他执行分隔开。</summary>
        public static void Section(string title)
        {
            Write("INFO", "===== " + title + " =====");
        }

        public static void Info(string message)
        {
            Write("INFO", message);
        }

        public static void Warn(string message)
        {
            Write("WARN", message);
        }

        public static void Error(string message)
        {
            Write("ERROR", message);
        }

        public static void Error(string message, Exception ex)
        {
            if (ex == null)
            {
                Write("ERROR", message);
                return;
            }

            Write("ERROR", message + Environment.NewLine + ex);
        }

        private static void Write(string level, string message)
        {
            if (LogFilePath == null)
            {
                return;
            }

            try
            {
                string line = string.Format(
                    "{0:yyyy-MM-dd HH:mm:ss.fff} [{1}] {2}{3}",
                    DateTime.Now,
                    level,
                    message,
                    Environment.NewLine);

                lock (Gate)
                {
                    // 会话还没开始（OnRegister 早于 OnInit）：先攒着，
                    // 等 BeginSession 清完文件再一起补写，否则这些行会被删掉。
                    if (_pending != null)
                    {
                        _pending.Add(line);
                        return;
                    }

                    if (_full)
                    {
                        return;
                    }

                    if (IsFull())
                    {
                        _full = true;
                        return;
                    }

                    File.AppendAllText(LogFilePath, line, Encoding.UTF8);
                }
            }
            catch
            {
                // 日志失败必须静默：宿主进程里的任何异常都会打断用户操作。
            }
        }

        /// <summary>本次运行的日志是否已到上限。只在持锁时调用。</summary>
        private static bool IsFull()
        {
            try
            {
                FileInfo info = new FileInfo(LogFilePath);
                return info.Exists && info.Length >= MaxBytes;
            }
            catch
            {
                // 查不到大小就当作没满，继续写。
                return false;
            }
        }
    }
}
