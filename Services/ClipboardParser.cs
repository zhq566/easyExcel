using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using EasyExcelTool.Models;

namespace EasyExcelTool.Services
{
    /// <summary>剪贴板解析结果。</summary>
    public sealed class ClipboardParseResult
    {
        public ClipboardParseResult()
        {
            Message = string.Empty;
            Source = string.Empty;
        }

        /// <summary>解析出来的表格；失败为 null。</summary>
        public TableModel Table { get; set; }

        /// <summary>是否带合并单元格信息（只有 HTML 来源才可能有）。</summary>
        public bool HasMergeInfo { get; set; }

        /// <summary>"HTML" 或 "Text"，仅用于日志与提示。</summary>
        public string Source { get; set; }

        /// <summary>失败原因或提示。</summary>
        public string Message { get; set; }

        public bool Success
        {
            get { return Table != null; }
        }
    }

    /// <summary>
    /// 把 Excel 复制到剪贴板的内容解析成 TableModel。
    /// Excel 复制时同时写了多种格式，这里按可靠性排序取用：
    ///   1. "HTML Format"：唯一能拿到 rowspan / colspan（合并单元格）与原始列宽行高的来源；
    ///   2. 纯文本："单元格之间是 Tab，行之间是换行"，含 Tab/换行的单元格会被双引号包起来。
    /// 没有合并信息时合并列表为空，表格仍然可用。
    /// </summary>
    public static class ClipboardParser
    {
        /// <summary>1 pt = 25.4/72 mm</summary>
        private const double MillimetersPerPoint = 25.4 / 72.0;

        /// <summary>Excel 的 width/height 属性是像素，按 96 DPI 换算。</summary>
        private const double MillimetersPerPixel = 25.4 / 96.0;

        private const RegexOptions HtmlOptions = RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant;

        private static readonly Regex TableRegex = new Regex(@"<table[^>]*>(?<body>.*?)</table>", HtmlOptions);
        private static readonly Regex RowRegex = new Regex(@"<tr(?<attrs>[^>]*)>(?<body>.*?)</tr>", HtmlOptions);
        private static readonly Regex CellRegex = new Regex(@"<t[dh](?<attrs>[^>]*)>(?<body>.*?)</t[dh]>", HtmlOptions);
        // 注意不要写成 @"<col(?<attrs>[^>]*?)/?>"：那样 <colgroup> 也会被当成 <col>，
        // 白白多出一条列宽，导致列数对不上、Excel 的列宽被整体丢弃。
        // 这里强制 "<col" 后面必须是空白、">" 或 "/"，才能排除 colgroup。
        private static readonly Regex ColumnRegex = new Regex(@"<col(?<attrs>(?:\s[^>]*?)?)\s*/?>", HtmlOptions);
        private static readonly Regex AttributeRegex = new Regex(
            @"(?<name>[A-Za-z_][A-Za-z0-9_:-]*)\s*=\s*(?:""(?<value>[^""]*)""|'(?<value>[^']*)'|(?<value>[^\s>]+))",
            RegexOptions.CultureInvariant);

        private static readonly Regex StyleWidthRegex = new Regex(
            @"width\s*:\s*(?<value>[\d.]+)\s*(?<unit>pt|px|mm|cm|in)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex StyleHeightRegex = new Regex(
            @"height\s*:\s*(?<value>[\d.]+)\s*(?<unit>pt|px|mm|cm|in)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex LengthRegex = new Regex(
            @"^\s*(?<value>-?[\d.]+)\s*(?<unit>pt|px|mm|cm|in)?\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex WhitespaceRegex = new Regex(@"[\u00A0\u200B]", RegexOptions.CultureInvariant);

        // CF_HTML 头里的字节偏移：StartHTML / EndHTML。
        private static readonly Regex CfHtmlStartHtmlRegex = new Regex(
            @"StartHTML:\s*(?<value>\d+)", RegexOptions.CultureInvariant);

        private static readonly Regex CfHtmlEndHtmlRegex = new Regex(
            @"EndHTML:\s*(?<value>\d+)", RegexOptions.CultureInvariant);

        // Excel 对「跨列居中」的合并区根本不写 colspan：锚点格带 text-align:center-across，
        // 被覆盖的格子填空白且 border-left:none。合并只能从这两条线索反推。
        private static readonly Regex CenterAcrossRuleRegex = new Regex(
            @"\.(?<name>[A-Za-z0-9_-]+)\s*\{[^}]*text-align\s*:\s*center-across",
            HtmlOptions | RegexOptions.Singleline);

        private static readonly Regex InlineCenterAcrossRegex = new Regex(
            @"text-align\s*:\s*center-across",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        #region 入口

        /// <summary>
        /// 从系统剪贴板解析表格。
        /// 必须在 STA 线程调用（WinForms UI 线程满足要求）。
        /// </summary>
        public static ClipboardParseResult ParseFromClipboard()
        {
            ClipboardParseResult result = new ClipboardParseResult();

            string html = null;
            string text = null;
            string htmlProblem = null;
            bool encodingSuspect = false;

            try
            {
                DiagnosticLogger.Info("剪贴板可用格式：" + DescribeClipboardFormats());

                // 纯文本一定要读：它既是 HTML 失败时的兜底，也是 HTML 文字乱码时的对照。
                if (Clipboard.ContainsText())
                {
                    try
                    {
                        text = Clipboard.GetText();
                    }
                    catch (Exception ex)
                    {
                        DiagnosticLogger.Error("读取剪贴板纯文本失败", ex);
                    }
                }

                if (Clipboard.ContainsData(DataFormats.Html))
                {
                    string diagnostic;
                    html = ReadClipboardHtml(out diagnostic, out encodingSuspect);
                    DiagnosticLogger.Info("剪贴板 HTML 读取：" + diagnostic
                        + (encodingSuspect ? "【编码可疑】" : string.Empty));

                    if (string.IsNullOrEmpty(html))
                    {
                        htmlProblem = "HTML 格式读出来是空的（" + diagnostic + "）";
                    }
                    else
                    {
                        // 每次粘贴都留一份原文：合并单元格有没有还原，只能对着真实结构看。
                        DumpHtmlForDiagnosis(html);
                    }
                }
                else
                {
                    htmlProblem = "剪贴板里没有 HTML 格式";
                }
            }
            catch (Exception ex)
            {
                // 剪贴板被别的进程占用时会抛 ExternalException。
                result.Message = "读取剪贴板失败：" + ex.Message;
                DiagnosticLogger.Error("读取剪贴板失败", ex);
                return result;
            }

            if (!string.IsNullOrEmpty(html))
            {
                ClipboardParseResult fromHtml = ParseHtml(html);
                if (fromHtml.Success)
                {
                    // 编码可疑时以纯文本为准：UnicodeText 是 UTF-16，永远不会乱码。
                    CrossCheckPlainText(fromHtml.Table, text, encodingSuspect);

                    DiagnosticLogger.Info(string.Format(
                        "剪贴板解析成功（HTML）：{0}行 x {1}列，合并 {2} 处",
                        fromHtml.Table.RowCount,
                        fromHtml.Table.ColumnCount,
                        fromHtml.Table.Merges.Count));
                    return fromHtml;
                }

                htmlProblem = fromHtml.Message;
                result.Message = fromHtml.Message;

                // 以前这里只把消息塞进 result，不写日志，
                // 于是"合并单元格丢了"在运行日志里完全看不出来。
                DiagnosticLogger.Warn("HTML 解析失败，改用纯文本（合并信息会丢失）：" + fromHtml.Message);
            }
            else if (!string.IsNullOrEmpty(htmlProblem))
            {
                DiagnosticLogger.Warn("没有可用的 HTML：" + htmlProblem + "，改用纯文本（合并信息会丢失）");
            }

            if (!string.IsNullOrEmpty(text))
            {
                ClipboardParseResult fromText = ParseText(text);
                if (fromText.Success)
                {
                    DiagnosticLogger.Info(string.Format(
                        "剪贴板解析成功（纯文本）：{0}行 x {1}列（无合并信息）",
                        fromText.Table.RowCount,
                        fromText.Table.ColumnCount));

                    if (!string.IsNullOrEmpty(htmlProblem))
                    {
                        fromText.Message =
                            "HTML 解析未成功（" + htmlProblem + "），已按纯文本导入，合并单元格无法还原。";
                    }

                    return fromText;
                }
            }

            if (string.IsNullOrEmpty(result.Message))
            {
                result.Message = "剪贴板里没有表格数据。请先在 Excel 里选中区域并按 Ctrl+C。";
            }

            return result;
        }

        /// <summary>
        /// 把 "HTML Format" 从剪贴板里取成字符串。
        ///
        /// 关键点：Excel 写进剪贴板的 CF_HTML 是 <b>UTF-8 字节</b>，
        /// 而 .NET Framework 的 <c>Clipboard.GetData(DataFormats.Html)</c> 返回 string 时，
        /// 是按系统 ANSI 代码页（中文系统即 GBK）解出来的，中文于是整篇乱码。
        /// 所以这里优先自己拿 HGLOBAL 的原始字节、按 UTF-8 解；
        /// 拿不到字节时，把 GetData 给的 string 用 ANSI 转回字节再按 UTF-8 解一次。
        /// </summary>
        private static string ReadClipboardHtml(out string diagnostic, out bool encodingSuspect)
        {
            diagnostic = string.Empty;
            encodingSuspect = false;

            string note;
            byte[] raw = TryReadHtmlBytes(out note);

            if (raw != null && raw.Length > 0)
            {
                byte[] document = SliceCfHtmlDocument(raw);
                string decoded = DecodeHtmlBytes(document, ref encodingSuspect);
                diagnostic = "原始字节 " + raw.Length + " → 字符 " + decoded.Length
                    + (encodingSuspect ? "（编码可疑）" : "（UTF-8）");
                return decoded;
            }

            diagnostic = "原始字节读取失败（" + note + "），改用 GetData";

            object data = Clipboard.GetData(DataFormats.Html);
            if (data == null)
            {
                diagnostic += "，GetData 返回 null";
                return null;
            }

            if (data is string)
            {
                string direct = (string)data;

                // 这个 string 是按 ANSI 解出来的，转回字节就能还原 Excel 原本的 UTF-8。
                byte[] repaired = null;
                try
                {
                    repaired = Encoding.Default.GetBytes(direct);
                }
                catch (Exception)
                {
                }

                if (repaired != null && repaired.Length > 0)
                {
                    bool suspect = false;
                    string text = DecodeHtmlBytes(SliceCfHtmlDocument(repaired), ref suspect);
                    if (!suspect && !string.IsNullOrEmpty(text))
                    {
                        diagnostic += "，string " + direct.Length + " → 字节 " + repaired.Length
                            + " → 字符 " + text.Length;
                        return text;
                    }
                }

                encodingSuspect = true;
                diagnostic += "，string " + direct.Length + " 字符（无法纠正编码，中文可能乱码）";
                return direct;
            }

            byte[] bytes = null;

            MemoryStream stream = data as MemoryStream;
            if (stream != null)
            {
                try
                {
                    if (stream.CanSeek)
                    {
                        stream.Position = 0;
                    }
                }
                catch (Exception)
                {
                    // 某些流不允许 seek，ToArray 不依赖当前位置，忽略即可。
                }

                try
                {
                    bytes = stream.ToArray();
                }
                catch (Exception ex)
                {
                    diagnostic += "，MemoryStream 读取失败：" + ex.Message;
                    return null;
                }
            }
            else
            {
                bytes = data as byte[];
            }

            if (bytes == null)
            {
                diagnostic += "，未知返回类型 " + data.GetType().FullName;
                return null;
            }

            if (bytes.Length == 0)
            {
                diagnostic += "，字节数为 0";
                return null;
            }

            string fallback = DecodeHtmlBytes(SliceCfHtmlDocument(bytes), ref encodingSuspect);
            diagnostic += "，字节 " + bytes.Length + " → 字符 " + fallback.Length;
            return fallback;
        }

        /// <summary>
        /// 直接按 Win32 剪贴板读 "HTML Format" 的原始字节。
        /// 剪贴板可能被别的程序短暂占用，所以重试几次。
        /// </summary>
        private static byte[] TryReadHtmlBytes(out string note)
        {
            note = null;

            uint format = RegisterClipboardFormat("HTML Format");
            if (format == 0)
            {
                note = "RegisterClipboardFormat 失败";
                return null;
            }

            for (int attempt = 0; attempt < 5; attempt++)
            {
                if (!OpenClipboard(IntPtr.Zero))
                {
                    note = "OpenClipboard 失败，Win32 错误 " + Marshal.GetLastWin32Error();
                    System.Threading.Thread.Sleep(20);
                    continue;
                }

                try
                {
                    IntPtr handle = GetClipboardData(format);
                    if (handle == IntPtr.Zero)
                    {
                        note = "GetClipboardData 返回 0";
                        return null;
                    }

                    IntPtr pointer = GlobalLock(handle);
                    if (pointer == IntPtr.Zero)
                    {
                        note = "GlobalLock 失败";
                        return null;
                    }

                    try
                    {
                        long size = (long)GlobalSize(handle).ToUInt64();
                        if (size <= 0 || size > 32L * 1024L * 1024L)
                        {
                            note = "GlobalSize 异常：" + size;
                            return null;
                        }

                        byte[] bytes = new byte[(int)size];
                        Marshal.Copy(pointer, bytes, 0, (int)size);
                        return bytes;
                    }
                    finally
                    {
                        GlobalUnlock(handle);
                    }
                }
                finally
                {
                    CloseClipboard();
                }
            }

            return null;
        }

        /// <summary>
        /// CF_HTML 头是几行纯 ASCII：Version / StartHTML / EndHTML / StartFragment / EndFragment，
        /// 偏移量都是**字节**偏移，所以直接在字节数组上切最准。
        /// 这里故意用 StartHTML / EndHTML（整个文档）而不是 StartFragment / EndFragment：
        /// Excel 的 StartFragment 标记落在 <table ...> 开始标签内部，
        /// 按片段切会把 <table> 自己切掉（上一轮就是栽在这里）。
        /// </summary>
        private static byte[] SliceCfHtmlDocument(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0)
            {
                return bytes;
            }

            int headerLength = Math.Min(bytes.Length, 1024);
            string header = Encoding.ASCII.GetString(bytes, 0, headerLength);

            int start = ReadCfHtmlOffset(header, CfHtmlStartHtmlRegex);
            int end = ReadCfHtmlOffset(header, CfHtmlEndHtmlRegex);

            if (start > 0 && end > start && end <= bytes.Length)
            {
                byte[] document = new byte[end - start];
                Array.Copy(bytes, start, document, 0, document.Length);
                return TrimTrailingZeros(document);
            }

            return TrimTrailingZeros(bytes);
        }

        private static int ReadCfHtmlOffset(string header, Regex pattern)
        {
            Match match = pattern.Match(header);
            if (!match.Success)
            {
                return -1;
            }

            int value;
            if (!int.TryParse(match.Groups["value"].Value, NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out value))
            {
                return -1;
            }

            return value;
        }

        private static byte[] TrimTrailingZeros(byte[] bytes)
        {
            int length = bytes.Length;
            while (length > 0 && bytes[length - 1] == 0)
            {
                length--;
            }

            if (length == bytes.Length)
            {
                return bytes;
            }

            byte[] result = new byte[length];
            Array.Copy(bytes, result, length);
            return result;
        }

        /// <summary>
        /// 字节转字符串：Excel 的 CF_HTML 是 UTF-8。
        /// 解出替换字符说明不是 UTF-8，再按系统代码页试一次；
        /// 两种都脏就把 <paramref name="suspect"/> 置为 true，交给纯文本兜底。
        /// </summary>
        private static string DecodeHtmlBytes(byte[] bytes, ref bool suspect)
        {
            if (bytes == null || bytes.Length == 0)
            {
                return string.Empty;
            }

            string utf8 = Encoding.UTF8.GetString(bytes);
            if (!IsGarbled(utf8))
            {
                return utf8;
            }

            string ansi = Encoding.Default.GetString(bytes);
            if (!IsGarbled(ansi))
            {
                return ansi;
            }

            suspect = true;
            return utf8;
        }

        private static bool IsGarbled(string text)
        {
            return !string.IsNullOrEmpty(text) && text.IndexOf('\uFFFD') >= 0;
        }

        /// <summary>
        /// HTML 与纯文本逐格对照。
        /// 纯文本（UnicodeText）是 UTF-16，中文永远不会乱码，
        /// 所以一旦两边文字大面积对不上，就说明 HTML 那一侧解码错了：
        /// 这时改用纯文本的文字，合并与行列尺寸仍然保留 HTML 的。
        /// </summary>
        private static void CrossCheckPlainText(TableModel table, string plainText, bool encodingSuspect)
        {
            if (table == null || string.IsNullOrEmpty(plainText))
            {
                return;
            }

            List<List<string>> grid = ParseDelimitedText(plainText);
            while (grid.Count > 0 && IsEmptyRow(grid[grid.Count - 1]))
            {
                grid.RemoveAt(grid.Count - 1);
            }

            if (grid.Count != table.RowCount)
            {
                DiagnosticLogger.Info("HTML 与纯文本行数不一致（" + table.RowCount + " / " + grid.Count
                    + "），跳过文字对照。");
                return;
            }

            int compared = 0;
            int mismatch = 0;

            for (int r = 0; r < table.RowCount; r++)
            {
                TableRow row = table.Rows[r];
                if (row == null || row.Cells == null)
                {
                    continue;
                }

                for (int c = 0; c < row.Cells.Count; c++)
                {
                    string plainValue = c < grid[r].Count ? (grid[r][c] ?? string.Empty) : string.Empty;
                    compared++;

                    if (!SameText(row.Cells[c].Text, plainValue))
                    {
                        mismatch++;
                    }
                }
            }

            if (compared == 0)
            {
                return;
            }

            if (mismatch == 0)
            {
                DiagnosticLogger.Info("HTML 与纯文本逐格一致（" + compared + " 格）。");
                return;
            }

            if (!encodingSuspect && mismatch * 2 < compared)
            {
                DiagnosticLogger.Warn("HTML 与纯文本有 " + mismatch + "/" + compared
                    + " 格不同，判定为格式差异，保留 HTML 文字。");
                return;
            }

            int replaced = 0;

            for (int r = 0; r < table.RowCount; r++)
            {
                TableRow row = table.Rows[r];
                if (row == null || row.Cells == null)
                {
                    continue;
                }

                for (int c = 0; c < row.Cells.Count; c++)
                {
                    string plainValue = c < grid[r].Count ? (grid[r][c] ?? string.Empty) : string.Empty;
                    if (string.IsNullOrEmpty(plainValue))
                    {
                        continue;
                    }

                    if (!SameText(row.Cells[c].Text, plainValue))
                    {
                        row.Cells[c].Text = plainValue;
                        replaced++;
                    }
                }
            }

            DiagnosticLogger.Warn("HTML 文字疑似编码错误，已用纯文本文字替换 " + replaced
                + " 格（合并与尺寸仍用 HTML）。");
        }

        private static bool SameText(string left, string right)
        {
            return string.Equals(NormalizeForCompare(left), NormalizeForCompare(right), StringComparison.Ordinal);
        }

        private static string NormalizeForCompare(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }

            string normalized = value.Replace("\r\n", "\n").Replace('\r', '\n').Replace('\u00A0', ' ');
            return normalized.Trim();
        }

        /// <summary>把剪贴板里可用的格式名串成一行，方便排查"为什么没读到 HTML"。</summary>
        private static string DescribeClipboardFormats()
        {
            try
            {
                IDataObject data = Clipboard.GetDataObject();
                if (data == null)
                {
                    return "（读不到 IDataObject）";
                }

                string[] formats = data.GetFormats(false);
                if (formats == null || formats.Length == 0)
                {
                    return "（无）";
                }

                return string.Join("、", formats);
            }
            catch (Exception ex)
            {
                return "（读取格式列表失败：" + ex.Message + "）";
            }
        }

        #endregion

        #region HTML 解析

        /// <summary>解析 Excel 写入的 "HTML Format"。</summary>
        public static ClipboardParseResult ParseHtml(string html)
        {
            ClipboardParseResult result = new ClipboardParseResult();
            result.Source = "HTML";

            if (string.IsNullOrEmpty(html))
            {
                result.Message = "剪贴板 HTML 内容为空。";
                return result;
            }

            string tableBody = ExtractTableBody(html, out string tableProblem);
            if (string.IsNullOrEmpty(tableBody))
            {
                result.Message = tableProblem;
                DumpHtmlForDiagnosis(html);
                return result;
            }

            // <col> 要在 <tr> 之前取；Excel 通常写成 <colgroup><col width=64>...</colgroup>
            List<double> columnWidths = ParseColumnWidths(tableBody);

            List<List<string>> grid = new List<List<string>>();
            List<List<bool>> occupied = new List<List<bool>>();
            List<double> rowHeights = new List<double>();
            List<MergeRegion> merges = new List<MergeRegion>();

            HashSet<string> centerAcrossClasses = ParseCenterAcrossClasses(html);
            int centerAcrossCells = 0;
            int centerAcrossMerges = 0;

            int rowIndex = 0;

            foreach (Match rowMatch in RowRegex.Matches(tableBody))
            {
                string rowAttrs = rowMatch.Groups["attrs"].Value;
                string rowBody = rowMatch.Groups["body"].Value;

                EnsureRow(grid, occupied, rowIndex);

                rowHeights.Add(ParseRowHeight(rowAttrs));

                int column = 0;
                int crossStart = -1;
                bool crossAnchorHasText = false;

                // 「跨列居中」的合并区只能靠「锚点带文字 + 后续格子为空」反推。
                // 遇到显式 span、普通格子或另一段跨列居中，就把当前这段收掉。
                Action<int> closeCross = delegate(int endColumn)
                {
                    if (crossStart >= 0 && crossAnchorHasText && endColumn - crossStart > 1)
                    {
                        merges.Add(new MergeRegion(rowIndex, crossStart, 1, endColumn - crossStart));
                        centerAcrossMerges++;
                    }

                    crossStart = -1;
                    crossAnchorHasText = false;
                };

                foreach (Match cellMatch in CellRegex.Matches(rowBody))
                {
                    string cellAttrs = cellMatch.Groups["attrs"].Value;
                    string cellBody = cellMatch.Groups["body"].Value;

                    // 跳过被上面的 rowspan 占掉的格子。
                    while (IsOccupied(occupied, rowIndex, column))
                    {
                        column++;
                    }

                    int rowSpan = Math.Max(1, ParseIntAttribute(cellAttrs, "rowspan", 1));
                    int columnSpan = Math.Max(1, ParseIntAttribute(cellAttrs, "colspan", 1));

                    // 如果 colspan 越界（少见的畸形 HTML），裁到实际可用的宽度。
                    if (column + columnSpan - 1 >= grid[rowIndex].Count)
                    {
                        ColumnSpanEnsure(grid, occupied, column + columnSpan);
                    }

                    string text = ExtractCellText(cellBody);
                    bool explicitSpan = rowSpan > 1 || columnSpan > 1;
                    bool centerAcross = !explicitSpan && IsCenterAcrossCell(cellAttrs, centerAcrossClasses);

                    SetCellText(grid, occupied, rowIndex, column, rowSpan, columnSpan, text);

                    if (explicitSpan)
                    {
                        closeCross(column);
                        merges.Add(new MergeRegion(rowIndex, column, rowSpan, columnSpan));
                    }
                    else if (centerAcross)
                    {
                        centerAcrossCells++;

                        // 后面那些被覆盖的格子是空的：继续并进当前合并区。
                        if (crossStart >= 0 && crossAnchorHasText && text.Length == 0)
                        {
                            // 什么都不用做。
                        }
                        else
                        {
                            closeCross(column);
                            crossStart = column;
                            crossAnchorHasText = text.Length > 0;
                        }
                    }
                    else
                    {
                        closeCross(column);
                    }

                    column += columnSpan;
                }

                closeCross(column);

                rowIndex++;
            }

            if (rowIndex == 0)
            {
                result.Message = "剪贴板 HTML 里没有找到 <tr>。";
                DumpHtmlForDiagnosis(html);
                return result;
            }

            if (centerAcrossCells > 0)
            {
                DiagnosticLogger.Info(string.Format(
                    "跨列居中（center-across）单元格 {0} 格，反推合并 {1} 处。",
                    centerAcrossCells,
                    centerAcrossMerges));
            }

            LogHtmlStructure(tableBody, rowIndex, merges.Count, grid);

            int columnCount = 0;
            for (int r = 0; r < grid.Count; r++)
            {
                if (grid[r].Count > columnCount)
                {
                    columnCount = grid[r].Count;
                }
            }

            if (columnCount == 0)
            {
                result.Message = "剪贴板 HTML 里没有找到单元格。";
                return result;
            }

            TableModel model = BuildModel(grid, rowHeights, columnWidths, merges);
            if (model == null)
            {
                result.Message = "从剪贴板 HTML 构建表格失败。";
                return result;
            }

            result.Table = model;
            result.HasMergeInfo = model.Merges.Count > 0;
            return result;
        }

        /// <summary>
        /// 把表体的关键结构写进日志：合并到底有没有出现在 HTML 里，
        /// 只看"合并 0 处"这一个结果永远判断不出来。
        /// 顺带记前几个格子的文字，中文是不是乱码一眼就能看出来。
        /// </summary>
        private static void LogHtmlStructure(
            string tableBody,
            int rowCount,
            int mergeCount,
            List<List<string>> grid)
        {
            if (string.IsNullOrEmpty(tableBody) || grid == null)
            {
                return;
            }

            int columnCount = 0;
            for (int r = 0; r < grid.Count; r++)
            {
                if (grid[r].Count > columnCount)
                {
                    columnCount = grid[r].Count;
                }
            }

            int colspanCount = Regex.Matches(tableBody, @"colspan\s*=", HtmlOptions).Count;
            int rowspanCount = Regex.Matches(tableBody, @"rowspan\s*=", HtmlOptions).Count;

            DiagnosticLogger.Info(string.Format(
                "HTML 表体结构：{0} 行 x {1} 列，colspan 出现 {2} 次，rowspan 出现 {3} 次，合并 {4} 处",
                rowCount,
                columnCount,
                colspanCount,
                rowspanCount,
                mergeCount));

            StringBuilder sample = new StringBuilder();
            int taken = 0;

            for (int r = 0; r < grid.Count && taken < 6; r++)
            {
                for (int c = 0; c < grid[r].Count && taken < 6; c++)
                {
                    string value = grid[r][c];
                    if (string.IsNullOrEmpty(value))
                    {
                        continue;
                    }

                    if (taken > 0)
                    {
                        sample.Append(" | ");
                    }

                    sample.Append('[').Append(r + 1).Append(',').Append(c + 1).Append(']');
                    sample.Append(value.Length > 20 ? value.Substring(0, 20) + "…" : value);
                    taken++;
                }
            }

            if (taken > 0)
            {
                DiagnosticLogger.Info("HTML 前几个单元格：" + sample);
            }
        }

        /// <summary>
        /// 找出 <see cref="CenterAcrossRuleRegex"/> 里定义了 text-align:center-across 的类名。
        /// 但这里有个坑：如果这个类在表体里被大量复用，就不能把所有用它的格子都当锚点，
        /// 否则会推出一堆假合并。所以除了类名，还要看格子自己有没有内容。
        /// </summary>
        private static HashSet<string> ParseCenterAcrossClasses(string html)
        {
            HashSet<string> classes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (string.IsNullOrEmpty(html))
            {
                return classes;
            }

            foreach (Match match in CenterAcrossRuleRegex.Matches(html))
            {
                string name = match.Groups["name"].Value;
                if (!string.IsNullOrEmpty(name))
                {
                    classes.Add(name);
                }
            }

            return classes;
        }

        /// <summary>
        /// 判断一个 td 是否属于「跨列居中」样式：要么 class 在 center-across 的类表里，
        /// 要么 style 里直接写了 text-align:center-across。
        /// </summary>
        private static bool IsCenterAcrossCell(string cellAttrs, HashSet<string> centerAcrossClasses)
        {
            if (string.IsNullOrEmpty(cellAttrs))
            {
                return false;
            }

            if (InlineCenterAcrossRegex.IsMatch(cellAttrs))
            {
                return true;
            }

            if (centerAcrossClasses == null || centerAcrossClasses.Count == 0)
            {
                return false;
            }

            // class="xl66" 或 class="xl65 xl66" 都可能。
            Match classMatch = Regex.Match(cellAttrs, @"class\s*=\s*(?:""(?<value>[^""]*)""|'(?<value>[^']*)'|(?<value>[^\s>]+))", HtmlOptions);
            if (!classMatch.Success)
            {
                return false;
            }

            string[] names = classMatch.Groups["value"].Value.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < names.Length; i++)
            {
                if (centerAcrossClasses.Contains(names[i]))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// 取出 <table> 里的内容（表体）。
        ///
        /// Excel 的 CF_HTML 长这样：
        ///   <table border=0 ...>
        ///   <!--StartFragment-->
        ///    <col ...><tr>...</tr>
        ///   <!--EndFragment-->
        ///   </table>
        /// StartFragment 标记落在 <table> 开始标签的**内部**，
        /// 所以"先截片段再找 <table>"必然找不到，只能先在整段 HTML 里找。
        /// 三步兜底：整段 HTML 找 table → 片段里找 table → 片段本身就是表体。
        /// </summary>
        private static string ExtractTableBody(string html, out string problem)
        {
            problem = null;

            // 第一步：在完整 HTML 里找 <table>。这是 Excel 的正常路径。
            Match tableMatch = TableRegex.Match(html);
            if (tableMatch.Success)
            {
                return tableMatch.Groups["body"].Value;
            }

            // 第二步：有些来源（比如网页）在一整篇 HTML 里有多个无关的 table，
            // 但正文片段是干净的，优先用片段里的那个。
            string fragment = ExtractHtmlFragment(html);

            tableMatch = TableRegex.Match(fragment);
            if (tableMatch.Success)
            {
                return tableMatch.Groups["body"].Value;
            }

            // 第三步：片段里只有 <col> / <tr>，没有 <table> 包裹 —— 它本身就是表体。
            if (RowRegex.IsMatch(fragment))
            {
                DiagnosticLogger.Info("剪贴板 HTML 片段里没有 <table>，按表体直接解析。");
                return fragment;
            }

            if (RowRegex.IsMatch(html))
            {
                DiagnosticLogger.Info("剪贴板 HTML 里没有 <table>，按整段 HTML 的表体解析。");
                return html;
            }

            problem = "剪贴板 HTML 里既没有 <table> 也没有 <tr>。";
            return null;
        }

        /// <summary>
        /// 从完整的 HTML Format 里截出片段。
        /// Excel 写的是 CF_HTML 格式，正文夹在 StartFragment / EndFragment 注释之间，
        /// 注释前面还有一大段 <style>，不截掉会拖慢解析。
        /// </summary>
        private static string ExtractHtmlFragment(string html)
        {
            const string startMarker = "<!--StartFragment-->";
            const string endMarker = "<!--EndFragment-->";

            int start = html.IndexOf(startMarker, StringComparison.OrdinalIgnoreCase);
            int end = html.IndexOf(endMarker, StringComparison.OrdinalIgnoreCase);

            if (start >= 0 && end > start)
            {
                return html.Substring(start + startMarker.Length, end - start - startMarker.Length);
            }

            return html;
        }

        /// <summary>
        /// 把这次粘贴的 HTML 原样落到日志目录。
        /// 现在每次粘贴都会写（不再只在失败时写）：合并单元格到底有没有还原，
        /// 只有对着真实结构才判断得出来，"合并 0 处"这一个结果没有信息量。只保留最后一次。
        /// </summary>
        private static void DumpHtmlForDiagnosis(string html)
        {
            if (string.IsNullOrEmpty(html))
            {
                return;
            }

            string folder = DiagnosticLogger.LogFolder;
            if (string.IsNullOrEmpty(folder))
            {
                return;
            }

            try
            {
                string path = Path.Combine(folder, "clipboard_last.html");
                File.WriteAllText(path, html, Encoding.UTF8);
                DiagnosticLogger.Info("本次剪贴板 HTML 已保存：" + path + "（" + html.Length + " 字符）");
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("保存原始 HTML 失败", ex);
            }
        }

        /// <summary>读取 <col width=..> 的列宽（mm）。拿不到就返回空列表。</summary>
        private static List<double> ParseColumnWidths(string tableBody)
        {
            List<double> widths = new List<double>();

            foreach (Match colMatch in ColumnRegex.Matches(tableBody))
            {
                string attrs = colMatch.Groups["attrs"].Value;

                // Excel 常用 <col width=64 span=4 style='width:48pt'> 一次描述多列，
                // 忽略 span 会让列宽条数少于实际列数，BuildModel 于是把整批列宽丢掉。
                int span = Math.Max(1, ParseIntAttribute(attrs, "span", 1));

                double width = ParseWidthFromAttributes(attrs);
                if (width <= 0.0)
                {
                    width = TableModel.DefaultColumnWidth;
                }

                for (int i = 0; i < span; i++)
                {
                    widths.Add(width);
                }
            }

            return widths;
        }

        /// <summary>行高优先取 style 里的 height:xxpt，其次取 height 属性（像素）。</summary>
        private static double ParseRowHeight(string rowAttrs)
        {
            if (string.IsNullOrEmpty(rowAttrs))
            {
                return TableModel.DefaultRowHeight;
            }

            Match styleMatch = StyleHeightRegex.Match(rowAttrs);
            if (styleMatch.Success)
            {
                double mm = ToMillimeters(styleMatch.Groups["value"].Value, styleMatch.Groups["unit"].Value);
                if (mm > 0.0)
                {
                    return mm;
                }
            }

            Dictionary<string, string> attributes = ParseAttributes(rowAttrs);
            string height;
            if (attributes.TryGetValue("height", out height))
            {
                double mm = ToMillimeters(height, null);
                if (mm > 0.0)
                {
                    return mm;
                }
            }

            return TableModel.DefaultRowHeight;
        }

        private static double ParseWidthFromAttributes(string colAttrs)
        {
            if (string.IsNullOrEmpty(colAttrs))
            {
                return 0.0;
            }

            Match styleMatch = StyleWidthRegex.Match(colAttrs);
            if (styleMatch.Success)
            {
                double mm = ToMillimeters(styleMatch.Groups["value"].Value, styleMatch.Groups["unit"].Value);
                if (mm > 0.0)
                {
                    return mm;
                }
            }

            Dictionary<string, string> attributes = ParseAttributes(colAttrs);
            string width;
            if (attributes.TryGetValue("width", out width))
            {
                // Excel 的 width 属性没有单位，按像素算。
                double mm = ToMillimeters(width, null);
                if (mm > 0.0)
                {
                    return mm;
                }
            }

            return 0.0;
        }

        /// <summary>"64" / "48pt" / "1.2cm" → mm。元单位缺省按像素。</summary>
        private static double ToMillimeters(string rawValue, string rawUnit)
        {
            if (string.IsNullOrEmpty(rawValue))
            {
                return 0.0;
            }

            double value;
            if (!double.TryParse(rawValue.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out value))
            {
                return 0.0;
            }

            if (value <= 0.0)
            {
                return 0.0;
            }

            string unit = (rawUnit ?? string.Empty).Trim().ToLowerInvariant();
            switch (unit)
            {
                case "pt":
                    return ClampWidth(value * MillimetersPerPoint);
                case "mm":
                    return ClampWidth(value);
                case "cm":
                    return ClampWidth(value * 10.0);
                case "in":
                    return ClampWidth(value * 25.4);
                case "px":
                default:
                    return ClampWidth(value * MillimetersPerPixel);
            }
        }

        /// <summary>单元格字号（mm）：优先用样式里的实测值，取不到就按 EPLAN 默认 3.5。</summary>
        private static double RowFontHeight(TableStyle style)
        {
            if (style == null || style.FontHeight <= 0.0)
            {
                return 3.5;
            }

            return style.FontHeight;
        }

        /// <summary>
        /// 行高下限 = 字号 × 2 + 边距 × 2。
        /// <para>
        /// 系数 2 的依据：EPLAN 里 3.5mm 的字实际占的高度（含行距）约是字号的两倍，
        /// 再加 <see cref="TableStyle.TextMargin"/> 的上下留白，才算不顶格。
        /// 按默认 3.5mm 字号、1.0mm 边距算得 9.0mm，
        /// 比 Excel 常见的 13.8pt（≈4.87mm）宽松得多 —— 这正是原先用默认
        /// <see cref="TableModel.DefaultRowHeight"/>=8.0mm 时看着协调的原因。
        /// </para>
        /// </summary>
        private static double MinimumRowHeightFor(TableStyle style)
        {
            double fontHeight = RowFontHeight(style);
            double margin = (style == null || style.TextMargin < 0.0) ? 1.0 : style.TextMargin;
            return fontHeight * 2.0 + margin * 2.0;
        }

        private static double MinimumOf(List<double> values)
        {
            double min = double.MaxValue;
            bool any = false;

            for (int i = 0; i < values.Count; i++)
            {
                if (values[i] > 0.0 && values[i] < min)
                {
                    min = values[i];
                    any = true;
                }
            }

            return any ? min : 0.0;
        }

        /// <summary>Excel 里的宽度差异可能极大（空列宽 0、缩进列很宽），裁到合理区间。</summary>
        private static double ClampWidth(double millimeters)
        {
            const double min = 2.0;
            const double max = 500.0;

            if (millimeters < min)
            {
                return min;
            }

            if (millimeters > max)
            {
                return max;
            }

            return millimeters;
        }

        #endregion

        #region 纯文本（TSV）解析

        /// <summary>解析纯文本表格：Tab 分隔列、换行分隔行，支持 Excel 的双引号转义。</summary>
        public static ClipboardParseResult ParseText(string text)
        {
            ClipboardParseResult result = new ClipboardParseResult();
            result.Source = "Text";

            if (string.IsNullOrEmpty(text))
            {
                result.Message = "剪贴板纯文本为空。";
                return result;
            }

            List<List<string>> grid = ParseDelimitedText(text);
            if (grid.Count == 0)
            {
                result.Message = "剪贴板纯文本里没有可识别的行。";
                return result;
            }

            // 丢掉末尾因为结尾换行产生的空行。
            while (grid.Count > 0 && IsEmptyRow(grid[grid.Count - 1]))
            {
                grid.RemoveAt(grid.Count - 1);
            }

            if (grid.Count == 0)
            {
                result.Message = "剪贴板纯文本里没有内容。";
                return result;
            }

            List<double> rowHeights = new List<double>();
            for (int r = 0; r < grid.Count; r++)
            {
                rowHeights.Add(TableModel.DefaultRowHeight);
            }

            TableModel model = BuildModel(grid, rowHeights, new List<double>(), new List<MergeRegion>());
            if (model == null)
            {
                result.Message = "从剪贴板文本构建表格失败。";
                return result;
            }

            result.Table = model;
            result.HasMergeInfo = false;
            return result;
        }

        /// <summary>
        /// Excel 复制成纯文本时，含 Tab / 换行 / 引号的单元格会被双引号包住，
        /// 内部的引号写成两个连续引号。这里用状态机还原，
        /// 比正则更容易处理跨行的字段。
        /// </summary>
        private static List<List<string>> ParseDelimitedText(string text)
        {
            List<List<string>> rows = new List<List<string>>();
            List<string> currentRow = new List<string>();
            StringBuilder field = new StringBuilder();
            bool inQuotes = false;
            bool anyContent = false;

            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];

                if (inQuotes)
                {
                    if (ch == '"')
                    {
                        if (i + 1 < text.Length && text[i + 1] == '"')
                        {
                            field.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        field.Append(ch);
                    }

                    continue;
                }

                if (ch == '"')
                {
                    inQuotes = true;
                    anyContent = true;
                    continue;
                }

                if (ch == '\t')
                {
                    currentRow.Add(field.ToString());
                    field.Length = 0;
                    anyContent = true;
                    continue;
                }

                if (ch == '\r' || ch == '\n')
                {
                    if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
                    {
                        i++;
                    }

                    currentRow.Add(field.ToString());
                    field.Length = 0;
                    rows.Add(currentRow);
                    currentRow = new List<string>();
                    anyContent = false;
                    continue;
                }

                field.Append(ch);
                anyContent = true;
            }

            if (anyContent || field.Length > 0 || currentRow.Count > 0)
            {
                currentRow.Add(field.ToString());
                rows.Add(currentRow);
            }

            return rows;
        }

        private static bool IsEmptyRow(List<string> row)
        {
            if (row == null || row.Count == 0)
            {
                return true;
            }

            for (int i = 0; i < row.Count; i++)
            {
                if (!string.IsNullOrEmpty(row[i]))
                {
                    return false;
                }
            }

            return true;
        }

        #endregion

        #region 网格构建

        private static TableModel BuildModel(
            List<List<string>> grid,
            List<double> rowHeights,
            List<double> columnWidths,
            List<MergeRegion> merges)
        {
            if (grid == null || grid.Count == 0)
            {
                return null;
            }

            int rowCount = grid.Count;
            int columnCount = 0;
            for (int r = 0; r < rowCount; r++)
            {
                if (grid[r].Count > columnCount)
                {
                    columnCount = grid[r].Count;
                }
            }

            if (columnCount == 0)
            {
                return null;
            }

            TableModel model = TableModel.CreateEmpty(rowCount, columnCount);

            // 列宽：只有数量对得上才用 Excel 的原始宽度，否则保持默认。
            if (columnWidths != null && columnWidths.Count == columnCount)
            {
                for (int c = 0; c < columnCount; c++)
                {
                    model.ColumnWidths[c] = ClampWidth(columnWidths[c]);
                }
            }

            // 行高：Excel 的 height 是"刚好装下字"的紧凑值（13.8pt ≈ 4.87mm，
            // 而字号是 3.5mm），直接照搬会让文字把格子顶满，观感比原先用默认行高时局促得多。
            // 所以给一个基于字号的下限，保证上下至少各留一点白。
            // 只放大不缩小：Excel 里本来就高的行保持原样，不把整张表撑变形。
            if (rowHeights != null && rowHeights.Count == rowCount)
            {
                double minimumRowHeight = MinimumRowHeightFor(model.Style);

                for (int r = 0; r < rowCount; r++)
                {
                    double height = rowHeights[r];
                    if (height <= 0.0)
                    {
                        continue;
                    }

                    if (height < minimumRowHeight)
                    {
                        height = minimumRowHeight;
                    }

                    model.RowHeights[r] = Math.Min(height, 500.0);
                }

                // Excel 行高普遍偏紧时日志里能看出来，方便以后判断还需不需要调系数。
                bool adjusted = false;
                for (int r = 0; r < rowCount && !adjusted; r++)
                {
                    if (rowHeights[r] > 0.0 && rowHeights[r] < minimumRowHeight)
                    {
                        adjusted = true;
                    }
                }

                if (adjusted)
                {
                    DiagnosticLogger.Info(string.Format(
                        "行高已按字号抬到下限：Excel 最小 {0:0.##} mm → 实际 {1:0.##} mm（字号 {2:0.##} mm）。",
                        MinimumOf(rowHeights),
                        minimumRowHeight,
                        RowFontHeight(model.Style)));
                }
            }

            for (int r = 0; r < rowCount; r++)
            {
                List<string> sourceRow = grid[r];
                for (int c = 0; c < columnCount; c++)
                {
                    string value = c < sourceRow.Count ? sourceRow[c] : string.Empty;
                    model.Rows[r].Cells[c].Text = value ?? string.Empty;
                }
            }

            if (merges != null)
            {
                for (int i = 0; i < merges.Count; i++)
                {
                    MergeRegion merge = merges[i];
                    if (merge != null && !merge.IsSingleCell)
                    {
                        model.Merges.Add(merge.Clone());
                    }
                }
            }

            // 统一兜底：越界或重叠的合并区在这里被剔掉。
            model.EnsureConsistent();
            return model;
        }

        private static void EnsureRow(List<List<string>> grid, List<List<bool>> occupied, int row)
        {
            while (grid.Count <= row)
            {
                grid.Add(new List<string>());
                occupied.Add(new List<bool>());
            }
        }

        private static void ColumnSpanEnsure(List<List<string>> grid, List<List<bool>> occupied, int requiredColumns)
        {
            for (int r = 0; r < grid.Count; r++)
            {
                while (grid[r].Count < requiredColumns)
                {
                    grid[r].Add(string.Empty);
                }

                while (occupied[r].Count < requiredColumns)
                {
                    occupied[r].Add(false);
                }
            }
        }

        private static bool IsOccupied(List<List<bool>> occupied, int row, int column)
        {
            if (row < 0 || row >= occupied.Count)
            {
                return false;
            }

            List<bool> line = occupied[row];
            if (column < 0 || column >= line.Count)
            {
                return false;
            }

            return line[column];
        }

        private static void SetCellText(
            List<List<string>> grid,
            List<List<bool>> occupied,
            int row,
            int column,
            int rowSpan,
            int columnSpan,
            string text)
        {
            for (int dr = 0; dr < rowSpan; dr++)
            {
                int targetRow = row + dr;
                EnsureRow(grid, occupied, targetRow);

                for (int dc = 0; dc < columnSpan; dc++)
                {
                    int targetColumn = column + dc;

                    while (grid[targetRow].Count <= targetColumn)
                    {
                        grid[targetRow].Add(string.Empty);
                    }

                    while (occupied[targetRow].Count <= targetColumn)
                    {
                        occupied[targetRow].Add(false);
                    }

                    occupied[targetRow][targetColumn] = true;

                    // 只有左上角格保留内容，其余是占位。
                    if (dr == 0 && dc == 0)
                    {
                        grid[targetRow][targetColumn] = text;
                    }
                }
            }
        }

        #endregion

        #region 文本与属性工具

        /// <summary>把 <td> 里的内容还原成纯文本：<br> 转换行、去标签、解实体。</summary>
        private static string ExtractCellText(string cellHtml)
        {
            if (string.IsNullOrEmpty(cellHtml))
            {
                return string.Empty;
            }

            string value = Regex.Replace(cellHtml, @"<br\s*/?>", "\n", HtmlOptions);
            value = Regex.Replace(value, @"</p\s*>", "\n", HtmlOptions);
            value = Regex.Replace(value, @"<p[^>]*>", string.Empty, HtmlOptions);
            value = Regex.Replace(value, @"<[^>]+>", string.Empty, HtmlOptions);
            value = WebUtility.HtmlDecode(value);
            value = value.Replace("\r\n", "\n").Replace('\r', '\n');

            // &nbsp; 解出来是 U+00A0，普通 Trim 去不掉。
            value = WhitespaceRegex.Replace(value, " ");

            // 每行去掉首尾空格，再统一去掉首尾空行。
            string[] lines = value.Split('\n');
            StringBuilder builder = new StringBuilder();
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i].Trim();
                if (i > 0)
                {
                    builder.Append('\n');
                }

                builder.Append(line);
            }

            return builder.ToString().Trim();
        }

        private static Dictionary<string, string> ParseAttributes(string attributes)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            if (string.IsNullOrEmpty(attributes))
            {
                return map;
            }

            foreach (Match match in AttributeRegex.Matches(attributes))
            {
                string name = match.Groups["name"].Value;
                if (string.IsNullOrEmpty(name) || map.ContainsKey(name))
                {
                    continue;
                }

                map[name] = match.Groups["value"].Value;
            }

            return map;
        }

        private static int ParseIntAttribute(string attributes, string name, int defaultValue)
        {
            Dictionary<string, string> map = ParseAttributes(attributes);

            string raw;
            if (!map.TryGetValue(name, out raw) || string.IsNullOrEmpty(raw))
            {
                return defaultValue;
            }

            int value;
            if (!int.TryParse(raw.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out value))
            {
                return defaultValue;
            }

            return value;
        }

        #endregion

        #region Win32 剪贴板

        // 之所以要绕到底层 Win32：托管层的 Clipboard.GetData(DataFormats.Html)
        // 会把 CF_HTML 的 UTF-8 字节按系统 ANSI 代码页解成 string，
        // 中文于是全变乱码。只有自己锁 HGLOBAL 拷字节，才能拿到未被曲解的数据。

        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint RegisterClipboardFormat(string formatName);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool OpenClipboard(IntPtr ownerHandle);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool CloseClipboard();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr GetClipboardData(uint format);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalLock(IntPtr memoryHandle);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GlobalUnlock(IntPtr memoryHandle);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern UIntPtr GlobalSize(IntPtr memoryHandle);

        #endregion
    }
}
