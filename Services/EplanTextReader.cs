using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel.Graphics;
using EasyExcelTool.Models;
using EplanTextBase = Eplan.EplApi.DataModel.Graphics.TextBase;

namespace EasyExcelTool.Services
{
    /// <summary>
    /// 从 EPLAN 的 <see cref="TextBase"/> 里读回插件需要的东西。
    /// <para>
    /// 单独抽出来是因为「写」和「读」必须成对：
    /// <see cref="TableBuilder"/> 写入时做过字体索引换算，识别表格时必须做相反的换算，
    /// 两处代码放在一起最容易发现不一致。
    /// </para>
    /// </summary>
    public static class EplanTextReader
    {
        /// <summary>
        /// 读取 Text 的纯文本内容。
        /// <para>
        /// <b>坑</b>：<c>MultiLangString.GetAsString()</c> 返回的是 EPLAN 内部多语言序列化形式，
        /// 实测形如 <c>"??_??@MERGED;"</c>（问号是当前语言标记的渲染结果），
        /// 既不能显示也不能比较。必须用 <c>GetString(语言)</c>：
        /// 先试中文，取不到再退回语言无关项，最后才降级到 <c>GetAsString()</c>。
        /// </para>
        /// </summary>
        public static string ReadContent(EplanTextBase text)
        {
            if (text == null)
            {
                return null;
            }

            MultiLangString contents;
            try
            {
                contents = text.Contents;
            }
            catch
            {
                return null;
            }

            if (contents == null)
            {
                return null;
            }

            // EPLAN 2.9.4 的枚举实际类型是 ISOCode.Language（反射确认）。
            ISOCode.Language[] preferred =
            {
                ISOCode.Language.L_zh_CN,
                ISOCode.Language.L___,
                ISOCode.Language.L_en_US
            };

            for (int i = 0; i < preferred.Length; i++)
            {
                try
                {
                    string value = contents.GetString(preferred[i]);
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
        /// 反算文字用的是「字体几」（界面编号，1 起）。
        /// <para>
        /// 与 <see cref="TableBuilder"/> 里的 <c>ResolveFontIndex</c> 严格对称：
        /// 写入时 <c>FontInfo.Index = 界面编号 - 1</c>，所以读回时 <c>界面编号 = Index + 1</c>。
        /// 一旦某一侧改了换算规则，另一侧必须同步，否则「编辑后字体变了」这种 bug
        /// 会反复出现且很难定位。
        /// </para>
        /// <para>
        /// 越界一律回落到默认字体：字体表各项目不同，宁可丢掉字体也不能让重建表格抛异常。
        /// </para>
        /// </summary>
        public static int ReadUiFontIndex(EplanTextBase text)
        {
            if (text == null)
            {
                return TableStyle.DefaultFontIndex;
            }

            TextBase.FontInfo font;
            try
            {
                font = text.Font;
            }
            catch
            {
                return TableStyle.DefaultFontIndex;
            }

            if (font == null)
            {
                return TableStyle.DefaultFontIndex;
            }

            int uiIndex = font.Index + 1;
            if (uiIndex < TableStyle.MinFontIndex || uiIndex > TableStyle.MaxFontIndex)
            {
                return TableStyle.DefaultFontIndex;
            }

            return uiIndex;
        }

        /// <summary>读取粗体/斜体标记。字体信息读不到时按「不加粗、不斜体」处理。</summary>
        public static void ReadFontFlags(EplanTextBase text, out bool bold, out bool italic)
        {
            bold = false;
            italic = false;

            if (text == null)
            {
                return;
            }

            try
            {
                TextBase.FontInfo font = text.Font;
                if (font == null)
                {
                    return;
                }

                bold = font.Bold;
                italic = font.Italic;
            }
            catch
            {
                // 字体信息不可读时保持默认
            }
        }

        /// <summary>统一换行符，并去掉 Excel 带过来的 U+00A0 / 零宽字符。与写入侧保持一致。</summary>
        public static string NormalizeContent(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }

            return value
                .Replace("\r\n", "\n")
                .Replace('\r', '\n')
                .Replace('\u00A0', ' ')
                .Replace("\u200B", string.Empty);
        }
    }
}
