using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml.Serialization;
using EasyExcelTool.Services;

namespace EasyExcelTool.Models
{
    /// <summary>
    /// 表格的磁盘存取：
    ///   last_table.xml        —— 上次关闭窗体时的表格，下次「插入表格」自动带出来
    ///   templates\*.xml       —— 用户显式保存的模板
    /// 目录在 %APPDATA%\easyExcel 下，不写 EPLAN 工程目录，避免污染项目。
    /// </summary>
    public static class TableStore
    {
        public const string ProductFolderName = "easyExcel";
        public const string LastTableFileName = "last_table.xml";
        public const string TemplatesFolderName = "templates";

        public const string FileExtension = ".xml";

        private static readonly object SyncRoot = new object();
        private static XmlSerializer _serializer;

        private static XmlSerializer Serializer
        {
            get
            {
                // XmlSerializer 的构造很贵（要生成临时程序集），必须缓存。
                if (_serializer == null)
                {
                    lock (SyncRoot)
                    {
                        if (_serializer == null)
                        {
                            _serializer = new XmlSerializer(typeof(TableModel));
                        }
                    }
                }

                return _serializer;
            }
        }

        #region 路径

        public static string DataDirectory
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    ProductFolderName);
            }
        }

        public static string LastTablePath
        {
            get { return Path.Combine(DataDirectory, LastTableFileName); }
        }

        public static string TemplatesDirectory
        {
            get { return Path.Combine(DataDirectory, TemplatesFolderName); }
        }

        #endregion

        #region 上次表格

        /// <summary>读取上次的表格。文件不存在或损坏时返回 null。</summary>
        public static TableModel LoadLast()
        {
            return LoadFromFile(LastTablePath);
        }

        /// <summary>保存为「上次表格」。失败不抛异常，只记日志。</summary>
        public static bool SaveLast(TableModel model)
        {
            return SaveToFile(model, LastTablePath);
        }

        /// <summary>删除上次表格（窗体上的「清空」用）。</summary>
        public static bool ClearLast()
        {
            try
            {
                if (File.Exists(LastTablePath))
                {
                    File.Delete(LastTablePath);
                }

                return true;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("删除上次表格失败：" + LastTablePath, ex);
                return false;
            }
        }

        #endregion

        #region 模板

        /// <summary>列出所有模板名（不含扩展名），按名称排序。</summary>
        public static List<string> ListTemplates()
        {
            List<string> names = new List<string>();

            try
            {
                if (!Directory.Exists(TemplatesDirectory))
                {
                    return names;
                }

                string[] files = Directory.GetFiles(TemplatesDirectory, "*" + FileExtension);
                for (int i = 0; i < files.Length; i++)
                {
                    names.Add(Path.GetFileNameWithoutExtension(files[i]));
                }

                names.Sort(StringComparer.CurrentCultureIgnoreCase);
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("枚举表格模板失败：" + TemplatesDirectory, ex);
            }

            return names;
        }

        public static bool SaveTemplate(string name, TableModel model)
        {
            if (string.IsNullOrEmpty(name))
            {
                return false;
            }

            string path;
            if (!TryGetTemplatePath(name, out path))
            {
                return false;
            }

            return SaveToFile(model, path);
        }

        public static TableModel LoadTemplate(string name)
        {
            string path;
            if (!TryGetTemplatePath(name, out path))
            {
                return null;
            }

            return LoadFromFile(path);
        }

        public static bool DeleteTemplate(string name)
        {
            string path;
            if (!TryGetTemplatePath(name, out path))
            {
                return false;
            }

            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }

                return true;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("删除表格模板失败：" + path, ex);
                return false;
            }
        }

        /// <summary>模板名 → 完整路径。名字会做文件名净化，防止 ..\ 之类的路径穿越。</summary>
        public static bool TryGetTemplatePath(string name, out string path)
        {
            path = null;

            string safe = SanitizeFileName(name);
            if (string.IsNullOrEmpty(safe))
            {
                return false;
            }

            path = Path.Combine(TemplatesDirectory, safe + FileExtension);
            return true;
        }

        #endregion

        #region 序列化

        /// <summary>把模型写到指定文件。先写 .tmp 再替换，避免写一半坏掉。</summary>
        public static bool SaveToFile(TableModel model, string path)
        {
            if (model == null || string.IsNullOrEmpty(path))
            {
                return false;
            }

            try
            {
                model.EnsureConsistent();

                string directory = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                string text;
                using (StringWriter writer = new StringWriter())
                {
                    Serializer.Serialize(writer, model);
                    text = writer.ToString();
                }

                string temp = path + ".tmp";
                // UTF-8 无 BOM：XmlSerializer 自己声明 encoding="utf-8"，
                // 带 BOM 的写法某些工具读起来会多一个不可见字符。
                File.WriteAllText(temp, text, new UTF8Encoding(false));

                if (File.Exists(path))
                {
                    File.Delete(path);
                }

                File.Move(temp, path);
                return true;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("保存表格失败：" + path, ex);
                return false;
            }
        }

        /// <summary>从指定文件读模型。失败返回 null，不抛异常。</summary>
        public static TableModel LoadFromFile(string path)
        {
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                return null;
            }

            try
            {
                TableModel model;
                using (StreamReader reader = new StreamReader(path, Encoding.UTF8, true))
                {
                    model = Serializer.Deserialize(reader) as TableModel;
                }

                if (model == null)
                {
                    DiagnosticLogger.Warn("表格文件内容为空或格式不符：" + path);
                    return null;
                }

                model.EnsureConsistent();
                return model;
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("读取表格失败：" + path, ex);
                return null;
            }
        }

        /// <summary>序列化成字符串（模板预览、调试输出用）。</summary>
        public static string ToXmlString(TableModel model)
        {
            if (model == null)
            {
                return null;
            }

            try
            {
                using (StringWriter writer = new StringWriter())
                {
                    Serializer.Serialize(writer, model);
                    return writer.ToString();
                }
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("表格序列化失败", ex);
                return null;
            }
        }

        /// <summary>从字符串还原模型。</summary>
        public static TableModel FromXmlString(string xml)
        {
            if (string.IsNullOrEmpty(xml))
            {
                return null;
            }

            try
            {
                using (StringReader reader = new StringReader(xml))
                {
                    TableModel model = Serializer.Deserialize(reader) as TableModel;
                    if (model != null)
                    {
                        model.EnsureConsistent();
                    }

                    return model;
                }
            }
            catch (Exception ex)
            {
                DiagnosticLogger.Error("表格反序列化失败", ex);
                return null;
            }
        }

        #endregion

        /// <summary>把任意字符串净化成合法的文件名（不含扩展名）。</summary>
        public static string SanitizeFileName(string name)
        {
            if (string.IsNullOrEmpty(name))
            {
                return string.Empty;
            }

            char[] invalid = Path.GetInvalidFileNameChars();
            StringBuilder builder = new StringBuilder(name.Length);
            for (int i = 0; i < name.Length; i++)
            {
                char ch = name[i];
                bool bad = false;
                for (int j = 0; j < invalid.Length; j++)
                {
                    if (invalid[j] == ch)
                    {
                        bad = true;
                        break;
                    }
                }

                // 顺便挡掉 . 与 .. 这类特殊名。
                if (ch == '.')
                {
                    bad = true;
                }

                builder.Append(bad ? '_' : ch);
            }

            return builder.ToString().Trim();
        }
    }
}
