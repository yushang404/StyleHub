using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.Text;
using StyleHub.Models;

namespace StyleHub.Core
{
    /// <summary>
    /// 管理 %APPDATA%\StyleHub 本地数据目录、JSON 索引、用户配置、DOTX 模板以及共享包导入导出。
    /// </summary>
    public class StyleLibraryRepository
    {
        public string RootDirectory { get; private set; }
        public string TemplatesDirectory { get; private set; }
        public string IndexFilePath { get; private set; }
        public string SettingsFilePath { get; private set; }

        public LibraryIndexData IndexData { get; private set; }
        public UserSettings Settings { get; private set; }

        public StyleLibraryRepository()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            RootDirectory = Path.Combine(appData, "StyleHub");
            TemplatesDirectory = Path.Combine(RootDirectory, "templates");
            IndexFilePath = Path.Combine(RootDirectory, "libraries.json");
            SettingsFilePath = Path.Combine(RootDirectory, "config.json");

            EnsureInitialized();
        }

        public void EnsureInitialized()
        {
            Directory.CreateDirectory(RootDirectory);
            Directory.CreateDirectory(TemplatesDirectory);

            Settings = LoadJson<UserSettings>(SettingsFilePath) ?? new UserSettings();
            IndexData = LoadJson<LibraryIndexData>(IndexFilePath) ?? new LibraryIndexData();

            if (IndexData.Libraries == null)
            {
                IndexData.Libraries = new List<StyleLibrary>();
            }

            if (IndexData.Libraries.Count == 0)
            {
                var defaultLib = CreateLibrary("默认样式库", "个人全局常用样式库");
                Settings.ActiveLibraryId = defaultLib.Id;
                SaveSettings();
            }
            else
            {
                foreach (var lib in IndexData.Libraries)
                {
                    if (lib.Styles == null) lib.Styles = new List<StyleEntry>();
                    string dotxPath = GetTemplatePath(lib);
                    if (!File.Exists(dotxPath))
                    {
                        DotxTemplateHelper.CreateEmptyDotx(dotxPath);
                    }
                }

                if (string.IsNullOrEmpty(Settings.ActiveLibraryId) ||
                    IndexData.Libraries.All(l => l.Id != Settings.ActiveLibraryId))
                {
                    Settings.ActiveLibraryId = IndexData.Libraries[0].Id;
                    SaveSettings();
                }
            }
        }

        public string GetTemplatePath(StyleLibrary library)
        {
            if (library == null) throw new ArgumentNullException("library");
            return Path.Combine(TemplatesDirectory, library.TemplateFileName);
        }

        public StyleLibrary GetActiveLibrary()
        {
            var lib = IndexData.Libraries.FirstOrDefault(l => l.Id == Settings.ActiveLibraryId);
            if (lib == null && IndexData.Libraries.Count > 0)
            {
                lib = IndexData.Libraries[0];
                Settings.ActiveLibraryId = lib.Id;
                SaveSettings();
            }
            return lib;
        }

        public void SetActiveLibrary(string libraryId)
        {
            if (IndexData.Libraries.Any(l => l.Id == libraryId))
            {
                Settings.ActiveLibraryId = libraryId;
                SaveSettings();
            }
        }

        public StyleLibrary CreateLibrary(string name, string description = "")
        {
            if (string.IsNullOrWhiteSpace(name))
                throw new ArgumentException("样式库名称不能为空。", "name");

            string trimmed = name.Trim();
            if (IndexData.Libraries.Any(l => string.Equals(l.Name, trimmed, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("已存在同名样式库：" + trimmed);

            string id = "lib_" + Guid.NewGuid().ToString("N").Substring(0, 12);
            string fileName = id + ".dotx";
            string fullPath = Path.Combine(TemplatesDirectory, fileName);

            DotxTemplateHelper.CreateEmptyDotx(fullPath);

            string now = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            var lib = new StyleLibrary
            {
                Id = id,
                Name = trimmed,
                Description = description ?? "",
                TemplateFileName = fileName,
                CreatedAt = now,
                UpdatedAt = now,
                Styles = new List<StyleEntry>()
            };

            IndexData.Libraries.Add(lib);
            SaveIndex();
            Logger.Info("已创建样式库: " + trimmed + " (" + fileName + ")");
            return lib;
        }

        public void RenameLibrary(string libraryId, string newName, string newDescription = null)
        {
            if (string.IsNullOrWhiteSpace(newName))
                throw new ArgumentException("新名称不能为空。", "newName");

            string trimmed = newName.Trim();
            var lib = IndexData.Libraries.FirstOrDefault(l => l.Id == libraryId);
            if (lib == null) throw new InvalidOperationException("未找到指定样式库。");

            if (IndexData.Libraries.Any(l => l.Id != libraryId && string.Equals(l.Name, trimmed, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("已存在同名样式库：" + trimmed);

            lib.Name = trimmed;
            if (newDescription != null) lib.Description = newDescription;
            lib.UpdatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            SaveIndex();
            Logger.Info("已重命名样式库: " + libraryId + " -> " + trimmed);
        }

        public void DeleteLibrary(string libraryId)
        {
            if (IndexData.Libraries.Count <= 1)
                throw new InvalidOperationException("至少需要保留一个样式库，无法删除最后一个样式库。");

            var lib = IndexData.Libraries.FirstOrDefault(l => l.Id == libraryId);
            if (lib == null) return;

            string dotxPath = GetTemplatePath(lib);
            IndexData.Libraries.Remove(lib);

            if (Settings.ActiveLibraryId == libraryId)
            {
                Settings.ActiveLibraryId = IndexData.Libraries[0].Id;
                SaveSettings();
            }

            SaveIndex();

            try
            {
                if (File.Exists(dotxPath))
                {
                    File.Delete(dotxPath);
                }
            }
            catch (Exception ex)
            {
                Logger.Warn("删除 DOTX 模板文件失败（可能被占用）: " + ex.Message);
            }

            Logger.Info("已删除样式库: " + lib.Name);
        }

        public void UpsertStyleEntry(StyleLibrary library, StyleEntry entry)
        {
            if (library == null || entry == null) return;
            var existing = library.Styles.FirstOrDefault(s =>
                string.Equals(s.Name, entry.Name, StringComparison.OrdinalIgnoreCase));

            if (existing != null)
            {
                existing.Kind = entry.Kind;
                existing.Category = entry.Category;
                existing.SourceDocument = entry.SourceDocument;
                existing.CollectedAt = entry.CollectedAt;
                existing.Format = entry.Format;
            }
            else
            {
                if (string.IsNullOrEmpty(entry.Id))
                    entry.Id = "sty_" + Guid.NewGuid().ToString("N").Substring(0, 10);
                library.Styles.Add(entry);
            }

            library.UpdatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            SaveIndex();
        }

        public void RenameStyleEntry(StyleLibrary library, string oldName, string newName)
        {
            if (library == null || string.IsNullOrWhiteSpace(oldName) || string.IsNullOrWhiteSpace(newName)) return;
            var entry = library.Styles.FirstOrDefault(s => string.Equals(s.Name, oldName, StringComparison.OrdinalIgnoreCase));
            if (entry != null)
            {
                entry.Name = newName.Trim();
                library.UpdatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                SaveIndex();
            }
        }

        public void UpdateStyleCategory(StyleLibrary library, string styleName, string newCategory)
        {
            if (library == null || string.IsNullOrWhiteSpace(styleName)) return;
            var entry = library.Styles.FirstOrDefault(s => string.Equals(s.Name, styleName, StringComparison.OrdinalIgnoreCase));
            if (entry != null)
            {
                entry.Category = string.IsNullOrWhiteSpace(newCategory) ? Settings.DefaultCategory : newCategory.Trim();
                library.UpdatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                SaveIndex();
            }
        }

        public void RemoveStyleEntry(StyleLibrary library, string styleName)
        {
            if (library == null) return;
            library.Styles.RemoveAll(s => string.Equals(s.Name, styleName, StringComparison.OrdinalIgnoreCase));
            library.UpdatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            SaveIndex();
        }

        public void ToggleQuickStyle(StyleLibrary library, string styleName)
        {
            if (library == null) return;
            var entry = library.Styles.FirstOrDefault(s => string.Equals(s.Name, styleName, StringComparison.OrdinalIgnoreCase));
            if (entry != null)
            {
                entry.IsQuickStyle = !entry.IsQuickStyle;
                library.UpdatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                SaveIndex();
            }
        }

        public List<StyleEntry> GetQuickStyles(StyleLibrary library)
        {
            if (library == null || library.Styles == null) return new List<StyleEntry>();
            return library.Styles.Where(s => s.IsQuickStyle).ToList();
        }

        public List<string> GetDistinctCategories(StyleLibrary library)
        {
            if (library == null || library.Styles == null) return new List<string>();
            return library.Styles
                .Select(s => string.IsNullOrWhiteSpace(s.Category) ? "未分类" : s.Category.Trim())
                .Distinct(StringComparer.CurrentCultureIgnoreCase)
                .OrderBy(c => c, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
        }

        /// <summary>
        /// 将指定样式库导出为单文件共享包（ZIP 内含 library.json 与 template.dotx）。
        /// </summary>
        public void ExportLibraryPackage(StyleLibrary library, string outputZipPath)
        {
            if (library == null) throw new ArgumentNullException("library");
            if (string.IsNullOrWhiteSpace(outputZipPath)) throw new ArgumentNullException("outputZipPath");

            string dotxPath = GetTemplatePath(library);
            if (!File.Exists(dotxPath))
                throw new FileNotFoundException("样式库模板文件缺失。", dotxPath);

            if (File.Exists(outputZipPath))
                File.Delete(outputZipPath);

            string metadataJson = SerializeToJsonString(library);
            using (var fs = new FileStream(outputZipPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create, false, Encoding.UTF8))
            {
                var metaEntry = zip.CreateEntry("library.json", CompressionLevel.Optimal);
                using (var writer = new StreamWriter(metaEntry.Open(), new UTF8Encoding(false)))
                {
                    writer.Write(metadataJson);
                }

                zip.CreateEntryFromFile(dotxPath, "template.dotx", CompressionLevel.Optimal);
            }

            Logger.Info("已导出样式库共享包: " + library.Name + " -> " + outputZipPath);
        }

        /// <summary>
        /// 从共享包导入样式库（自动分配新 ID，若同名自动追加后缀避免覆盖现有库）。
        /// </summary>
        public StyleLibrary ImportLibraryPackage(string zipPath)
        {
            if (string.IsNullOrWhiteSpace(zipPath) || !File.Exists(zipPath))
                throw new FileNotFoundException("未找到指定的样式库共享包。", zipPath);

            StyleLibrary importedMeta = null;
            string newId = "lib_" + Guid.NewGuid().ToString("N").Substring(0, 12);
            string newFileName = newId + ".dotx";
            string destDotxPath = Path.Combine(TemplatesDirectory, newFileName);

            using (var fs = new FileStream(zipPath, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Read, false, Encoding.UTF8))
            {
                var metaEntry = zip.GetEntry("library.json");
                var tplEntry = zip.GetEntry("template.dotx");
                if (metaEntry == null || tplEntry == null)
                    throw new InvalidOperationException("无效的 StyleHub 共享包（缺少 library.json 或 template.dotx）。");

                using (var reader = new StreamReader(metaEntry.Open(), Encoding.UTF8))
                {
                    string json = reader.ReadToEnd();
                    importedMeta = DeserializeFromJsonString<StyleLibrary>(json);
                }

                if (importedMeta == null)
                    throw new InvalidOperationException("无法解析共享包中的 library.json 元数据。");

                tplEntry.ExtractToFile(destDotxPath, true);
            }

            string baseName = string.IsNullOrWhiteSpace(importedMeta.Name) ? "导入样式库" : importedMeta.Name.Trim();
            string uniqueName = baseName;
            int suffix = 1;
            while (IndexData.Libraries.Any(l => string.Equals(l.Name, uniqueName, StringComparison.OrdinalIgnoreCase)))
            {
                uniqueName = string.Format("{0}_导入{1}", baseName, suffix);
                suffix++;
            }

            string now = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            importedMeta.Id = newId;
            importedMeta.Name = uniqueName;
            importedMeta.TemplateFileName = newFileName;
            importedMeta.UpdatedAt = now;
            if (string.IsNullOrEmpty(importedMeta.CreatedAt)) importedMeta.CreatedAt = now;
            if (importedMeta.Styles == null) importedMeta.Styles = new List<StyleEntry>();

            IndexData.Libraries.Add(importedMeta);
            SaveIndex();
            Logger.Info("已导入样式库共享包: " + uniqueName + " (共 " + importedMeta.Styles.Count + " 个样式)");
            return importedMeta;
        }

        public void SaveIndex()
        {
            SaveJsonAtomic(IndexFilePath, IndexData);
        }

        public void SaveSettings()
        {
            SaveJsonAtomic(SettingsFilePath, Settings);
        }

        private static string SerializeToJsonString<T>(T data)
        {
            var serializer = new DataContractJsonSerializer(typeof(T));
            using (var ms = new MemoryStream())
            {
                serializer.WriteObject(ms, data);
                return Encoding.UTF8.GetString(ms.ToArray());
            }
        }

        private static T DeserializeFromJsonString<T>(string json) where T : class
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            var serializer = new DataContractJsonSerializer(typeof(T));
            using (var ms = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            {
                return serializer.ReadObject(ms) as T;
            }
        }

        private static T LoadJson<T>(string path) where T : class
        {
            if (!File.Exists(path)) return null;
            try
            {
                string json = File.ReadAllText(path, Encoding.UTF8);
                return DeserializeFromJsonString<T>(json);
            }
            catch (Exception ex)
            {
                Logger.Error("读取 JSON 失败: " + path, ex);
                return null;
            }
        }

        private static void SaveJsonAtomic<T>(string path, T data)
        {
            string tempPath = path + ".tmp";
            string json = SerializeToJsonString(data);
            File.WriteAllText(tempPath, json, new UTF8Encoding(false));

            if (File.Exists(path))
            {
                string backupPath = path + ".bak";
                File.Replace(tempPath, path, backupPath, true);
            }
            else
            {
                File.Move(tempPath, path);
            }
        }
    }
}
