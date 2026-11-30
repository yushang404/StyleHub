using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;
using StyleHub.Models;

namespace StyleHub.Core
{
    /// <summary>
    /// 封装 Word 原生样式读取、收藏、导入、整库同步与跨文档应用逻辑（V1.1）。
    /// 支持 BasedOn 与 NextParagraphStyle 依赖迁移、批量冲突上下文、单步撤销与严格 COM 释放。
    /// </summary>
    public class WordStyleService
    {
        private readonly Word.Application _app;
        private readonly StyleLibraryRepository _repo;

        public WordStyleService(Word.Application app, StyleLibraryRepository repo)
        {
            if (app == null) throw new ArgumentNullException("app");
            if (repo == null) throw new ArgumentNullException("repo");
            _app = app;
            _repo = repo;
        }

        public bool TryGetActiveDocument(out Word.Document doc, out string errorMessage)
        {
            doc = null;
            errorMessage = null;
            try
            {
                if (_app.Documents.Count == 0)
                {
                    errorMessage = "当前没有打开任何 Word 文档。";
                    return false;
                }
                doc = _app.ActiveDocument;
                if (doc == null)
                {
                    errorMessage = "无法获取当前活动文档。";
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                errorMessage = "获取活动文档失败：" + ex.Message;
                return false;
            }
        }

        public bool CheckDocumentWritable(Word.Document doc, out string errorMessage)
        {
            errorMessage = null;
            if (doc == null)
            {
                errorMessage = "文档对象无效。";
                return false;
            }

            if (doc.ReadOnly)
            {
                errorMessage = "当前文档为只读状态，无法应用或写入样式。请先另存为可写文档后再试。";
                return false;
            }

            if (doc.ProtectionType != Word.WdProtectionType.wdNoProtection)
            {
                errorMessage = "当前文档处于受保护状态，无法修改样式。请先解除文档保护后再试。";
                return false;
            }

            return true;
        }

        public DocumentStyleCandidate GetCurrentSelectionStyle(out string errorMessage)
        {
            errorMessage = null;
            Word.Document doc;
            if (!TryGetActiveDocument(out doc, out errorMessage))
                return null;

            using (var scope = new ComReleaseScope())
            {
                scope.Track(doc);
                var selection = scope.Track(_app.Selection);
                if (selection == null)
                {
                    errorMessage = "无法获取当前选区。";
                    return null;
                }

                Word.Style targetStyle = null;
                try
                {
                    var selStyle = selection.get_Style() as Word.Style;
                    if (selStyle != null)
                    {
                        scope.Track(selStyle);
                        if (selStyle.Type == Word.WdStyleType.wdStyleTypeCharacter &&
                            !string.Equals(selStyle.NameLocal, "默认段落字体", StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(selStyle.NameLocal, "Default Paragraph Font", StringComparison.OrdinalIgnoreCase))
                        {
                            targetStyle = selStyle;
                        }
                    }

                    if (targetStyle == null && selection.Paragraphs != null && selection.Paragraphs.Count > 0)
                    {
                        var para = scope.Track(selection.Paragraphs.First);
                        var paraStyle = para.get_Style() as Word.Style;
                        if (paraStyle != null)
                        {
                            scope.Track(paraStyle);
                            targetStyle = paraStyle;
                        }
                    }

                    if (targetStyle == null)
                    {
                        errorMessage = "未能识别当前光标处的样式（可能包含混合样式，请将光标置于单个段落内）。";
                        return null;
                    }

                    return BuildCandidate(targetStyle);
                }
                catch (Exception ex)
                {
                    Logger.Error("读取当前选区样式失败", ex);
                    errorMessage = "读取当前选区样式失败：" + ex.Message;
                    return null;
                }
            }
        }

        public List<DocumentStyleCandidate> ListDocumentStyles(Word.Document doc, bool includeBuiltIn = false)
        {
            var result = new List<DocumentStyleCandidate>();
            if (doc == null) return result;

            using (var scope = new ComReleaseScope())
            {
                var styles = scope.Track(doc.Styles);
                int count = styles.Count;
                for (int i = 1; i <= count; i++)
                {
                    Word.Style st = null;
                    try
                    {
                        st = styles[i];
                        if (st == null) continue;
                        if (st.Type != Word.WdStyleType.wdStyleTypeParagraph &&
                            st.Type != Word.WdStyleType.wdStyleTypeCharacter &&
                            st.Type != Word.WdStyleType.wdStyleTypeLinked)
                        {
                            continue;
                        }

                        if (!includeBuiltIn && st.BuiltIn && !st.InUse)
                            continue;

                        result.Add(BuildCandidate(st));
                    }
                    catch
                    {
                    }
                    finally
                    {
                        ComReleaseScope.SafeRelease(st);
                    }
                }
            }

            return result
                .OrderBy(s => s.BuiltIn)
                .ThenBy(s => s.Name, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
        }

        public List<DocumentStyleCandidate> ReadStylesFromExternalFile(string filePath, bool includeBuiltIn = false)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException("未找到指定的 Word 文件。", filePath);

            Word.Document extDoc = null;
            try
            {
                extDoc = _app.Documents.Open(
                    FileName: filePath,
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    Visible: false);

                return ListDocumentStyles(extDoc, includeBuiltIn);
            }
            finally
            {
                if (extDoc != null)
                {
                    try { extDoc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                    ComReleaseScope.SafeRelease(extDoc);
                }
            }
        }

        public bool CollectStyleToLibrary(
            string sourceFilePathOrNullForActiveDoc,
            string styleName,
            StyleLibrary targetLibrary,
            string category,
            Func<string, StyleFormatSummary, StyleFormatSummary, BatchConflictContext, ConflictResolutionResult> conflictResolver,
            BatchConflictContext batchContext,
            out string statusMessage)
        {
            statusMessage = null;
            if (targetLibrary == null)
            {
                statusMessage = "未选择目标样式库。";
                return false;
            }

            string dotxPath = _repo.GetTemplatePath(targetLibrary);
            if (!File.Exists(dotxPath))
            {
                DotxTemplateHelper.CreateEmptyDotx(dotxPath);
            }

            string tempCopyPath = null;
            Word.Document activeDoc = null;
            Word.Document openedExternalDoc = null;

            try
            {
                Word.Document sourceDoc;
                string sourceOrganizerPath;
                string sourceDocDisplayName;

                if (string.IsNullOrEmpty(sourceFilePathOrNullForActiveDoc))
                {
                    string err;
                    if (!TryGetActiveDocument(out activeDoc, out err))
                    {
                        statusMessage = err;
                        return false;
                    }
                    sourceDoc = activeDoc;
                    sourceDocDisplayName = activeDoc.Name;

                    if (string.IsNullOrEmpty(activeDoc.Path))
                    {
                        tempCopyPath = Path.Combine(Path.GetTempPath(), "StyleHub_Src_" + Guid.NewGuid().ToString("N") + ".docx");
                        // SaveCopyAs 只写出副本，不会把用户正在编辑的未保存文档改成已保存文件。
                        activeDoc.SaveCopyAs(tempCopyPath);
                        sourceOrganizerPath = tempCopyPath;
                    }
                    else
                    {
                        sourceOrganizerPath = activeDoc.FullName;
                    }
                }
                else
                {
                    if (!File.Exists(sourceFilePathOrNullForActiveDoc))
                    {
                        statusMessage = "源文件不存在：" + sourceFilePathOrNullForActiveDoc;
                        return false;
                    }
                    sourceOrganizerPath = sourceFilePathOrNullForActiveDoc;
                    sourceDocDisplayName = Path.GetFileName(sourceFilePathOrNullForActiveDoc);
                    openedExternalDoc = _app.Documents.Open(
                        FileName: sourceFilePathOrNullForActiveDoc,
                        ConfirmConversions: false,
                        ReadOnly: true,
                        AddToRecentFiles: false,
                        Visible: false);
                    sourceDoc = openedExternalDoc;
                }

                var sourceStyleObj = FindStyleByName(sourceDoc, styleName);
                if (sourceStyleObj == null)
                {
                    statusMessage = "在源文档中未找到样式：" + styleName;
                    return false;
                }

                StyleFormatSummary sourceFormat;
                StyleKind sourceKind;
                List<string> dependencyChain;
                try
                {
                    sourceFormat = ExtractFormatSummary(sourceStyleObj);
                    sourceKind = ConvertStyleKind(sourceStyleObj.Type);
                    dependencyChain = CollectStyleDependencies(sourceDoc, sourceStyleObj);
                }
                finally
                {
                    ComReleaseScope.SafeRelease(sourceStyleObj);
                }

                string finalStyleName = styleName;
                var existingEntry = targetLibrary.Styles.FirstOrDefault(s =>
                    string.Equals(s.Name, styleName, StringComparison.OrdinalIgnoreCase));

                if (existingEntry != null && existingEntry.Format != null && !existingEntry.Format.IsEquivalentTo(sourceFormat))
                {
                    ConflictResolutionResult resolution = ResolveConflictWithBatch(
                        styleName, existingEntry.Format, sourceFormat, conflictResolver, batchContext, "_副本");

                    if (resolution == null || resolution.Action == ConflictResolutionAction.Skip || resolution.Action == ConflictResolutionAction.Cancel)
                    {
                        statusMessage = "已跳过同名样式：" + styleName;
                        return false;
                    }

                    if (resolution.Action == ConflictResolutionAction.Rename)
                    {
                        finalStyleName = string.IsNullOrWhiteSpace(resolution.NewStyleName)
                            ? styleName + "_副本"
                            : resolution.NewStyleName.Trim();
                    }
                }

                foreach (string depName in dependencyChain)
                {
                    try
                    {
                        _app.OrganizerCopy(
                            Source: sourceOrganizerPath,
                            Destination: dotxPath,
                            Name: depName,
                            Object: Word.WdOrganizerObject.wdOrganizerObjectStyles);
                    }
                    catch (Exception depEx)
                    {
                        Logger.Warn("复制依赖样式失败（忽略继续）: " + depName + " - " + depEx.Message);
                    }
                }

                _app.OrganizerCopy(
                    Source: sourceOrganizerPath,
                    Destination: dotxPath,
                    Name: styleName,
                    Object: Word.WdOrganizerObject.wdOrganizerObjectStyles);

                if (!string.Equals(finalStyleName, styleName, StringComparison.Ordinal))
                {
                    finalStyleName = MakeUniqueDotxStyleName(dotxPath, finalStyleName);
                    RenameStyleInsideDotx(dotxPath, styleName, finalStyleName);
                }

                var entry = new StyleEntry
                {
                    Name = finalStyleName,
                    Kind = sourceKind,
                    Category = string.IsNullOrWhiteSpace(category) ? _repo.Settings.DefaultCategory : category.Trim(),
                    SourceDocument = sourceDocDisplayName,
                    CollectedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    Format = sourceFormat
                };

                _repo.UpsertStyleEntry(targetLibrary, entry);
                statusMessage = string.Format("已将样式“{0}”收藏至样式库“{1}”。", finalStyleName, targetLibrary.Name);
                Logger.Info(statusMessage);
                return true;
            }
            catch (Exception ex)
            {
                Logger.Error("收藏样式失败: " + styleName, ex);
                statusMessage = "收藏样式失败：" + ex.Message;
                return false;
            }
            finally
            {
                if (openedExternalDoc != null)
                {
                    try { openedExternalDoc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                    ComReleaseScope.SafeRelease(openedExternalDoc);
                }
                ComReleaseScope.SafeRelease(activeDoc);

                if (!string.IsNullOrEmpty(tempCopyPath) && File.Exists(tempCopyPath))
                {
                    try { File.Delete(tempCopyPath); } catch { }
                }
            }
        }

        /// <summary>
        /// 应用样式到当前选区，或仅同步样式定义到文档样式列表（applyToSelection=false）。
        /// </summary>
        public bool ApplyStyleToActiveSelection(
            StyleLibrary library,
            StyleEntry entry,
            Func<string, StyleFormatSummary, StyleFormatSummary, BatchConflictContext, ConflictResolutionResult> conflictResolver,
            BatchConflictContext batchContext,
            bool applyToSelection,
            out string statusMessage)
        {
            return ApplyStyle(library, entry, conflictResolver, batchContext, applyToSelection, null, false, out statusMessage);
        }

        /// <summary>
        /// 库隔离模式：同名但定义不同的样式不覆盖、不弹窗，而是以“样式名-库标识”写入文档，
        /// 使各样式库的同名样式互不影响。
        /// </summary>
        public bool ApplyStyleToActiveSelectionIsolated(
            StyleLibrary library,
            StyleEntry entry,
            bool applyToSelection,
            out string statusMessage)
        {
            return ApplyStyle(library, entry, null, null, applyToSelection, null, true, out statusMessage);
        }

        private bool ApplyStyle(StyleLibrary library, StyleEntry entry,
            Func<string, StyleFormatSummary, StyleFormatSummary, BatchConflictContext, ConflictResolutionResult> conflictResolver,
            BatchConflictContext batchContext, bool applyToSelection, Action<Word.Document, string> onSynchronized,
            bool isolateConflicts,
            out string statusMessage)
        {
            statusMessage = null;
            if (library == null || entry == null)
            {
                statusMessage = "未选择有效样式。";
                return false;
            }

            Word.Document doc;
            if (!TryGetActiveDocument(out doc, out statusMessage))
                return false;

            using (var scope = new ComReleaseScope())
            {
                scope.Track(doc);

                if (!CheckDocumentWritable(doc, out statusMessage))
                    return false;

                string dotxPath = _repo.GetTemplatePath(library);
                if (!File.Exists(dotxPath))
                {
                    statusMessage = "样式库模板文件缺失：" + dotxPath;
                    return false;
                }

                string targetStyleName = entry.Name;
                bool needCopyToDoc = true;

                var existingStyle = FindStyleByName(doc, entry.Name);
                if (existingStyle != null)
                {
                    scope.Track(existingStyle);
                    var docFormat = ExtractFormatSummary(existingStyle);

                    if (entry.Format != null && docFormat.IsEquivalentTo(entry.Format))
                    {
                        needCopyToDoc = false;
                    }
                    else if (isolateConflicts)
                    {
                        string isolatedName = BuildIsolatedStyleName(entry.Name, library.Name);
                        var isolatedStyle = FindStyleByName(doc, isolatedName);
                        if (isolatedStyle != null && entry.Format != null &&
                            ExtractFormatSummary(isolatedStyle).IsEquivalentTo(entry.Format))
                        {
                            scope.Track(isolatedStyle);
                            targetStyleName = isolatedName;
                            needCopyToDoc = false;
                        }
                        else
                        {
                            if (isolatedStyle != null) scope.Track(isolatedStyle);
                            targetStyleName = MakeUniqueStyleName(doc, isolatedName);
                        }
                    }
                    else
                    {
                        ConflictResolutionResult resolution = ResolveConflictWithBatch(
                            entry.Name, docFormat, entry.Format, conflictResolver, batchContext, "_StyleHub");

                        if (resolution == null || resolution.Action == ConflictResolutionAction.Skip || resolution.Action == ConflictResolutionAction.Cancel)
                        {
                            statusMessage = "已跳过样式“" + entry.Name + "”。";
                            return false;
                        }

                        if (resolution.Action == ConflictResolutionAction.Rename)
                        {
                            targetStyleName = string.IsNullOrWhiteSpace(resolution.NewStyleName)
                                ? entry.Name + "_StyleHub"
                                : resolution.NewStyleName.Trim();
                            targetStyleName = MakeUniqueStyleName(doc, targetStyleName);
                        }
                    }
                }

                Word.UndoRecord undo = null;
                bool undoStarted = false;
                try
                {
                    if (applyToSelection)
                    {
                        undo = scope.Track(_app.UndoRecord);
                        if (undo != null)
                        {
                            undo.StartCustomRecord("StyleHub 应用样式：" + targetStyleName);
                            undoStarted = true;
                        }
                    }

                    if (needCopyToDoc)
                    {
                        CopyStyleFromDotxToDocument(dotxPath, doc, entry.Name, targetStyleName);
                    }

                    if (!applyToSelection)
                    {
                        if (onSynchronized != null) onSynchronized(doc, targetStyleName);
                        statusMessage = string.Format("已将样式“{0}”定义同步至当前文档。", targetStyleName);
                        Logger.Info(statusMessage);
                        return true;
                    }

                    var selection = scope.Track(_app.Selection);
                    var appliedStyle = FindStyleByName(doc, targetStyleName);
                    if (appliedStyle == null)
                    {
                        statusMessage = "样式已迁移但在目标文档中未定位到样式：" + targetStyleName;
                        return false;
                    }
                    scope.Track(appliedStyle);

                    if (entry.Kind == StyleKind.Character)
                    {
                        selection.Range.set_Style(appliedStyle);
                    }
                    else
                    {
                        var paragraphs = scope.Track(selection.Paragraphs);
                        if (paragraphs != null && paragraphs.Count > 0)
                        {
                            for (int i = 1; i <= paragraphs.Count; i++)
                            {
                                var p = paragraphs[i];
                                try
                                {
                                    p.set_Style(appliedStyle);
                                }
                                finally
                                {
                                    ComReleaseScope.SafeRelease(p);
                                }
                            }
                        }
                        else
                        {
                            selection.set_Style(appliedStyle);
                        }
                    }

                    statusMessage = string.Format("已将样式“{0}”应用到当前选区。", targetStyleName);
                    Logger.Info(statusMessage);
                    return true;
                }
                catch (Exception ex)
                {
                    Logger.Error("应用/同步样式失败: " + entry.Name, ex);
                    statusMessage = "操作失败：" + ex.Message;
                    return false;
                }
                finally
                {
                    if (undoStarted && undo != null)
                    {
                        try { undo.EndCustomRecord(); } catch { }
                    }
                }
            }
        }

        /// <summary>
        /// 将指定样式库中的所有样式一键同步至当前活动文档（不修改当前选区内容）。
        /// </summary>
        public bool SyncLibraryToActiveDocument(
            StyleLibrary library,
            Func<string, StyleFormatSummary, StyleFormatSummary, BatchConflictContext, ConflictResolutionResult> conflictResolver,
            out int syncedCount,
            out int skippedCount,
            out string statusMessage)
        {
            syncedCount = 0;
            skippedCount = 0;
            statusMessage = null;

            if (library == null || library.Styles == null || library.Styles.Count == 0)
            {
                statusMessage = "当前样式库为空，没有可同步的样式。";
                return false;
            }

            Word.Document doc;
            if (!TryGetActiveDocument(out doc, out statusMessage))
                return false;

            try
            {
                if (!CheckDocumentWritable(doc, out statusMessage))
                    return false;
            }
            finally
            {
                ComReleaseScope.SafeRelease(doc);
            }

            var batchCtx = new BatchConflictContext(library.Styles.Count > 1);
            foreach (var entry in library.Styles)
            {
                string itemMsg;
                if (ApplyStyle(library, entry, null, batchCtx, false, null, true, out itemMsg))
                    syncedCount++;
                else
                    skippedCount++;
            }

            statusMessage = string.Format(
                "整库同步完成：已写入 {0} 个样式，失败 {1} 个。同名但定义不同的样式以“样式名-库名”写入，未改动文档原有样式。",
                syncedCount, skippedCount);
            Logger.Info(statusMessage);
            return true;
        }

        /// <summary>
        /// 重命名样式库中的样式（同步修改 DOTX 模板与 JSON 索引）。
        /// </summary>
        public bool RenameStyleInLibrary(StyleLibrary library, string oldName, string newName, out string errorMessage)
        {
            errorMessage = null;
            if (library == null || string.IsNullOrWhiteSpace(oldName) || string.IsNullOrWhiteSpace(newName))
            {
                errorMessage = "样式名称无效。";
                return false;
            }

            string trimmed = newName.Trim();
            if (string.Equals(oldName, trimmed, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (library.Styles.Any(s => string.Equals(s.Name, trimmed, StringComparison.OrdinalIgnoreCase)))
            {
                errorMessage = "样式库中已存在同名样式：" + trimmed;
                return false;
            }

            string dotxPath = _repo.GetTemplatePath(library);
            try
            {
                if (File.Exists(dotxPath))
                {
                    RenameStyleInsideDotx(dotxPath, oldName, trimmed);
                }
                _repo.RenameStyleEntry(library, oldName, trimmed);
                Logger.Info("已重命名样式: " + oldName + " -> " + trimmed);
                return true;
            }
            catch (Exception ex)
            {
                Logger.Error("重命名样式失败: " + oldName, ex);
                errorMessage = "重命名样式失败：" + ex.Message;
                return false;
            }
        }

        public void DeleteStyleFromLibrary(StyleLibrary library, string styleName)
        {
            if (library == null || string.IsNullOrWhiteSpace(styleName)) return;

            string dotxPath = _repo.GetTemplatePath(library);
            if (File.Exists(dotxPath))
            {
                try
                {
                    _app.OrganizerDelete(
                        Source: dotxPath,
                        Name: styleName,
                        Object: Word.WdOrganizerObject.wdOrganizerObjectStyles);
                }
                catch (Exception ex)
                {
                    Logger.Warn("从 DOTX 删除样式时发生警告（继续清理索引）: " + ex.Message);
                }
            }

            _repo.RemoveStyleEntry(library, styleName);
        }

        private static ConflictResolutionResult ResolveConflictWithBatch(
            string styleName,
            StyleFormatSummary existingFormat,
            StyleFormatSummary incomingFormat,
            Func<string, StyleFormatSummary, StyleFormatSummary, BatchConflictContext, ConflictResolutionResult> conflictResolver,
            BatchConflictContext batchContext,
            string autoRenameSuffix)
        {
            if (batchContext != null && batchContext.HasStickyAction)
            {
                return new ConflictResolutionResult
                {
                    Action = batchContext.StickyAction,
                    NewStyleName = styleName + autoRenameSuffix,
                    ApplyToAll = true
                };
            }

            if (conflictResolver == null)
            {
                return new ConflictResolutionResult { Action = ConflictResolutionAction.Skip };
            }

            var resolution = conflictResolver(styleName, existingFormat, incomingFormat, batchContext);
            if (resolution != null && resolution.ApplyToAll && batchContext != null)
            {
                batchContext.RecordStickyAction(resolution.Action);
            }
            return resolution;
        }

        public bool ShowLibraryInGallery(StyleLibrary library,
            Func<string, StyleFormatSummary, StyleFormatSummary, BatchConflictContext, ConflictResolutionResult> resolver,
            out string message)
        {
            Word.Document document;
            if (!TryGetActiveDocument(out document, out message)) return false;
            using (var scope = new ComReleaseScope())
            {
                scope.Track(document);
                if (!CheckDocumentWritable(document, out message)) return false;
                if (document.Type != Word.WdDocumentType.wdTypeDocument)
                {
                    message = "请在普通 Word 文档中切换样式库。";
                    return false;
                }
                var variables = scope.Track(document.Variables);
                const string key = "StyleHub_NativeGallery_v1";
                Word.Variable marker = null;
                for (int index = 1; index <= variables.Count; index++)
                {
                    var variable = scope.Track(variables[index]);
                    if (variable.Name == key) { marker = variable; break; }
                }
                var undo = scope.Track(_app.UndoRecord);
                undo.StartCustomRecord("StyleHub 切换原生样式库");
                try
                {
                    if (marker != null)
                    {
                        foreach (string record in marker.Value.Split('|'))
                        {
                            var fields = record.Split(',');
                            if (fields.Length == 2 && fields[1] == "unpinned")
                            {
                                var original = scope.Track(FindStyleByName(document, Uri.UnescapeDataString(fields[0])));
                                if (original != null) original.QuickStyle = true;
                                continue;
                            }
                            int priority;
                            if (fields.Length != 4 || !int.TryParse(fields[1], out priority)) continue;
                            var style = scope.Track(FindStyleByName(document, Uri.UnescapeDataString(fields[0])));
                            if (style == null) continue;
                            style.Priority = priority;
                            style.Visibility = fields[2] == "1";
                            style.QuickStyle = fields[3] == "1";
                        }
                        marker.Delete();
                    }
                    var records = new List<string>();
                    var galleryNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var failures = new List<string>();
                    var batch = new BatchConflictContext(true);
                    foreach (var entry in library.Styles.OrderByDescending(item => item.IsQuickStyle))
                    {
                        var existing = scope.Track(FindStyleByName(document, entry.Name));
                        int priority = existing != null ? existing.Priority : 99;
                        bool visible = existing != null && existing.Visibility;
                        bool quick = existing != null && existing.QuickStyle;
                        string status;
                        bool ok = ApplyStyle(library, entry, null, batch, false, delegate(Word.Document target, string name)
                        {
                            var style = scope.Track(FindStyleByName(target, name));
                            if (style == null) throw new InvalidOperationException("找不到同步后的样式：" + name);
                            bool same = string.Equals(name, entry.Name, StringComparison.OrdinalIgnoreCase);
                            records.Add(Uri.EscapeDataString(name) + "," + (same ? priority : 99) + "," +
                                (same && visible ? "1" : "0") + "," + (same && quick ? "1" : "0"));
                            style.Visibility = false;
                            style.QuickStyle = true;
                            style.Priority = entry.IsQuickStyle ? 1 : 2;
                            galleryNames.Add(style.NameLocal);
                        }, true, out status);
                        if (!ok) failures.Add(status);
                    }
                    try
                    {
                        var styles = scope.Track(document.Styles);
                        int count = styles.Count;
                        for (int index = 1; index <= count; index++)
                        {
                            using (var itemScope = new ComReleaseScope())
                            {
                                var style = itemScope.Track(styles[index]);
                                if (style.Type == Word.WdStyleType.wdStyleTypeTable ||
                                    style.Type == Word.WdStyleType.wdStyleTypeList || !style.QuickStyle) continue;
                                string name = style.NameLocal;
                                if (galleryNames.Contains(name)) continue;
                                style.QuickStyle = false;
                                records.Add(Uri.EscapeDataString(name) + ",unpinned");
                            }
                        }
                    }
                    finally
                    {
                        if (records.Count > 0)
                            scope.Track(variables.Add(key, string.Join("|", records.ToArray())));
                    }
                    message = string.Join("\n", failures.ToArray());
                    return failures.Count == 0;
                }
                finally { undo.EndCustomRecord(); }
            }
        }

        private void CopyStyleFromDotxToDocument(string dotxPath, Word.Document targetDoc, string sourceStyleName, string targetStyleName)
        {
            string effectiveSourceDotx = dotxPath;
            string tempDotx = null;
            string effectiveStyleName = sourceStyleName;

            try
            {
                if (!string.Equals(sourceStyleName, targetStyleName, StringComparison.Ordinal))
                {
                    tempDotx = Path.Combine(Path.GetTempPath(), "StyleHub_Rename_" + Guid.NewGuid().ToString("N") + ".dotx");
                    File.Copy(dotxPath, tempDotx, true);
                    RenameStyleInsideDotx(tempDotx, sourceStyleName, targetStyleName);
                    effectiveSourceDotx = tempDotx;
                    effectiveStyleName = targetStyleName;
                }

                try
                {
                    _app.OrganizerCopy(
                        Source: effectiveSourceDotx,
                        Destination: targetDoc.FullName,
                        Name: effectiveStyleName,
                        Object: Word.WdOrganizerObject.wdOrganizerObjectStyles);
                    return;
                }
                catch (COMException comEx)
                {
                    Logger.Warn("OrganizerCopy 直接写入目标文档失败，尝试兼容模式复制: " + comEx.Message);
                }

                CopyStyleViaObjectModelFallback(effectiveSourceDotx, targetDoc, effectiveStyleName);
            }
            finally
            {
                if (!string.IsNullOrEmpty(tempDotx) && File.Exists(tempDotx))
                {
                    try { File.Delete(tempDotx); } catch { }
                }
            }
        }

        private void CopyStyleViaObjectModelFallback(string sourceDotxPath, Word.Document targetDoc, string styleName)
        {
            Word.Document srcDoc = null;
            try
            {
                srcDoc = _app.Documents.Open(
                    FileName: sourceDotxPath,
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    Visible: false);

                var srcStyle = FindStyleByName(srcDoc, styleName);
                if (srcStyle == null)
                    throw new InvalidOperationException("模板中未找到样式：" + styleName);

                try
                {
                    var dstStyle = FindStyleByName(targetDoc, styleName);
                    if (dstStyle == null)
                    {
                        dstStyle = targetDoc.Styles.Add(styleName, srcStyle.Type);
                    }

                    try
                    {
                        dstStyle.Font.NameFarEast = srcStyle.Font.NameFarEast;
                        dstStyle.Font.NameAscii = srcStyle.Font.NameAscii;
                        dstStyle.Font.NameOther = srcStyle.Font.NameOther;
                        dstStyle.Font.Size = srcStyle.Font.Size;
                        dstStyle.Font.Bold = srcStyle.Font.Bold;
                        dstStyle.Font.Italic = srcStyle.Font.Italic;
                        dstStyle.Font.Underline = srcStyle.Font.Underline;
                        dstStyle.Font.Color = srcStyle.Font.Color;

                        if (srcStyle.Type != Word.WdStyleType.wdStyleTypeCharacter)
                        {
                            dstStyle.ParagraphFormat.Alignment = srcStyle.ParagraphFormat.Alignment;
                            dstStyle.ParagraphFormat.LineSpacingRule = srcStyle.ParagraphFormat.LineSpacingRule;
                            dstStyle.ParagraphFormat.LineSpacing = srcStyle.ParagraphFormat.LineSpacing;
                            dstStyle.ParagraphFormat.SpaceBefore = srcStyle.ParagraphFormat.SpaceBefore;
                            dstStyle.ParagraphFormat.SpaceAfter = srcStyle.ParagraphFormat.SpaceAfter;
                            dstStyle.ParagraphFormat.FirstLineIndent = srcStyle.ParagraphFormat.FirstLineIndent;
                            dstStyle.ParagraphFormat.LeftIndent = srcStyle.ParagraphFormat.LeftIndent;
                            dstStyle.ParagraphFormat.RightIndent = srcStyle.ParagraphFormat.RightIndent;
                            dstStyle.ParagraphFormat.OutlineLevel = srcStyle.ParagraphFormat.OutlineLevel;
                        }
                    }
                    finally
                    {
                        ComReleaseScope.SafeRelease(dstStyle);
                    }
                }
                finally
                {
                    ComReleaseScope.SafeRelease(srcStyle);
                }
            }
            finally
            {
                if (srcDoc != null)
                {
                    try { srcDoc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                    ComReleaseScope.SafeRelease(srcDoc);
                }
            }
        }

        private void RenameStyleInsideDotx(string dotxPath, string oldName, string newName)
        {
            try
            {
                _app.OrganizerRename(
                    Source: dotxPath,
                    Name: oldName,
                    NewName: newName,
                    Object: Word.WdOrganizerObject.wdOrganizerObjectStyles);
            }
            catch (Exception ex)
            {
                Logger.Error("OrganizerRename 失败: " + oldName + " -> " + newName, ex);
                throw;
            }
        }

        /// <summary>
        /// 收集样式的 BasedOn 基样式链以及自定义 NextParagraphStyle 依赖，确保跨文档联动完整。
        /// </summary>
        private List<string> CollectStyleDependencies(Word.Document doc, Word.Style style)
        {
            var chain = new List<string>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            visited.Add(style.NameLocal);

            // 1. 收集 BasedOn 继承链
            Word.Style current = style;
            bool ownsCurrent = false;
            int depth = 0;

            while (depth < 8)
            {
                depth++;
                Word.Style baseStyle = null;
                try
                {
                    object baseObj = current.get_BaseStyle();
                    baseStyle = baseObj as Word.Style;
                    if (baseStyle == null) break;

                    string baseName = baseStyle.NameLocal;
                    if (string.IsNullOrWhiteSpace(baseName) || visited.Contains(baseName))
                        break;

                    visited.Add(baseName);
                    if (!baseStyle.BuiltIn)
                    {
                        chain.Insert(0, baseName);
                    }

                    if (ownsCurrent) ComReleaseScope.SafeRelease(current);
                    current = baseStyle;
                    ownsCurrent = true;
                    baseStyle = null;
                }
                catch
                {
                    break;
                }
                finally
                {
                    if (baseStyle != null) ComReleaseScope.SafeRelease(baseStyle);
                }
            }

            if (ownsCurrent) ComReleaseScope.SafeRelease(current);

            // 2. 收集自定义 NextParagraphStyle 后续段落样式
            Word.Style nextStyle = null;
            try
            {
                nextStyle = style.get_NextParagraphStyle() as Word.Style;
                if (nextStyle != null && !nextStyle.BuiltIn)
                {
                    string nextName = nextStyle.NameLocal;
                    if (!string.IsNullOrWhiteSpace(nextName) && !visited.Contains(nextName))
                    {
                        visited.Add(nextName);
                        chain.Add(nextName);
                    }
                }
            }
            catch { }
            finally
            {
                ComReleaseScope.SafeRelease(nextStyle);
            }

            return chain;
        }

        private static Word.Style FindStyleByName(Word.Document doc, string styleName)
        {
            if (doc == null || string.IsNullOrWhiteSpace(styleName)) return null;
            try
            {
                return doc.Styles[styleName];
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 重命名冲突时，若目标名称在文档中已存在，则追加递增序号，
        /// 避免批量“全部重命名”静默覆盖已有样式。
        /// </summary>
        private static string MakeUniqueStyleName(Word.Document doc, string desiredName)
        {
            if (doc == null || string.IsNullOrWhiteSpace(desiredName)) return desiredName;
            if (FindStyleByName(doc, desiredName) == null) return desiredName;

            for (int i = 2; i < 1000; i++)
            {
                string candidate = desiredName + "_" + i;
                if (FindStyleByName(doc, candidate) == null) return candidate;
            }

            return desiredName + "_" + Guid.NewGuid().ToString("N").Substring(0, 6);
        }

        /// <summary>
        /// 库隔离命名：同名样式在文档中已有不同定义时，写入“样式名-库名”，
        /// 例如“目录标题-长大”，从而不改动文档原有同名样式。
        /// </summary>
        public static string BuildIsolatedStyleName(string styleName, string libraryName)
        {
            string suffix = (libraryName ?? "").Trim();
            // 去掉“样式库/毕业论文”这类通用后缀，得到短标识，如“长大毕业论文”→“长大”。
            string[] genericWords = new[]
            {
                "毕业论文", "毕业设计", "学位论文", "学术论文", "期刊论文",
                "样式库", "样式集", "样式", "模板", "格式", "报告", "论文", "库"
            };
            bool stripped = true;
            while (stripped)
            {
                stripped = false;
                foreach (string generic in genericWords)
                {
                    if (suffix.Length > generic.Length &&
                        suffix.EndsWith(generic, StringComparison.OrdinalIgnoreCase))
                    {
                        suffix = suffix.Substring(0, suffix.Length - generic.Length).Trim();
                        stripped = true;
                        break;
                    }
                }
            }
            foreach (char invalid in new[] { '\\', '/', ':', ';', '"', '?', '|', ',', '\t', '\r', '\n' })
            {
                suffix = suffix.Replace(invalid, '_');
            }
            if (suffix.Length > 20) suffix = suffix.Substring(0, 20).Trim();
            if (suffix.Length == 0) suffix = "StyleHub";
            return styleName + "-" + suffix;
        }

        /// <summary>
        /// 批量导入/提取需要重命名时，避免覆盖 DOTX 模板中已有的同名样式。
        /// </summary>
        private string MakeUniqueDotxStyleName(string dotxPath, string desiredName)
        {
            if (string.IsNullOrWhiteSpace(desiredName)) return desiredName;
            if (!DotxContainsStyle(dotxPath, desiredName)) return desiredName;

            for (int i = 2; i < 1000; i++)
            {
                string candidate = desiredName + "_" + i;
                if (!DotxContainsStyle(dotxPath, candidate)) return candidate;
            }

            return desiredName + "_" + Guid.NewGuid().ToString("N").Substring(0, 6);
        }

        private bool DotxContainsStyle(string dotxPath, string styleName)
        {
            // 直接读取 OOXML 包内 styles.xml，避免为检查重名而打开额外的 Word 文档
            // （打开 DOTX 会触发模板对话框并阻塞隐藏实例）。
            try
            {
                using (var fs = new FileStream(dotxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var zip = new System.IO.Compression.ZipArchive(fs, System.IO.Compression.ZipArchiveMode.Read))
                {
                    var entry = zip.GetEntry("word/styles.xml");
                    if (entry == null) return false;

                    using (var stream = entry.Open())
                    {
                        var doc = System.Xml.Linq.XDocument.Load(stream);
                        System.Xml.Linq.XNamespace w =
                            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                        foreach (var style in doc.Descendants(w + "style"))
                        {
                            var name = style.Element(w + "name");
                            if (name == null) continue;
                            var val = (string)name.Attribute(w + "val");
                            if (string.Equals(val, styleName, StringComparison.OrdinalIgnoreCase))
                                return true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Warn("检查模板同名样式失败（按不存在处理）: " + styleName + " - " + ex.Message);
            }
            return false;
        }

        private static DocumentStyleCandidate BuildCandidate(Word.Style st)
        {
            return new DocumentStyleCandidate
            {
                Name = st.NameLocal,
                Kind = ConvertStyleKind(st.Type),
                BuiltIn = st.BuiltIn,
                InUse = st.InUse,
                Format = ExtractFormatSummary(st)
            };
        }

        private static StyleKind ConvertStyleKind(Word.WdStyleType type)
        {
            switch (type)
            {
                case Word.WdStyleType.wdStyleTypeCharacter:
                    return StyleKind.Character;
                case Word.WdStyleType.wdStyleTypeLinked:
                    return StyleKind.Linked;
                default:
                    return StyleKind.Paragraph;
            }
        }

        private static StyleFormatSummary ExtractFormatSummary(Word.Style st)
        {
            var summary = new StyleFormatSummary();
            try
            {
                var font = st.Font;
                try
                {
                    summary.FontNameFarEast = SafeString(delegate { return font.NameFarEast; });
                    summary.FontNameAscii = SafeString(delegate { return font.NameAscii; });
                    summary.FontSize = SafeFloat(delegate { return font.Size; });
                    summary.Bold = SafeInt(delegate { return font.Bold; }) == -1;
                    summary.Italic = SafeInt(delegate { return font.Italic; }) == -1;
                    summary.Underline = SafeInt(delegate { return (int)font.Underline; }) != 0;
                    summary.ColorHex = ConvertWdColorToHex(SafeInt(delegate { return (int)font.Color; }));
                }
                finally
                {
                    ComReleaseScope.SafeRelease(font);
                }

                if (st.Type != Word.WdStyleType.wdStyleTypeCharacter)
                {
                    var pf = st.ParagraphFormat;
                    try
                    {
                        summary.Alignment = ConvertAlignment(pf.Alignment);
                        summary.LineSpacingRule = SafeInt(delegate { return (int)pf.LineSpacingRule; });
                        summary.LineSpacing = SafeFloat(delegate { return pf.LineSpacing; });
                        summary.SpaceBefore = SafeFloat(delegate { return pf.SpaceBefore; });
                        summary.SpaceAfter = SafeFloat(delegate { return pf.SpaceAfter; });
                        summary.FirstLineIndent = SafeFloat(delegate { return pf.FirstLineIndent; });
                        summary.LeftIndent = SafeFloat(delegate { return pf.LeftIndent; });
                        summary.RightIndent = SafeFloat(delegate { return pf.RightIndent; });
                        int rawLevel = SafeInt(delegate { return (int)pf.OutlineLevel; });
                        summary.OutlineLevel = (rawLevel >= 1 && rawLevel <= 9) ? rawLevel : 0;
                    }
                    finally
                    {
                        ComReleaseScope.SafeRelease(pf);
                    }
                }

                try
                {
                    var baseStyle = st.get_BaseStyle() as Word.Style;
                    if (baseStyle != null)
                    {
                        summary.BasedOn = baseStyle.NameLocal;
                        ComReleaseScope.SafeRelease(baseStyle);
                    }
                }
                catch { }

                try
                {
                    var nextStyle = st.get_NextParagraphStyle() as Word.Style;
                    if (nextStyle != null)
                    {
                        summary.NextParagraphStyle = nextStyle.NameLocal;
                        ComReleaseScope.SafeRelease(nextStyle);
                    }
                }
                catch { }
            }
            catch (Exception ex)
            {
                Logger.Warn("提取样式格式摘要时发生部分异常: " + ex.Message);
            }

            return summary;
        }

        private static string ConvertAlignment(Word.WdParagraphAlignment alignment)
        {
            switch (alignment)
            {
                case Word.WdParagraphAlignment.wdAlignParagraphLeft: return "左对齐";
                case Word.WdParagraphAlignment.wdAlignParagraphCenter: return "居中";
                case Word.WdParagraphAlignment.wdAlignParagraphRight: return "右对齐";
                case Word.WdParagraphAlignment.wdAlignParagraphJustify: return "两端对齐";
                case Word.WdParagraphAlignment.wdAlignParagraphDistribute: return "分散对齐";
                default: return "";
            }
        }

        private static string ConvertWdColorToHex(int wdColor)
        {
            if (wdColor == -16777216 || wdColor == 0) return "#000000";
            int r = wdColor & 0xFF;
            int g = (wdColor >> 8) & 0xFF;
            int b = (wdColor >> 16) & 0xFF;
            return string.Format("#{0:X2}{1:X2}{2:X2}", r, g, b);
        }

        private static string SafeString(Func<string> getter)
        {
            try { return getter() ?? ""; } catch { return ""; }
        }

        private static float SafeFloat(Func<float> getter)
        {
            try
            {
                float val = getter();
                return Math.Abs(val) > 99999 ? 0f : val;
            }
            catch { return 0f; }
        }

        private static int SafeInt(Func<int> getter)
        {
            try { return getter(); } catch { return 0; }
        }
    }
}
