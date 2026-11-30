using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using StyleHub.Core;
using StyleHub.Models;

namespace StyleHub.UI
{
    [ComVisible(true)]
    public class StyleHubRibbon : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI _ribbon;

        /// <summary>功能区分类筛选的“伪分类”，用于“全部/快捷”两种视图。</summary>
        private const string CategoryAll = "全部";
        private const string CategoryQuick = "快捷";
        private string _categoryFilter = CategoryAll;

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("StyleHub.UI.StyleHubRibbon.xml");
        }

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
        }

        public void Invalidate()
        {
            try
            {
                if (_ribbon != null)
                {
                    _ribbon.Invalidate();
                }
            }
            catch { }
        }

        public void InvalidateScenarioCards()
        {
            try
            {
                if (_ribbon != null)
                {
                    _ribbon.InvalidateControl("ddScenarioLibrary");
                    _ribbon.InvalidateControl("ddScenarioCategory");
                    _ribbon.InvalidateControl("galScenarioStyles");
                    _ribbon.InvalidateControl("ddHomeLibrary");
                    _ribbon.InvalidateControl("btnHomeQuick1Tab");
                    _ribbon.InvalidateControl("btnHomeQuick2Tab");
                    _ribbon.InvalidateControl("btnHomeQuick3Tab");
                }
            }
            catch { }
        }

        public bool GetTaskPanePressed(Office.IRibbonControl control)
        {
            return Globals.ThisAddIn != null
                && Globals.ThisAddIn.StyleHubTaskPane != null
                && Globals.ThisAddIn.StyleHubTaskPane.Visible;
        }

        public void OnTogglePaneClick(Office.IRibbonControl control, bool pressed)
        {
            if (Globals.ThisAddIn == null) return;
            if (Globals.ThisAddIn.StyleHubTaskPane != null)
            {
                Globals.ThisAddIn.StyleHubTaskPane.Visible = pressed;
                if (pressed && Globals.ThisAddIn.TaskPaneControl != null)
                {
                    Globals.ThisAddIn.EnsureTaskPaneWidth();
                    Globals.ThisAddIn.TaskPaneControl.ReloadAll();
                }
            }
        }

        public void OnCollectCurrentClick(Office.IRibbonControl control)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.StyleService == null || addIn.Repository == null) return;

            string err;
            var candidate = addIn.StyleService.GetCurrentSelectionStyle(out err);
            if (candidate == null)
            {
                MessageBox.Show(err ?? "未识别到当前样式。", "收藏当前样式", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var activeLib = addIn.Repository.GetActiveLibrary();
            string msg;
            bool ok = addIn.StyleService.CollectStyleToLibrary(
                null,
                candidate.Name,
                activeLib,
                addIn.Repository.Settings.DefaultCategory,
                ShowConflictDialog,
                null,
                out msg);

            MessageBox.Show(msg, "收藏当前样式", MessageBoxButtons.OK, ok ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            if (ok) addIn.RefreshUI();
        }

        public void OnExtractDocStylesClick(Office.IRibbonControl control)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.StyleService == null || addIn.Repository == null) return;

            Microsoft.Office.Interop.Word.Document doc;
            string err;
            if (!addIn.StyleService.TryGetActiveDocument(out doc, out err))
            {
                MessageBox.Show(err, "提取文档样式", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                var candidates = addIn.StyleService.ListDocumentStyles(doc, true);
                using (var dlg = new StylePickerDialog("提取当前文档样式", candidates, addIn.Repository))
                {
                    if (dlg.ShowDialog() == DialogResult.OK && dlg.SelectedStyles.Count > 0)
                    {
                        var targetLib = dlg.TargetLibrary ?? addIn.Repository.GetActiveLibrary();
                        var batchCtx = new BatchConflictContext(dlg.SelectedStyles.Count > 1);
                        int successCount = 0;
                        int skipCount = 0;
                        foreach (var item in dlg.SelectedStyles)
                        {
                            string msg;
                            if (addIn.StyleService.CollectStyleToLibrary(null, item.Name, targetLib, dlg.CategoryName, ShowConflictDialog, batchCtx, out msg))
                                successCount++;
                            else
                                skipCount++;
                        }

                        addIn.RefreshUI();
                        MessageBox.Show(
                            string.Format("提取完成：成功收藏 {0} 个样式，跳过/失败 {1} 个。", successCount, skipCount),
                            "提取文档样式",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                }
            }
            finally
            {
                ComReleaseScope.SafeRelease(doc);
            }
        }

        public void OnImportStylesClick(Office.IRibbonControl control)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.StyleService == null || addIn.Repository == null) return;

            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "选择要导入样式的 Word 文档或模板";
                ofd.Filter = "Word 文档与模板 (*.docx;*.dotx)|*.docx;*.dotx|Word 文档 (*.docx)|*.docx|Word 模板 (*.dotx)|*.dotx";
                ofd.Multiselect = false;

                if (ofd.ShowDialog() != DialogResult.OK) return;

                try
                {
                    var candidates = addIn.StyleService.ReadStylesFromExternalFile(ofd.FileName, true);
                    using (var dlg = new StylePickerDialog("从外部文件导入样式 - " + Path.GetFileName(ofd.FileName), candidates, addIn.Repository))
                    {
                        if (dlg.ShowDialog() == DialogResult.OK && dlg.SelectedStyles.Count > 0)
                        {
                            var targetLib = dlg.TargetLibrary ?? addIn.Repository.GetActiveLibrary();
                            var batchCtx = new BatchConflictContext(dlg.SelectedStyles.Count > 1);
                            int successCount = 0;
                            int skipCount = 0;
                            foreach (var item in dlg.SelectedStyles)
                            {
                                string msg;
                                if (addIn.StyleService.CollectStyleToLibrary(ofd.FileName, item.Name, targetLib, dlg.CategoryName, ShowConflictDialog, batchCtx, out msg))
                                    successCount++;
                                else
                                    skipCount++;
                            }

                            addIn.RefreshUI();
                            MessageBox.Show(
                                string.Format("导入完成：成功导入 {0} 个样式，跳过/失败 {1} 个。", successCount, skipCount),
                                "导入样式",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Logger.Error("从外部文件导入样式失败", ex);
                    MessageBox.Show("读取外部文件失败：\n" + ex.Message, "导入样式", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        public void OnManageLibrariesClick(Office.IRibbonControl control)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.Repository == null) return;

            using (var dlg = new LibraryManagerDialog(addIn.Repository))
            {
                dlg.ShowDialog();
                addIn.RefreshUI();
            }
        }

        public void OnSyncLibraryClick(Office.IRibbonControl control)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.Repository == null || addIn.StyleService == null) return;

            var activeLib = addIn.Repository.GetActiveLibrary();
            if (activeLib == null || activeLib.Styles == null || activeLib.Styles.Count == 0)
            {
                MessageBox.Show("当前样式库为空，请先收藏或导入样式。", "同步整库", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var confirm = MessageBox.Show(
                string.Format("确定将样式库“{0}”中的全部 {1} 个样式同步至当前文档的样式列表吗？\n（不会改动当前正文选区，如遇同名不同定义将弹出确认）", activeLib.Name, activeLib.Styles.Count),
                "同步整库到当前文档",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            int synced, skipped;
            string msg;
            bool ok = addIn.StyleService.SyncLibraryToActiveDocument(activeLib, ShowConflictDialog, out synced, out skipped, out msg);
            MessageBox.Show(msg, "同步整库", MessageBoxButtons.OK, ok ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }

        public string GetQuickStylesMenuContent(Office.IRibbonControl control)
        {
            var sb = new StringBuilder();
            sb.Append("<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">");

            var addIn = Globals.ThisAddIn;
            StyleLibrary activeLib = (addIn != null && addIn.Repository != null) ? addIn.Repository.GetActiveLibrary() : null;
            var quickStyles = (addIn != null && addIn.Repository != null) ? addIn.Repository.GetQuickStyles(activeLib) : null;

            if (quickStyles == null || quickStyles.Count == 0)
            {
                sb.Append("<button id=\"btnNoQuickStyle\" label=\"（暂无快捷样式，请在侧边栏中设为快捷）\" enabled=\"false\" />");
            }
            else
            {
                sb.AppendFormat("<menuSeparator id=\"sepLib\" title=\"当前样式库：{0}\" />",
                    SecurityElement.Escape(activeLib.Name));

                for (int i = 0; i < quickStyles.Count; i++)
                {
                    var st = quickStyles[i];
                    string label = string.Format("{0} [{1}]", st.Name, st.KindDisplayName);
                    string desc = st.Format != null ? st.Format.ToReadableDescription() : "";
                    sb.AppendFormat(
                        "<button id=\"btnQuickStyle_{0}\" label=\"{1}\" tag=\"{2}\" supertip=\"{3}\" imageMso=\"StylesPane\" onAction=\"OnQuickStyleItemClick\" />",
                        i,
                        SecurityElement.Escape(label),
                        SecurityElement.Escape(st.Name),
                        SecurityElement.Escape(desc));
                }
            }

            sb.Append("</menu>");
            return sb.ToString();
        }

        public void OnQuickStyleItemClick(Office.IRibbonControl control)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.Repository == null || addIn.StyleService == null) return;

            string styleName = control.Tag;
            var activeLib = addIn.Repository.GetActiveLibrary();
            if (activeLib == null || activeLib.Styles == null) return;

            var entry = activeLib.Styles.FirstOrDefault(s =>
                string.Equals(s.Name, styleName, StringComparison.OrdinalIgnoreCase));

            if (entry == null) return;

            string msg;
            bool ok = addIn.StyleService.ApplyStyleToActiveSelectionIsolated(activeLib, entry, true, out msg);
            if (!ok)
            {
                MessageBox.Show(msg, "应用快捷样式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ---------- V1.2 场景样式库：库切换 / 分类筛选 / 横向卡片 ----------

        private List<StyleLibrary> GetLibraries()
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.Repository == null) return new List<StyleLibrary>();
            var index = addIn.Repository.IndexData;
            if (index == null || index.Libraries == null) return new List<StyleLibrary>();
            return index.Libraries;
        }

        private StyleLibrary GetActiveLibrary()
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.Repository == null) return null;
            return addIn.Repository.GetActiveLibrary();
        }

        public int GetScenarioLibraryItemCount(Office.IRibbonControl control)
        {
            return GetLibraries().Count;
        }

        public string GetScenarioLibraryItemLabel(Office.IRibbonControl control, int index)
        {
            var libs = GetLibraries();
            if (index < 0 || index >= libs.Count) return "";
            return libs[index].Name ?? "";
        }

        public string GetScenarioLibraryItemScreentip(Office.IRibbonControl control, int index)
        {
            var libs = GetLibraries();
            if (index < 0 || index >= libs.Count) return "";
            var lib = libs[index];
            int count = lib.Styles != null ? lib.Styles.Count : 0;
            return string.Format("{0}（{1} 个样式）", lib.Name, count);
        }

        public int GetScenarioLibrarySelectedIndex(Office.IRibbonControl control)
        {
            var libs = GetLibraries();
            var active = GetActiveLibrary();
            if (active == null) return libs.Count > 0 ? 0 : -1;
            for (int i = 0; i < libs.Count; i++)
            {
                if (string.Equals(libs[i].Id, active.Id, StringComparison.OrdinalIgnoreCase)) return i;
            }
            return -1;
        }

        public void OnScenarioLibrarySelected(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            ApplyLibrarySelection(selectedId, selectedIndex, true);
        }

        /// <summary>
        /// “开始”页签样式库下拉：切库后只刷新整库卡片，不改变“样式中心”的分类筛选。
        /// </summary>
        public void OnHomeLibrarySelected(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            ApplyLibrarySelection(selectedId, selectedIndex, false);
        }

        private void ApplyLibrarySelection(string selectedId, int selectedIndex, bool resetCategoryFilter)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.Repository == null) return;

            var libs = GetLibraries();
            StyleLibrary selected = null;
            if (!string.IsNullOrWhiteSpace(selectedId))
            {
                selected = libs.FirstOrDefault(l =>
                    string.Equals(l.Id, selectedId, StringComparison.OrdinalIgnoreCase));
            }
            if (selected == null && selectedIndex >= 0 && selectedIndex < libs.Count)
            {
                selected = libs[selectedIndex];
            }
            if (selected == null) return;

            addIn.Repository.SetActiveLibrary(selected.Id);
            addIn.ShowNativeGallery(selected);
            if (resetCategoryFilter)
            {
                _categoryFilter = CategoryAll;
            }

            // 让侧栏与卡片同步到同一个活动库，避免两套入口显示不一致。
            if (addIn.TaskPaneControl != null)
            {
                addIn.TaskPaneControl.ReloadAll(resetCategoryFilter);
            }
            Invalidate();
        }

        private List<string> GetCategoryOptions()
        {
            var options = new List<string> { CategoryAll, CategoryQuick };
            var active = GetActiveLibrary();
            if (active != null && active.Styles != null)
            {
                var addIn = Globals.ThisAddIn;
                if (addIn != null && addIn.Repository != null)
                {
                    foreach (string cat in addIn.Repository.GetDistinctCategories(active))
                    {
                        if (!string.IsNullOrWhiteSpace(cat) &&
                            !options.Exists(o => string.Equals(o, cat, StringComparison.CurrentCultureIgnoreCase)))
                        {
                            options.Add(cat);
                        }
                    }
                }
            }
            return options;
        }

        public int GetCategoryItemCount(Office.IRibbonControl control)
        {
            return GetCategoryOptions().Count;
        }

        public string GetCategoryItemLabel(Office.IRibbonControl control, int index)
        {
            var options = GetCategoryOptions();
            if (index < 0 || index >= options.Count) return "";
            return options[index];
        }

        public int GetCategorySelectedIndex(Office.IRibbonControl control)
        {
            var options = GetCategoryOptions();
            for (int i = 0; i < options.Count; i++)
            {
                if (string.Equals(options[i], _categoryFilter, StringComparison.CurrentCultureIgnoreCase))
                    return i;
            }
            return 0;
        }

        public void OnCategorySelected(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            var options = GetCategoryOptions();
            string selected = null;
            if (!string.IsNullOrWhiteSpace(selectedId) &&
                options.Exists(o => string.Equals(o, selectedId, StringComparison.CurrentCultureIgnoreCase)))
            {
                selected = options.First(o => string.Equals(o, selectedId, StringComparison.CurrentCultureIgnoreCase));
            }
            if (selected == null && selectedIndex >= 0 && selectedIndex < options.Count)
            {
                selected = options[selectedIndex];
            }
            if (selected == null) return;

            _categoryFilter = selected;
            Invalidate();
        }

        /// <summary>
        /// 由任务窗格触发的分类筛选，与功能区“分类”下拉保持同一状态。
        /// </summary>
        public void SetCategoryFilter(string category)
        {
            if (string.IsNullOrWhiteSpace(category)) return;
            var options = GetCategoryOptions();
            var match = options.FirstOrDefault(o =>
                string.Equals(o, category, StringComparison.CurrentCultureIgnoreCase));
            if (match == null) return;
            _categoryFilter = match;
            Invalidate();
        }

        /// <summary>
        /// 当前筛选条件下应显示的样式卡片，顺序与 Gallery 索引一一对应。
        /// </summary>
        private List<StyleEntry> GetVisibleStyles()
        {
            var result = new List<StyleEntry>();
            var active = GetActiveLibrary();
            if (active == null || active.Styles == null) return result;

            IEnumerable<StyleEntry> query = active.Styles;
            if (string.Equals(_categoryFilter, CategoryQuick, StringComparison.CurrentCultureIgnoreCase))
            {
                query = query.Where(s => s.IsQuickStyle);
            }
            else if (!string.IsNullOrWhiteSpace(_categoryFilter) &&
                     !string.Equals(_categoryFilter, CategoryAll, StringComparison.CurrentCultureIgnoreCase))
            {
                query = query.Where(s =>
                    string.Equals(
                        string.IsNullOrWhiteSpace(s.Category) ? "未分类" : s.Category.Trim(),
                        _categoryFilter,
                        StringComparison.CurrentCultureIgnoreCase));
            }

            foreach (var entry in query
                .OrderByDescending(s => s.IsQuickStyle)
                .ThenBy(s => s.Category ?? "")
                .ThenBy(s => s.Name ?? ""))
            {
                result.Add(entry);
            }
            return result;
        }

        /// <summary>
        /// “开始”选项卡的 3 个常驻快捷槽位：优先显示 IsQuickStyle 条目，
        /// 不足时用当前库的其他样式补齐，空库则为禁用占位。
        /// </summary>
        private List<StyleEntry> GetHomeQuickSlots()
        {
            var order = new List<StyleEntry>();
            var active = GetActiveLibrary();
            if (active == null || active.Styles == null) return order;

            foreach (var entry in active.Styles.Where(s => s.IsQuickStyle)
                .OrderBy(s => s.Category ?? "")
                .ThenBy(s => s.Name ?? ""))
            {
                order.Add(entry);
            }
            foreach (var entry in active.Styles.Where(s => !s.IsQuickStyle)
                .OrderBy(s => s.Category ?? "")
                .ThenBy(s => s.Name ?? ""))
            {
                order.Add(entry);
            }
            return order;
        }

        private StyleEntry GetHomeQuickSlot(int index)
        {
            var slots = GetHomeQuickSlots();
            return (index >= 0 && index < slots.Count) ? slots[index] : null;
        }

        public string GetHomeQuick1Label(Office.IRibbonControl control) { return GetHomeQuickLabel(0); }
        public string GetHomeQuick2Label(Office.IRibbonControl control) { return GetHomeQuickLabel(1); }
        public string GetHomeQuick3Label(Office.IRibbonControl control) { return GetHomeQuickLabel(2); }
        public object GetHomeQuick1Image(Office.IRibbonControl control) { return GetHomeQuickImage(0); }
        public object GetHomeQuick2Image(Office.IRibbonControl control) { return GetHomeQuickImage(1); }
        public object GetHomeQuick3Image(Office.IRibbonControl control) { return GetHomeQuickImage(2); }
        public bool GetHomeQuick1Enabled(Office.IRibbonControl control) { return GetHomeQuickSlot(0) != null; }
        public bool GetHomeQuick2Enabled(Office.IRibbonControl control) { return GetHomeQuickSlot(1) != null; }
        public bool GetHomeQuick3Enabled(Office.IRibbonControl control) { return GetHomeQuickSlot(2) != null; }
        public string GetHomeQuick1Screentip(Office.IRibbonControl control) { return GetHomeQuickScreentip(0); }
        public string GetHomeQuick2Screentip(Office.IRibbonControl control) { return GetHomeQuickScreentip(1); }
        public string GetHomeQuick3Screentip(Office.IRibbonControl control) { return GetHomeQuickScreentip(2); }
        public string GetHomeQuick1Supertip(Office.IRibbonControl control) { return GetHomeQuickSupertip(0); }
        public string GetHomeQuick2Supertip(Office.IRibbonControl control) { return GetHomeQuickSupertip(1); }
        public string GetHomeQuick3Supertip(Office.IRibbonControl control) { return GetHomeQuickSupertip(2); }

        private string GetHomeQuickLabel(int index)
        {
            var entry = GetHomeQuickSlot(index);
            return entry == null ? "（暂无样式）" : (entry.Name ?? "");
        }

        private string GetHomeQuickScreentip(int index)
        {
            var entry = GetHomeQuickSlot(index);
            if (entry == null) return "当前样式库为空，请先在 StyleHub 中收藏或导入样式。";
            string cat = string.IsNullOrWhiteSpace(entry.Category) ? "未分类" : entry.Category;
            return string.Format("{0}（{1}）", entry.Name, cat);
        }

        private string GetHomeQuickSupertip(int index)
        {
            var entry = GetHomeQuickSlot(index);
            if (entry == null) return "当前样式库为空。";
            string desc = entry.Format != null ? entry.Format.ToReadableDescription() : "无格式详情";
            return string.Format("{0}\n分类：{1}\n{2}\n\n单击应用到当前选区。", entry.Name,
                string.IsNullOrWhiteSpace(entry.Category) ? "未分类" : entry.Category, desc);
        }

        private object GetHomeQuickImage(int index)
        {
            var entry = GetHomeQuickSlot(index);
            if (entry == null) return null;
            bool active = IsStyleActiveInSelection(entry);
            using (var image = StylePreviewRenderer.RenderButtonPreview(entry, active, 48, 48))
            {
                return RibbonPictureConverter.ToPicture(image);
            }
        }

        public void OnHomeQuick1Click(Office.IRibbonControl control) { ApplyHomeQuickSlot(0); }
        public void OnHomeQuick2Click(Office.IRibbonControl control) { ApplyHomeQuickSlot(1); }
        public void OnHomeQuick3Click(Office.IRibbonControl control) { ApplyHomeQuickSlot(2); }

        private void ApplyHomeQuickSlot(int index)
        {
            var entry = GetHomeQuickSlot(index);
            if (entry == null) return;

            var addIn = Globals.ThisAddIn;
            var activeLib = GetActiveLibrary();
            if (addIn == null || addIn.StyleService == null || activeLib == null) return;

            string msg;
            bool ok = addIn.StyleService.ApplyStyleToActiveSelectionIsolated(activeLib, entry, true, out msg);
            if (!ok && !string.IsNullOrWhiteSpace(msg))
            {
                MessageBox.Show(msg, "应用样式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            InvalidateScenarioCards();
        }

        public void OnOpenStyleHubTabClick(Office.IRibbonControl control)
        {
            try
            {
                if (_ribbon != null) _ribbon.ActivateTab("TabStyleHub");
            }
            catch { }
        }

        public int GetCardItemCount(Office.IRibbonControl control)
        {
            return GetVisibleStyles().Count;
        }

        public string GetCardItemLabel(Office.IRibbonControl control, int index)
        {
            var styles = GetVisibleStyles();
            if (index < 0 || index >= styles.Count) return "";
            return styles[index].Name ?? "";
        }

        public string GetCardItemScreentip(Office.IRibbonControl control, int index)
        {
            var styles = GetVisibleStyles();
            if (index < 0 || index >= styles.Count) return "";
            var entry = styles[index];
            return entry.Name + (entry.IsQuickStyle ? "（快捷）" : "");
        }

        public string GetCardItemSupertip(Office.IRibbonControl control, int index)
        {
            var styles = GetVisibleStyles();
            if (index < 0 || index >= styles.Count) return "";
            return GetCardSupertip(styles[index]);
        }

        private static string GetCardSupertip(StyleEntry entry)
        {
            if (entry == null) return "";
            string desc = entry.Format != null ? entry.Format.ToReadableDescription() : "无格式详情";
            string cat = string.IsNullOrWhiteSpace(entry.Category) ? "未分类" : entry.Category;
            return string.Format("分类：{0}\n{1}\n\n单击应用到当前选区。", cat, desc);
        }

        public object GetCardItemImage(Office.IRibbonControl control, int index)
        {
            var styles = GetVisibleStyles();
            if (index < 0 || index >= styles.Count) return null;
            bool active = IsStyleActiveInSelection(styles[index]);
            using (var image = StylePreviewRenderer.RenderCard(styles[index], active, 112, 58))
            {
                return RibbonPictureConverter.ToPicture(image);
            }
        }

        public int GetCardSelectedIndex(Office.IRibbonControl control)
        {
            var styles = GetVisibleStyles();
            for (int i = 0; i < styles.Count; i++)
            {
                if (IsStyleActiveInSelection(styles[i])) return i;
            }
            return -1;
        }

        public string GetScenarioLibraryMenuContent(Office.IRibbonControl control)
        {
            var sb = new StringBuilder();
            sb.Append("<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">");

            var libs = GetLibraries();
            var active = GetActiveLibrary();
            if (libs.Count == 0)
            {
                sb.Append("<button id=\"btnNoLibrary\" label=\"（暂无样式库）\" enabled=\"false\" />");
            }
            else
            {
                for (int i = 0; i < libs.Count; i++)
                {
                    var lib = libs[i];
                    var styleCount = lib.Styles != null ? lib.Styles.Count : 0;
                    var label = string.Format("{0}{1}（{2} 个样式）",
                        active != null && string.Equals(lib.Id, active.Id, StringComparison.OrdinalIgnoreCase) ? "✓ " : "",
                        lib.Name,
                        styleCount);
                    sb.AppendFormat(
                        "<button id=\"btnLib_{0}\" label=\"{1}\" tag=\"{2}\" imageMso=\"{3}\" onAction=\"OnScenarioLibraryItemClick\" />",
                        i,
                        SecurityElement.Escape(label),
                        SecurityElement.Escape(lib.Id),
                        active != null && string.Equals(lib.Id, active.Id, StringComparison.OrdinalIgnoreCase) ? "CheckMark" : "StylesPane");
                }
            }

            sb.Append("</menu>");
            return sb.ToString();
        }

        public void OnScenarioLibraryItemClick(Office.IRibbonControl control)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.Repository == null || control == null) return;

            string libraryId = control.Tag;
            var library = GetLibraries().FirstOrDefault(l =>
                string.Equals(l.Id, libraryId, StringComparison.OrdinalIgnoreCase));
            if (library == null) return;

            addIn.Repository.SetActiveLibrary(library.Id);
            _categoryFilter = CategoryAll;
            if (addIn.TaskPaneControl != null)
            {
                addIn.TaskPaneControl.ReloadAll();
            }
            Invalidate();
        }

        public string GetScenarioCategoryMenuContent(Office.IRibbonControl control)
        {
            var sb = new StringBuilder();
            sb.Append("<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">");

            var options = GetCategoryOptions();
            for (int i = 0; i < options.Count; i++)
            {
                var option = options[i];
                var label = string.Format("{0}{1}",
                    string.Equals(option, _categoryFilter, StringComparison.CurrentCultureIgnoreCase) ? "✓ " : "",
                    option);
                sb.AppendFormat(
                    "<button id=\"btnCategory_{0}\" label=\"{1}\" tag=\"{2}\" imageMso=\"{3}\" onAction=\"OnScenarioCategoryItemClick\" />",
                    i,
                    SecurityElement.Escape(label),
                    SecurityElement.Escape(option),
                    string.Equals(option, _categoryFilter, StringComparison.CurrentCultureIgnoreCase) ? "CheckMark" : "Sort");
            }

            sb.Append("</menu>");
            return sb.ToString();
        }

        public void OnScenarioCategoryItemClick(Office.IRibbonControl control)
        {
            if (control == null) return;
            var options = GetCategoryOptions();
            var selected = options.FirstOrDefault(o =>
                string.Equals(o, control.Tag, StringComparison.CurrentCultureIgnoreCase));
            if (selected == null) return;
            _categoryFilter = selected;
            Invalidate();
        }

        public string GetScenarioCardsMenuContent(Office.IRibbonControl control)
        {
            var sb = new StringBuilder();
            sb.Append("<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">");

            var active = GetActiveLibrary();
            sb.AppendFormat("<menuSeparator id=\"sepScenarioCards\" title=\"当前样式库：{0}\" />",
                SecurityElement.Escape(active != null && !string.IsNullOrWhiteSpace(active.Name) ? active.Name : "（无）"));

            var styles = GetVisibleStyles();
            if (styles.Count == 0)
            {
                sb.Append("<button id=\"btnNoScenarioCard\" label=\"（当前筛选下暂无样式）\" enabled=\"false\" />");
            }
            else
            {
                for (int i = 0; i < styles.Count; i++)
                {
                    var entry = styles[i];
                    string label = string.Format("{0}{1}{2}",
                        IsStyleActiveInSelection(entry) ? "✓ " : "",
                        entry.Name,
                        entry.IsQuickStyle ? "（快捷）" : "");
                    string desc = entry.Format != null ? entry.Format.ToReadableDescription() : "无格式详情";
                    sb.AppendFormat(
                        "<button id=\"btnCard_{0}\" label=\"{1}\" tag=\"{2}\" supertip=\"{3}\" imageMso=\"StylesPane\" onAction=\"OnScenarioCardItemClick\" />",
                        i,
                        SecurityElement.Escape(label),
                        SecurityElement.Escape(entry.Name),
                        SecurityElement.Escape(entry.Name + "\n" + desc + "\n\n单击应用到当前选区。"));
                }
            }

            sb.Append("</menu>");
            return sb.ToString();
        }

        public void OnScenarioCardItemClick(Office.IRibbonControl control)
        {
            if (control == null) return;
            var entry = GetVisibleStyles().FirstOrDefault(s =>
                string.Equals(s.Name, control.Tag, StringComparison.CurrentCultureIgnoreCase));
            ApplyStyleEntry(entry);
        }

        private void ApplyStyleEntry(StyleEntry entry)
        {
            if (entry == null) return;
            var addIn = Globals.ThisAddIn;
            var activeLib = GetActiveLibrary();
            if (addIn == null || addIn.StyleService == null || activeLib == null) return;

            string msg;
            bool ok = addIn.StyleService.ApplyStyleToActiveSelectionIsolated(activeLib, entry, true, out msg);
            if (!ok && !string.IsNullOrWhiteSpace(msg))
            {
                MessageBox.Show(msg, "应用样式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            InvalidateScenarioCards();
        }

        /// <summary>
        /// 判断某库内样式是否就是当前选区正在使用的样式（按名称匹配）。
        /// </summary>
        private bool IsStyleActiveInSelection(StyleEntry entry)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.StyleService == null || entry == null) return false;
            try
            {
                string err;
                var current = addIn.StyleService.GetCurrentSelectionStyle(out err);
                if (current == null) return false;
                if (string.Equals(current.Name, entry.Name, StringComparison.CurrentCultureIgnoreCase)) return true;
                var lib = GetActiveLibrary();
                string isolated = WordStyleService.BuildIsolatedStyleName(entry.Name, lib != null ? lib.Name : null);
                return current.Name != null &&
                    current.Name.StartsWith(isolated, StringComparison.CurrentCultureIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        public void OnCardItemClick(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            var addIn = Globals.ThisAddIn;
            if (addIn == null || addIn.Repository == null || addIn.StyleService == null) return;

            var styles = GetVisibleStyles();
            if (selectedIndex < 0 || selectedIndex >= styles.Count) return;

            var activeLib = GetActiveLibrary();
            if (activeLib == null) return;

            string msg;
            bool ok = addIn.StyleService.ApplyStyleToActiveSelectionIsolated(
                activeLib, styles[selectedIndex], true, out msg);

            if (!ok && !string.IsNullOrWhiteSpace(msg))
            {
                MessageBox.Show(msg, "应用样式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }

            InvalidateScenarioCards();
        }

        public static ConflictResolutionResult ShowConflictDialog(
            string styleName,
            StyleFormatSummary existingFormat,
            StyleFormatSummary incomingFormat,
            BatchConflictContext batchContext)
        {
            bool showApplyAll = (batchContext != null && batchContext.IsBatchOperation);
            using (var dlg = new StyleConflictDialog(styleName, existingFormat, incomingFormat, showApplyAll))
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    return dlg.Result;
                }
                return new ConflictResolutionResult { Action = ConflictResolutionAction.Skip };
            }
        }

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            foreach (string name in resourceNames)
            {
                if (string.Equals(resourceName, name, StringComparison.OrdinalIgnoreCase))
                {
                    using (Stream stream = asm.GetManifestResourceStream(name))
                    {
                        if (stream != null)
                        {
                            using (StreamReader reader = new StreamReader(stream))
                            {
                                return reader.ReadToEnd();
                            }
                        }
                    }
                }
            }
            return null;
        }
    }
}
