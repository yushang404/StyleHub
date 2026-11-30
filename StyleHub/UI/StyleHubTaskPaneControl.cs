using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using StyleHub.Core;
using StyleHub.Models;

namespace StyleHub.UI
{
    /// <summary>
    /// 原生 Word 右侧任务面板（CustomTaskPane）用户控件（V1.1）。
    /// 支持分类筛选、右键菜单（应用/仅同步/重命名/改分类/快捷/移除）、一键同步整库、完整格式预览及 Office 深浅主题自动适配。
    /// </summary>
    public class StyleHubTaskPaneControl : UserControl
    {
        private readonly StyleLibraryRepository _repo;
        private readonly WordStyleService _styleService;
        private readonly Action _onStateChanged;
        private OfficeThemeHelper.ThemePalette _palette;

        private ComboBox _cmbLibrary;
        private TextBox _txtSearch;
        private ComboBox _cmbTypeFilter;
        private ComboBox _cmbCategoryFilter;
        private FlowLayoutPanel _styleCards;
        private ListView _lvStyles;
        private ContextMenuStrip _ctxMenu;
        private Panel _pnlPreviewSample;
        private Label _lblPreviewSampleText;
        private Label _lblPreviewMeta;
        private Label _lblStatus;
        private Button _btnApply;
        private Button _btnCollect;
        private Button _btnSyncAll;
        private Button _btnQuickToggle;
        private readonly List<ToolTip> _cardToolTips = new List<ToolTip>();
        private readonly Dictionary<Panel, bool> _cardActiveStates = new Dictionary<Panel, bool>();
        private bool _suppressEvents;

        public StyleHubTaskPaneControl(
            StyleLibraryRepository repo,
            WordStyleService styleService,
            Action onStateChanged)
        {
            _repo = repo;
            _styleService = styleService;
            _onStateChanged = onStateChanged;

            InitializeLayout();
            ApplyOfficeTheme();
            ReloadAll();
        }

        private void InitializeLayout()
        {
            AutoScaleMode = AutoScaleMode.Dpi;
            Dock = DockStyle.Fill;
            Font = new Font("Microsoft YaHei UI", 9F);

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 8,
                Padding = new Padding(8)
            };
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));  // Row 0: 样式库选择栏
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 86));  // Row 1: 横向样式卡片条
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));  // Row 2: 搜索框
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));  // Row 3: 类型 + 分类筛选
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));  // Row 4: 样式列表
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 132)); // Row 5: 格式预览面板
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 74));  // Row 6: 操作按钮区
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));  // Row 7: 状态栏

            // Row 0: 样式库选择器 + 管理按钮
            var libBar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2 };
            libBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            libBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 68));

            _cmbLibrary = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cmbLibrary.SelectedIndexChanged += CmbLibrary_SelectedIndexChanged;

            var btnManage = new Button { Text = "管理", Dock = DockStyle.Fill, Margin = new Padding(4, 0, 0, 2) };
            btnManage.Click += BtnManage_Click;

            libBar.Controls.Add(_cmbLibrary, 0, 0);
            libBar.Controls.Add(btnManage, 1, 0);

            // Row 1: 横向样式卡片条（原生快捷样式式体验）
            _styleCards = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                WrapContents = false,
                FlowDirection = FlowDirection.LeftToRight,
                Padding = new Padding(0, 2, 0, 2)
            };

            // Row 2: 搜索框
            _txtSearch = new TextBox { Dock = DockStyle.Fill };
            _txtSearch.TextChanged += delegate { RefreshStyleList(); };

            // Row 3: 类型筛选 + 分类筛选
            var filterBar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2 };
            filterBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48));
            filterBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52));

            _cmbTypeFilter = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, 0, 3, 0)
            };
            _cmbTypeFilter.Items.AddRange(new object[] { "全部类型", "段落样式", "字符样式" });
            _cmbTypeFilter.SelectedIndex = 0;
            _cmbTypeFilter.SelectedIndexChanged += delegate { RefreshStyleList(); };

            _cmbCategoryFilter = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(3, 0, 0, 0)
            };
            _cmbCategoryFilter.SelectedIndexChanged += delegate
            {
                if (!_suppressEvents)
                {
                    RefreshStyleList();
                    var selected = _cmbCategoryFilter.SelectedItem as string;
                    if (!DesignMode && Globals.ThisAddIn != null)
                    {
                        Globals.ThisAddIn.SetRibbonCategoryFilter(
                            selected == "全部分类" ? "全部" : selected);
                    }
                }
            };

            filterBar.Controls.Add(_cmbTypeFilter, 0, 0);
            filterBar.Controls.Add(_cmbCategoryFilter, 1, 0);

            // Row 3: 样式列表 + 右键上下文菜单
            _lvStyles = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                MultiSelect = false,
                HideSelection = false,
                GridLines = true
            };
            _lvStyles.Columns.Add("样式名称", 150);
            _lvStyles.Columns.Add("类型", 46);
            _lvStyles.Columns.Add("分类", 76);
            _lvStyles.Columns.Add("快捷", 38);
            _lvStyles.SelectedIndexChanged += delegate { UpdatePreview(); };
            _lvStyles.DoubleClick += delegate { ApplySelectedStyle(true); };

            BuildContextMenu();
            _lvStyles.ContextMenuStrip = _ctxMenu;

            // Row 4: 格式预览
            var grpPreview = new GroupBox
            {
                Text = "格式预览（双击应用，右键更多操作）",
                Dock = DockStyle.Fill,
                Padding = new Padding(6)
            };
            var previewLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
            previewLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            previewLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            _pnlPreviewSample = new Panel
            {
                Dock = DockStyle.Fill,
                Tag = "PreviewBox",
                BorderStyle = BorderStyle.FixedSingle
            };
            _lblPreviewSampleText = new Label
            {
                Dock = DockStyle.Fill,
                Tag = "PreviewSample",
                Text = "样式预览示例 StyleHub AaBb 123",
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(6, 0, 6, 0)
            };
            _pnlPreviewSample.Controls.Add(_lblPreviewSampleText);

            _lblPreviewMeta = new Label
            {
                Dock = DockStyle.Fill,
                Tag = "Muted",
                Font = new Font("Microsoft YaHei UI", 8.25F),
                Text = "单击列表中的样式查看完整排版参数（含行距/缩进/依赖）。"
            };

            previewLayout.Controls.Add(_pnlPreviewSample, 0, 0);
            previewLayout.Controls.Add(_lblPreviewMeta, 0, 1);
            grpPreview.Controls.Add(previewLayout);

            // Row 5: 操作按钮区
            var btnGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 2
            };
            btnGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            btnGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            btnGrid.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            btnGrid.RowStyles.Add(new RowStyle(SizeType.Percent, 50));

            _btnApply = new Button
            {
                Text = "应用到选区",
                Tag = "Primary",
                Dock = DockStyle.Fill
            };
            _btnApply.Click += delegate { ApplySelectedStyle(true); };

            _btnCollect = new Button { Text = "收藏当前样式", Dock = DockStyle.Fill };
            _btnCollect.Click += BtnCollect_Click;

            _btnSyncAll = new Button { Text = "同步整库到文档", Dock = DockStyle.Fill };
            _btnSyncAll.Click += BtnSyncAll_Click;

            _btnQuickToggle = new Button { Text = "设为/取消快捷", Dock = DockStyle.Fill };
            _btnQuickToggle.Click += BtnQuickToggle_Click;

            btnGrid.Controls.Add(_btnApply, 0, 0);
            btnGrid.Controls.Add(_btnCollect, 1, 0);
            btnGrid.Controls.Add(_btnSyncAll, 0, 1);
            btnGrid.Controls.Add(_btnQuickToggle, 1, 1);

            // Row 6: 状态栏
            _lblStatus = new Label
            {
                Dock = DockStyle.Fill,
                Tag = "Muted",
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Microsoft YaHei UI", 8.25F),
                Text = "就绪"
            };

            root.Controls.Add(libBar, 0, 0);
            root.Controls.Add(_styleCards, 0, 1);
            root.Controls.Add(_txtSearch, 0, 2);
            root.Controls.Add(filterBar, 0, 3);
            root.Controls.Add(_lvStyles, 0, 4);
            root.Controls.Add(grpPreview, 0, 5);
            root.Controls.Add(btnGrid, 0, 6);
            root.Controls.Add(_lblStatus, 0, 7);

            Controls.Add(root);
        }

        private void BuildContextMenu()
        {
            _ctxMenu = new ContextMenuStrip();

            var miApply = new ToolStripMenuItem("应用到当前选区");
            miApply.Click += delegate { ApplySelectedStyle(true); };

            var miSyncOnly = new ToolStripMenuItem("仅同步定义到文档（不改选区）");
            miSyncOnly.Click += delegate { ApplySelectedStyle(false); };

            var miQuick = new ToolStripMenuItem("设为 / 取消快捷样式");
            miQuick.Click += BtnQuickToggle_Click;

            var miCategory = new ToolStripMenuItem("修改分类标签...");
            miCategory.Click += MiCategory_Click;

            var miRename = new ToolStripMenuItem("重命名样式...");
            miRename.Click += MiRename_Click;

            var miRemove = new ToolStripMenuItem("从库中移除");
            miRemove.Click += BtnRemove_Click;

            _ctxMenu.Items.AddRange(new ToolStripItem[]
            {
                miApply,
                miSyncOnly,
                new ToolStripSeparator(),
                miQuick,
                miCategory,
                miRename,
                new ToolStripSeparator(),
                miRemove
            });

            _ctxMenu.Opening += delegate(object sender, System.ComponentModel.CancelEventArgs e)
            {
                if (GetSelectedEntry() == null)
                {
                    e.Cancel = true;
                }
            };
        }

        private void ApplyOfficeTheme()
        {
            _palette = OfficeThemeHelper.GetCurrentPalette();
            OfficeThemeHelper.ApplyToControlTree(this, _palette);
        }

        public void ReloadAll()
        {
            ReloadAll(true);
        }

        /// <summary>
        /// 重新加载样式库列表；preserveCategory=false 时把分类筛选重置为“全部分类”。
        /// 从功能区切换样式库时应重置，避免新库沿用旧库的分类而显示为空。
        /// </summary>
        public void ReloadAll(bool preserveCategory)
        {
            ApplyOfficeTheme();
            _suppressEvents = true;
            try
            {
                _cmbLibrary.Items.Clear();
                foreach (var lib in _repo.IndexData.Libraries)
                {
                    _cmbLibrary.Items.Add(lib);
                }

                var active = _repo.GetActiveLibrary();
                if (active != null)
                {
                    _cmbLibrary.SelectedItem = active;
                }

                ReloadCategoryFilter(active, preserveCategory);
            }
            finally
            {
                _suppressEvents = false;
            }

            RefreshStyleList();
        }

        private void ReloadCategoryFilter(StyleLibrary activeLib, bool preserveSelection)
        {
            string prevSelection = _cmbCategoryFilter.SelectedItem as string;
            _cmbCategoryFilter.Items.Clear();
            _cmbCategoryFilter.Items.Add("全部分类");

            if (activeLib != null)
            {
                var cats = _repo.GetDistinctCategories(activeLib);
                foreach (string cat in cats)
                {
                    _cmbCategoryFilter.Items.Add(cat);
                }
            }

            if (preserveSelection && !string.IsNullOrEmpty(prevSelection) && _cmbCategoryFilter.Items.Contains(prevSelection))
                _cmbCategoryFilter.SelectedItem = prevSelection;
            else
                _cmbCategoryFilter.SelectedIndex = 0;
        }

        private void RefreshStyleList()
        {
            _lvStyles.BeginUpdate();
            try
            {
                _lvStyles.Items.Clear();
                var activeLib = _repo.GetActiveLibrary();
                if (activeLib == null || activeLib.Styles == null) return;

                string kw = (_txtSearch.Text ?? "").Trim();
                int typeIdx = _cmbTypeFilter.SelectedIndex;
                string selectedCategory = _cmbCategoryFilter.SelectedIndex > 0
                    ? (_cmbCategoryFilter.SelectedItem as string)
                    : null;

                var query = activeLib.Styles.AsEnumerable();
                if (typeIdx == 1) query = query.Where(s => s.Kind == StyleKind.Paragraph || s.Kind == StyleKind.Linked);
                else if (typeIdx == 2) query = query.Where(s => s.Kind == StyleKind.Character);

                if (!string.IsNullOrEmpty(selectedCategory))
                {
                    query = query.Where(s => string.Equals(
                        string.IsNullOrWhiteSpace(s.Category) ? "未分类" : s.Category.Trim(),
                        selectedCategory,
                        StringComparison.CurrentCultureIgnoreCase));
                }

                if (!string.IsNullOrEmpty(kw))
                {
                    query = query.Where(s =>
                        (s.Name ?? "").IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0 ||
                        (s.Category ?? "").IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0);
                }

                foreach (var st in query.OrderByDescending(s => s.IsQuickStyle).ThenBy(s => s.Name))
                {
                    var item = new ListViewItem(st.Name);
                    item.SubItems.Add(st.KindDisplayName);
                    item.SubItems.Add(st.Category ?? "");
                    item.SubItems.Add(st.IsQuickStyle ? "★" : "");
                    item.Tag = st;
                    _lvStyles.Items.Add(item);
                }

                _lblStatus.Text = string.Format("当前样式库：{0}（显示 {1}/{2} 个样式）",
                    activeLib.Name, _lvStyles.Items.Count, activeLib.Styles.Count);
            }
            finally
            {
                _lvStyles.EndUpdate();
            }

            RebuildStyleCards();
            UpdatePreview();
        }

        /// <summary>
        /// 横向快捷样式卡片：单击直接应用到当前选区；选中项高亮，并同步右侧列表的当前样式。
        /// </summary>
        private void RebuildStyleCards()
        {
            if (_styleCards == null) return;

            _styleCards.SuspendLayout();
            try
            {
                foreach (ToolTip tip in _cardToolTips) { tip.Dispose(); }
                _cardToolTips.Clear();
                _cardActiveStates.Clear();
                foreach (Control c in _styleCards.Controls) { c.Dispose(); }
                _styleCards.Controls.Clear();

                var activeLib = _repo.GetActiveLibrary();
                if (activeLib == null || activeLib.Styles == null || activeLib.Styles.Count == 0)
                {
                    _styleCards.Controls.Add(new Label
                    {
                        AutoSize = true,
                        Margin = new Padding(2, 8, 2, 2),
                        Tag = "Muted",
                        Text = "当前样式库为空，请先收藏或导入样式。"
                    });
                    return;
                }

                var activeName = GetSelectionStyleName();
                var entries = _lvStyles.Items.Cast<ListViewItem>()
                    .Select(i => i.Tag as StyleEntry)
                    .Where(e => e != null)
                    .OrderByDescending(e => e.IsQuickStyle)
                    .ThenBy(e => e.Category ?? "")
                    .ThenBy(e => e.Name ?? "")
                    .ToList();

                if (entries.Count == 0)
                {
                    _styleCards.Controls.Add(new Label
                    {
                        AutoSize = true,
                        Margin = new Padding(2, 8, 2, 2),
                        Tag = "Muted",
                        Text = "当前筛选下暂无样式。"
                    });
                    return;
                }

                foreach (var entry in entries.Take(16))
                {
                    _styleCards.Controls.Add(CreateStyleCard(entry, activeName));
                }
            }
            finally
            {
                _styleCards.ResumeLayout();
            }
        }

        private Control CreateStyleCard(StyleEntry entry, string activeStyleName)
        {
            bool active = false;
            if (!string.IsNullOrWhiteSpace(activeStyleName))
            {
                active = string.Equals(entry.Name, activeStyleName, StringComparison.CurrentCultureIgnoreCase);
                if (!active)
                {
                    var lib = _repo.GetActiveLibrary();
                    string isolated = WordStyleService.BuildIsolatedStyleName(
                        entry.Name, lib != null ? lib.Name : null);
                    active = activeStyleName.StartsWith(isolated, StringComparison.CurrentCultureIgnoreCase);
                }
            }

            var card = new Panel
            {
                Width = 108,
                Height = 72,
                Margin = new Padding(0, 0, 6, 0),
                Tag = "StyleCard",
                Cursor = Cursors.Hand,
                BorderStyle = BorderStyle.FixedSingle
            };

            var title = new Label
            {
                Text = (entry.IsQuickStyle ? "★ " : "") + (entry.Name ?? ""),
                AutoEllipsis = true,
                Dock = DockStyle.Top,
                Height = 18,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(4, 0, 4, 0),
                Font = new Font("Microsoft YaHei UI", 8F),
                Tag = "CardTitle"
            };

            var sample = new Label
            {
                Text = "样式 AaBb 123",
                AutoEllipsis = true,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(4, 0, 2, 0),
                Tag = "CardSample"
            };
            ApplyEntryFont(sample, entry, 10f);

            card.Controls.Add(sample);
            card.Controls.Add(title);

            Color border = active ? (_palette != null ? _palette.Accent : Color.FromArgb(0, 120, 212))
                : (_palette != null ? _palette.Border : Color.FromArgb(210, 210, 210));
            card.BackColor = active
                ? (_palette != null && _palette.IsDark ? Color.FromArgb(36, 66, 96) : Color.FromArgb(232, 242, 252))
                : (_palette != null ? _palette.ControlBg : Color.White);
            title.ForeColor = active
                ? (_palette != null ? _palette.Accent : Color.FromArgb(0, 120, 212))
                : (_palette != null ? _palette.TextMuted : Color.FromArgb(90, 90, 90));
            if (active)
            {
                card.Paint += delegate(object sender, PaintEventArgs e)
                {
                    using (var pen = new Pen(border, 2f))
                    {
                        e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
                    }
                };
            }

            EventHandler apply = delegate { ApplyStyleFromCard(entry); };
            card.Click += apply;
            title.Click += apply;
            sample.Click += apply;

            var tip = new ToolTip();
            string desc = entry.Format != null ? entry.Format.ToReadableDescription() : "无格式详情";
            tip.SetToolTip(card, (entry.Name ?? "") + "\n" + desc + "\n\n单击应用到当前选区。");
            tip.SetToolTip(title, tip.GetToolTip(card));
            tip.SetToolTip(sample, tip.GetToolTip(card));
            _cardToolTips.Add(tip);
            _cardActiveStates[card] = active;

            return card;
        }

        private void ApplyStyleFromCard(StyleEntry entry)
        {
            var activeLib = _repo.GetActiveLibrary();
            if (entry == null || activeLib == null) return;

            string msg;
            bool ok = _styleService.ApplyStyleToActiveSelectionIsolated(activeLib, entry, true, out msg);
            _lblStatus.Text = msg;

            if (ok)
            {
                RefreshStyleList();
            }
            else if (!string.IsNullOrWhiteSpace(msg))
            {
                MessageBox.Show(msg, "应用样式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private string GetSelectionStyleName()
        {
            try
            {
                string err;
                var current = _styleService.GetCurrentSelectionStyle(out err);
                return current != null ? current.Name : null;
            }
            catch
            {
                return null;
            }
        }

        private static void ApplyEntryFont(Control target, StyleEntry entry, float maxSize)
        {
            var fmt = entry != null ? entry.Format : null;
            string family = "Microsoft YaHei UI";
            if (fmt != null)
            {
                if (!string.IsNullOrWhiteSpace(fmt.FontNameFarEast)) family = fmt.FontNameFarEast.Trim();
                else if (!string.IsNullOrWhiteSpace(fmt.FontNameAscii)) family = fmt.FontNameAscii.Trim();
            }

            float size = (fmt != null && fmt.FontSize > 0) ? Math.Max(8f, Math.Min(maxSize, fmt.FontSize)) : maxSize;
            FontStyle style = FontStyle.Regular;
            if (fmt != null)
            {
                if (fmt.Bold) style |= FontStyle.Bold;
                if (fmt.Italic) style |= FontStyle.Italic;
                if (fmt.Underline) style |= FontStyle.Underline;
            }

            try
            {
                target.Font = new Font(family, size, style);
            }
            catch
            {
                target.Font = new Font("Microsoft YaHei UI", size, style);
            }
        }

        private StyleEntry GetSelectedEntry()
        {
            if (_lvStyles.SelectedItems.Count == 0) return null;
            return _lvStyles.SelectedItems[0].Tag as StyleEntry;
        }

        private void UpdatePreview()
        {
            var entry = GetSelectedEntry();
            bool hasSelection = entry != null;
            _btnApply.Enabled = hasSelection;
            _btnQuickToggle.Enabled = hasSelection;

            Color defaultText = _palette != null ? _palette.TextPrimary : Color.Black;
            if (entry == null)
            {
                _lblPreviewSampleText.Font = new Font("Microsoft YaHei UI", 10F);
                _lblPreviewSampleText.ForeColor = defaultText;
                _lblPreviewSampleText.Text = "样式预览示例 StyleHub AaBb 123";
                _lblPreviewMeta.Text = "单击列表中的样式查看完整排版参数（含行距/缩进/依赖）。";
                return;
            }

            var fmt = entry.Format;
            string fontName = (fmt != null && !string.IsNullOrWhiteSpace(fmt.FontNameFarEast))
                ? fmt.FontNameFarEast
                : ((fmt != null && !string.IsNullOrWhiteSpace(fmt.FontNameAscii)) ? fmt.FontNameAscii : "Microsoft YaHei UI");
            float previewSize = (fmt != null && fmt.FontSize > 0) ? Math.Max(8f, Math.Min(18f, fmt.FontSize)) : 10.5f;
            FontStyle fs = FontStyle.Regular;
            if (fmt != null)
            {
                if (fmt.Bold) fs |= FontStyle.Bold;
                if (fmt.Italic) fs |= FontStyle.Italic;
                if (fmt.Underline) fs |= FontStyle.Underline;
            }

            try
            {
                _lblPreviewSampleText.Font = new Font(fontName, previewSize, fs);
            }
            catch
            {
                _lblPreviewSampleText.Font = new Font("Microsoft YaHei UI", previewSize, fs);
            }

            try
            {
                if (fmt != null && !string.IsNullOrWhiteSpace(fmt.ColorHex) &&
                    !string.Equals(fmt.ColorHex, "#000000", StringComparison.OrdinalIgnoreCase))
                {
                    _lblPreviewSampleText.ForeColor = ColorTranslator.FromHtml(fmt.ColorHex);
                }
                else
                {
                    _lblPreviewSampleText.ForeColor = defaultText;
                }
            }
            catch
            {
                _lblPreviewSampleText.ForeColor = defaultText;
            }

            _lblPreviewSampleText.Text = entry.Name + " — 示例文本 AaBb 123";
            string baseInfo = (fmt != null && !string.IsNullOrWhiteSpace(fmt.BasedOn)) ? (" | 基准:" + fmt.BasedOn) : "";
            string nextInfo = (fmt != null && !string.IsNullOrWhiteSpace(fmt.NextParagraphStyle) &&
                               !string.Equals(fmt.NextParagraphStyle, entry.Name, StringComparison.OrdinalIgnoreCase))
                ? (" | 后续:" + fmt.NextParagraphStyle) : "";
            _lblPreviewMeta.Text = (fmt != null ? fmt.ToReadableDescription() : "无格式详情")
                + baseInfo + nextInfo
                + (string.IsNullOrWhiteSpace(entry.SourceDocument) ? "" : ("\n来源：" + entry.SourceDocument));
        }

        private void CmbLibrary_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            var lib = _cmbLibrary.SelectedItem as StyleLibrary;
            if (lib == null) return;
            _repo.SetActiveLibrary(lib.Id);
            if (Globals.ThisAddIn != null) Globals.ThisAddIn.ShowNativeGallery(lib);
            _suppressEvents = true;
            try { ReloadCategoryFilter(lib, false); }
            finally { _suppressEvents = false; }
            if (Globals.ThisAddIn != null)
            {
                Globals.ThisAddIn.SetRibbonCategoryFilter("全部");
            }
            RefreshStyleList();
            NotifyStateChanged();
        }

        private void ApplySelectedStyle(bool applyToSelection)
        {
            var entry = GetSelectedEntry();
            var activeLib = _repo.GetActiveLibrary();
            if (entry == null || activeLib == null) return;

            string msg;
            bool ok = _styleService.ApplyStyleToActiveSelectionIsolated(activeLib, entry, applyToSelection, out msg);
            _lblStatus.Text = msg;
            if (!ok)
            {
                MessageBox.Show(msg, applyToSelection ? "应用样式" : "同步样式定义", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void BtnCollect_Click(object sender, EventArgs e)
        {
            string err;
            var candidate = _styleService.GetCurrentSelectionStyle(out err);
            if (candidate == null)
            {
                MessageBox.Show(err ?? "未能识别当前选区样式。", "收藏当前样式", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var activeLib = _repo.GetActiveLibrary();
            string msg;
            bool ok = _styleService.CollectStyleToLibrary(
                null,
                candidate.Name,
                activeLib,
                _repo.Settings.DefaultCategory,
                StyleHubRibbon.ShowConflictDialog,
                null,
                out msg);

            _lblStatus.Text = msg;
            if (ok)
            {
                ReloadAll();
                NotifyStateChanged();
            }
            else
            {
                MessageBox.Show(msg, "收藏当前样式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void BtnSyncAll_Click(object sender, EventArgs e)
        {
            var activeLib = _repo.GetActiveLibrary();
            if (activeLib == null || activeLib.Styles == null || activeLib.Styles.Count == 0)
            {
                MessageBox.Show("当前样式库为空，没有可同步的样式。", "同步整库", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var confirm = MessageBox.Show(
                string.Format("确定将“{0}”中的全部 {1} 个样式同步至当前文档吗？\n（仅写入样式定义，不修改当前正文选区）", activeLib.Name, activeLib.Styles.Count),
                "同步整库到当前文档",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            int synced, skipped;
            string msg;
            bool ok = _styleService.SyncLibraryToActiveDocument(activeLib, StyleHubRibbon.ShowConflictDialog, out synced, out skipped, out msg);
            _lblStatus.Text = msg;
            MessageBox.Show(msg, "同步整库", MessageBoxButtons.OK, ok ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }

        private void BtnQuickToggle_Click(object sender, EventArgs e)
        {
            var entry = GetSelectedEntry();
            var activeLib = _repo.GetActiveLibrary();
            if (entry == null || activeLib == null) return;

            _repo.ToggleQuickStyle(activeLib, entry.Name);
            RefreshStyleList();
            NotifyStateChanged();
        }

        private void MiCategory_Click(object sender, EventArgs e)
        {
            var entry = GetSelectedEntry();
            var activeLib = _repo.GetActiveLibrary();
            if (entry == null || activeLib == null) return;

            string newCat = LibraryManagerDialog.PromptInput("修改样式分类", "请输入新的分类标签（例如：标题、正文、图表、参考文献）：", entry.Category ?? "");
            if (newCat == null) return;

            _repo.UpdateStyleCategory(activeLib, entry.Name, newCat);
            ReloadAll();
            NotifyStateChanged();
        }

        private void MiRename_Click(object sender, EventArgs e)
        {
            var entry = GetSelectedEntry();
            var activeLib = _repo.GetActiveLibrary();
            if (entry == null || activeLib == null) return;

            string newName = LibraryManagerDialog.PromptInput("重命名样式", "请输入新的样式名称（会同步更新库内 DOTX 模板）：", entry.Name);
            if (string.IsNullOrWhiteSpace(newName) || string.Equals(newName, entry.Name, StringComparison.Ordinal)) return;

            string err;
            if (_styleService.RenameStyleInLibrary(activeLib, entry.Name, newName, out err))
            {
                _lblStatus.Text = string.Format("已将样式重命名为“{0}”。", newName);
                RefreshStyleList();
                NotifyStateChanged();
            }
            else
            {
                MessageBox.Show(err, "重命名失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void BtnRemove_Click(object sender, EventArgs e)
        {
            var entry = GetSelectedEntry();
            var activeLib = _repo.GetActiveLibrary();
            if (entry == null || activeLib == null) return;

            var confirm = MessageBox.Show(
                string.Format("确定从样式库“{0}”中移除样式“{1}”吗？\n（不会影响已使用该样式的 Word 文档）", activeLib.Name, entry.Name),
                "移除样式",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            _styleService.DeleteStyleFromLibrary(activeLib, entry.Name);
            ReloadAll();
            NotifyStateChanged();
        }

        private void BtnManage_Click(object sender, EventArgs e)
        {
            using (var dlg = new LibraryManagerDialog(_repo))
            {
                dlg.ShowDialog();
                ReloadAll();
                NotifyStateChanged();
            }
        }

        private void NotifyStateChanged()
        {
            if (_onStateChanged != null)
            {
                _onStateChanged();
            }
        }

        /// <summary>
        /// 选区变化时只重建卡片高亮，不重新读取库或刷新列表，避免在 Word 事件回调中做重活。
        /// </summary>
        public void RefreshCardHighlight()
        {
            if (_styleCards == null || _styleCards.IsDisposed) return;
            string activeName = GetSelectionStyleName();
            foreach (Control card in _styleCards.Controls)
            {
                var panel = card as Panel;
                if (panel == null || !_cardActiveStates.ContainsKey(panel)) continue;

                string title = null;
                foreach (Control child in panel.Controls)
                {
                    if (string.Equals(child.Tag as string, "CardTitle", StringComparison.Ordinal))
                    {
                        title = child.Text;
                        break;
                    }
                }
                if (title == null) continue;
                if (title.StartsWith("★ ", StringComparison.Ordinal)) title = title.Substring(2);

                bool active = !string.IsNullOrWhiteSpace(activeName)
                    && string.Equals(title.Trim(), activeName, StringComparison.CurrentCultureIgnoreCase);
                if (_cardActiveStates[panel] == active) continue;
                _cardActiveStates[panel] = active;

                panel.BackColor = active
                    ? (_palette != null && _palette.IsDark ? Color.FromArgb(36, 66, 96) : Color.FromArgb(232, 242, 252))
                    : (_palette != null ? _palette.ControlBg : Color.White);
                foreach (Control child in panel.Controls)
                {
                    if (string.Equals(child.Tag as string, "CardTitle", StringComparison.Ordinal))
                    {
                        child.ForeColor = active
                            ? (_palette != null ? _palette.Accent : Color.FromArgb(0, 120, 212))
                            : (_palette != null ? _palette.TextMuted : Color.FromArgb(90, 90, 90));
                    }
                }
                panel.Invalidate();
            }
        }
    }
}
