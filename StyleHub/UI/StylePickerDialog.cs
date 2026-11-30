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
    /// 批量选择文档或外部 DOCX/DOTX 文件中的样式并导入个人样式库（V1.1 支持深浅主题与高 DPI）。
    /// </summary>
    public class StylePickerDialog : Form
    {
        private readonly List<DocumentStyleCandidate> _allCandidates;
        private readonly CheckedListBox _clbStyles;
        private readonly CheckBox _chkShowBuiltIn;
        private readonly TextBox _txtSearch;
        private readonly ComboBox _cmbLibrary;
        private readonly TextBox _txtCategory;
        private readonly Label _lblPreview;

        public List<DocumentStyleCandidate> SelectedStyles { get; private set; }
        public StyleLibrary TargetLibrary { get; private set; }
        public string CategoryName { get; private set; }

        public StylePickerDialog(string title, List<DocumentStyleCandidate> candidates, StyleLibraryRepository repo)
        {
            _allCandidates = candidates ?? new List<DocumentStyleCandidate>();
            SelectedStyles = new List<DocumentStyleCandidate>();

            AutoScaleMode = AutoScaleMode.Dpi;
            Text = title;
            Size = new Size(590, 530);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Microsoft YaHei UI", 9F);

            var lblLib = new Label { Text = "目标样式库：", Location = new Point(16, 18), AutoSize = true };
            _cmbLibrary = new ComboBox
            {
                Location = new Point(98, 14),
                Size = new Size(200, 24),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            foreach (var lib in repo.IndexData.Libraries)
            {
                _cmbLibrary.Items.Add(lib);
            }
            var activeLib = repo.GetActiveLibrary();
            if (activeLib != null) _cmbLibrary.SelectedItem = activeLib;

            var lblCat = new Label { Text = "分类标签：", Location = new Point(314, 18), AutoSize = true };
            _txtCategory = new TextBox
            {
                Location = new Point(384, 14),
                Size = new Size(176, 24),
                Text = repo.Settings.DefaultCategory
            };

            _txtSearch = new TextBox
            {
                Location = new Point(16, 48),
                Size = new Size(346, 24)
            };
            _txtSearch.TextChanged += delegate { PopulateList(); };

            _chkShowBuiltIn = new CheckBox
            {
                Text = "显示 Word 内置样式",
                Location = new Point(376, 50),
                AutoSize = true,
                Checked = false
            };
            _chkShowBuiltIn.CheckedChanged += delegate { PopulateList(); };

            _clbStyles = new CheckedListBox
            {
                Location = new Point(16, 82),
                Size = new Size(544, 286),
                CheckOnClick = true
            };
            _clbStyles.SelectedIndexChanged += ClbStyles_SelectedIndexChanged;

            _lblPreview = new Label
            {
                Location = new Point(16, 376),
                Size = new Size(544, 54),
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(6),
                Tag = "Muted",
                Text = "选中任意样式以预览格式摘要..."
            };

            var btnSelectAll = new Button { Text = "全选", Location = new Point(16, 442), Size = new Size(74, 30) };
            btnSelectAll.Click += delegate { SetAllChecked(true); };

            var btnClear = new Button { Text = "全不选", Location = new Point(98, 442), Size = new Size(74, 30) };
            btnClear.Click += delegate { SetAllChecked(false); };

            var btnOk = new Button { Text = "导入选中样式", Tag = "Primary", Location = new Point(352, 442), Size = new Size(114, 30) };
            btnOk.Click += BtnOk_Click;

            var btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Location = new Point(474, 442), Size = new Size(86, 30) };

            Controls.AddRange(new Control[]
            {
                lblLib, _cmbLibrary, lblCat, _txtCategory, _txtSearch, _chkShowBuiltIn,
                _clbStyles, _lblPreview, btnSelectAll, btnClear, btnOk, btnCancel
            });

            var palette = OfficeThemeHelper.GetCurrentPalette();
            OfficeThemeHelper.ApplyToControlTree(this, palette);
            _lblPreview.BackColor = palette.PreviewBg;

            PopulateList();
        }

        private void PopulateList()
        {
            string kw = (_txtSearch.Text ?? "").Trim();
            bool showBuiltIn = _chkShowBuiltIn.Checked;

            _clbStyles.Items.Clear();
            var filtered = _allCandidates.Where(c =>
                (showBuiltIn || !c.BuiltIn) &&
                (string.IsNullOrEmpty(kw) || c.Name.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0));

            foreach (var item in filtered)
            {
                _clbStyles.Items.Add(new CandidateWrapper(item));
            }
        }

        private void ClbStyles_SelectedIndexChanged(object sender, EventArgs e)
        {
            var wrapper = _clbStyles.SelectedItem as CandidateWrapper;
            if (wrapper == null) return;
            var c = wrapper.Candidate;
            _lblPreview.Text = string.Format("【{0}】({1}{2})\n{3}",
                c.Name,
                c.Kind == StyleKind.Character ? "字符样式" : "段落样式",
                c.BuiltIn ? " · 内置" : " · 自定义",
                c.Format != null ? c.Format.ToReadableDescription() : "");
        }

        private void SetAllChecked(bool check)
        {
            for (int i = 0; i < _clbStyles.Items.Count; i++)
            {
                _clbStyles.SetItemChecked(i, check);
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            SelectedStyles = new List<DocumentStyleCandidate>();
            foreach (var item in _clbStyles.CheckedItems)
            {
                var wrapper = item as CandidateWrapper;
                if (wrapper != null) SelectedStyles.Add(wrapper.Candidate);
            }

            if (SelectedStyles.Count == 0)
            {
                MessageBox.Show("请至少勾选一个样式。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            TargetLibrary = _cmbLibrary.SelectedItem as StyleLibrary;
            CategoryName = _txtCategory.Text.Trim();
            DialogResult = DialogResult.OK;
            Close();
        }

        private sealed class CandidateWrapper
        {
            public DocumentStyleCandidate Candidate { get; private set; }
            public CandidateWrapper(DocumentStyleCandidate candidate) { Candidate = candidate; }
            public override string ToString()
            {
                string kind = Candidate.Kind == StyleKind.Character ? "字符" : "段落";
                string tag = Candidate.BuiltIn ? "内置" : "自定义";
                return string.Format("{0}  [{1} · {2}]", Candidate.Name, kind, tag);
            }
        }
    }
}
