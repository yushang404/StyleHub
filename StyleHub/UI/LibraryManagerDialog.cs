using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;
using StyleHub.Core;
using StyleHub.Models;

namespace StyleHub.UI
{
    /// <summary>
    /// 样式库管理对话框（V1.1）：支持新建、重命名、删除多个独立 DOTX 样式库，支持共享包导出/导入，并自动跟随 Office 主题。
    /// </summary>
    public class LibraryManagerDialog : Form
    {
        private readonly StyleLibraryRepository _repo;
        private readonly ListBox _lstLibraries;
        private readonly Label _lblInfo;

        public LibraryManagerDialog(StyleLibraryRepository repo)
        {
            _repo = repo;

            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "管理样式库 — StyleHub";
            Size = new Size(520, 420);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Microsoft YaHei UI", 9F);

            var lblHeader = new Label
            {
                Text = "本地样式库列表（每个库对应独立 DOTX 模板，绝不修改 Normal.dotm）",
                Location = new Point(16, 14),
                Size = new Size(480, 22)
            };

            _lstLibraries = new ListBox
            {
                Location = new Point(16, 42),
                Size = new Size(330, 254)
            };
            _lstLibraries.SelectedIndexChanged += delegate { UpdateInfo(); };

            _lblInfo = new Label
            {
                Location = new Point(16, 306),
                Size = new Size(476, 62),
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(6),
                Tag = "Muted"
            };

            var btnNew = new Button { Text = "新建样式库", Tag = "Primary", Location = new Point(360, 42), Size = new Size(132, 30) };
            btnNew.Click += BtnNew_Click;

            var btnRename = new Button { Text = "重命名", Location = new Point(360, 78), Size = new Size(132, 30) };
            btnRename.Click += BtnRename_Click;

            var btnDelete = new Button { Text = "删除样式库", Tag = "Danger", Location = new Point(360, 114), Size = new Size(132, 30) };
            btnDelete.Click += BtnDelete_Click;

            var btnExport = new Button { Text = "导出共享包 (.zip)", Location = new Point(360, 158), Size = new Size(132, 30) };
            btnExport.Click += BtnExport_Click;

            var btnImport = new Button { Text = "导入共享包 (.zip)", Location = new Point(360, 194), Size = new Size(132, 30) };
            btnImport.Click += BtnImport_Click;

            var btnOpenDir = new Button { Text = "打开数据目录", Location = new Point(360, 232), Size = new Size(132, 30) };
            btnOpenDir.Click += delegate
            {
                try { Process.Start("explorer.exe", _repo.RootDirectory); }
                catch (Exception ex) { MessageBox.Show("无法打开目录：" + ex.Message); }
            };

            var btnClose = new Button { Text = "关闭", DialogResult = DialogResult.OK, Location = new Point(360, 268), Size = new Size(132, 30) };

            Controls.AddRange(new Control[]
            {
                lblHeader, _lstLibraries, _lblInfo, btnNew, btnRename, btnDelete,
                btnExport, btnImport, btnOpenDir, btnClose
            });

            var palette = OfficeThemeHelper.GetCurrentPalette();
            OfficeThemeHelper.ApplyToControlTree(this, palette);
            _lblInfo.BackColor = palette.PreviewBg;

            ReloadList();
        }

        private void ReloadList()
        {
            _lstLibraries.Items.Clear();
            foreach (var lib in _repo.IndexData.Libraries)
            {
                _lstLibraries.Items.Add(lib);
            }
            if (_lstLibraries.Items.Count > 0) _lstLibraries.SelectedIndex = 0;
            UpdateInfo();
        }

        private void UpdateInfo()
        {
            var lib = _lstLibraries.SelectedItem as StyleLibrary;
            if (lib == null)
            {
                _lblInfo.Text = "未选择样式库。";
                return;
            }
            _lblInfo.Text = string.Format("名称：{0}（共 {1} 个样式）\n模板文件：{2}\n更新时间：{3}",
                lib.Name,
                lib.Styles != null ? lib.Styles.Count : 0,
                lib.TemplateFileName,
                lib.UpdatedAt);
        }

        private void BtnNew_Click(object sender, EventArgs e)
        {
            string name = PromptInput("新建样式库", "请输入新样式库名称：", "");
            if (string.IsNullOrWhiteSpace(name)) return;
            try
            {
                _repo.CreateLibrary(name);
                ReloadList();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "新建失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void BtnRename_Click(object sender, EventArgs e)
        {
            var lib = _lstLibraries.SelectedItem as StyleLibrary;
            if (lib == null) return;
            string name = PromptInput("重命名样式库", "请输入新的样式库名称：", lib.Name);
            if (string.IsNullOrWhiteSpace(name) || name == lib.Name) return;
            try
            {
                _repo.RenameLibrary(lib.Id, name);
                ReloadList();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "重命名失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            var lib = _lstLibraries.SelectedItem as StyleLibrary;
            if (lib == null) return;

            var confirm = MessageBox.Show(
                string.Format("确定要删除样式库“{0}”及其对应的 DOTX 模板文件吗？此操作不可撤销。", lib.Name),
                "确认删除",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (confirm != DialogResult.Yes) return;

            try
            {
                _repo.DeleteLibrary(lib.Id);
                ReloadList();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "删除失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            var lib = _lstLibraries.SelectedItem as StyleLibrary;
            if (lib == null) return;

            using (var sfd = new SaveFileDialog())
            {
                sfd.Title = "导出样式库共享包";
                sfd.Filter = "StyleHub 样式库共享包 (*.zip)|*.zip";
                sfd.FileName = lib.Name + "_StyleHub.zip";
                if (sfd.ShowDialog() != DialogResult.OK) return;

                try
                {
                    _repo.ExportLibraryPackage(lib, sfd.FileName);
                    MessageBox.Show("已成功导出样式库共享包：\n" + sfd.FileName, "导出成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("导出失败：\n" + ex.Message, "导出失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnImport_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "选择 StyleHub 样式库共享包";
                ofd.Filter = "StyleHub 样式库共享包 (*.zip)|*.zip";
                ofd.Multiselect = false;
                if (ofd.ShowDialog() != DialogResult.OK) return;

                try
                {
                    var imported = _repo.ImportLibraryPackage(ofd.FileName);
                    ReloadList();
                    MessageBox.Show(
                        string.Format("已成功导入样式库“{0}”（共 {1} 个样式）。", imported.Name, imported.Styles.Count),
                        "导入成功",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("导入失败：\n" + ex.Message, "导入失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        public static string PromptInput(string title, string prompt, string defaultValue)
        {
            using (var f = new Form())
            {
                f.AutoScaleMode = AutoScaleMode.Dpi;
                f.Text = title;
                f.Size = new Size(370, 156);
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.StartPosition = FormStartPosition.CenterParent;
                f.MaximizeBox = false;
                f.MinimizeBox = false;
                f.Font = new Font("Microsoft YaHei UI", 9F);

                var lbl = new Label { Text = prompt, Location = new Point(14, 14), AutoSize = true };
                var txt = new TextBox { Text = defaultValue ?? "", Location = new Point(14, 40), Size = new Size(326, 24) };
                var ok = new Button { Text = "确定", Tag = "Primary", DialogResult = DialogResult.OK, Location = new Point(176, 78), Size = new Size(78, 28) };
                var cancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Location = new Point(262, 78), Size = new Size(78, 28) };

                f.Controls.AddRange(new Control[] { lbl, txt, ok, cancel });
                f.AcceptButton = ok;
                f.CancelButton = cancel;

                OfficeThemeHelper.ApplyToControlTree(f, OfficeThemeHelper.GetCurrentPalette());
                return f.ShowDialog() == DialogResult.OK ? txt.Text.Trim() : null;
            }
        }
    }
}
