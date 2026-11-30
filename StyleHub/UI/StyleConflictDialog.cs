using System;
using System.Drawing;
using System.Windows.Forms;
using StyleHub.Models;

namespace StyleHub.UI
{
    /// <summary>
    /// 同名样式冲突决策对话框（V1.1）：支持覆盖、重命名、跳过，批量场景支持“对后续冲突应用相同操作”，并自动跟随 Office 深/浅色主题。
    /// </summary>
    public class StyleConflictDialog : Form
    {
        public ConflictResolutionResult Result { get; private set; }

        private readonly RadioButton _rbOverwrite;
        private readonly RadioButton _rbRename;
        private readonly RadioButton _rbSkip;
        private readonly TextBox _txtNewName;
        private readonly CheckBox _chkApplyAll;

        public StyleConflictDialog(
            string styleName,
            StyleFormatSummary existingFormat,
            StyleFormatSummary incomingFormat,
            bool showApplyToAll)
        {
            Result = new ConflictResolutionResult { Action = ConflictResolutionAction.Skip };

            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "样式冲突处理 — StyleHub";
            Size = new Size(540, showApplyToAll ? 404 : 374);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Microsoft YaHei UI", 9F);

            var lblTitle = new Label
            {
                Text = string.Format("目标位置已存在同名但定义不同的样式：“{0}”", styleName),
                Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold),
                AutoSize = false,
                Location = new Point(18, 16),
                Size = new Size(490, 26)
            };

            var grpCompare = new GroupBox
            {
                Text = "格式定义对比",
                Location = new Point(18, 48),
                Size = new Size(490, 126)
            };

            var lblExisting = new Label
            {
                Text = "现有定义：" + (existingFormat != null ? existingFormat.ToReadableDescription() : "（无详细信息）"),
                Location = new Point(12, 24),
                Size = new Size(466, 44),
                Tag = "Muted"
            };

            var lblIncoming = new Label
            {
                Text = "待写入定义：" + (incomingFormat != null ? incomingFormat.ToReadableDescription() : "（无详细信息）"),
                Location = new Point(12, 72),
                Size = new Size(466, 44),
                Tag = "Accent"
            };

            grpCompare.Controls.Add(lblExisting);
            grpCompare.Controls.Add(lblIncoming);

            _rbSkip = new RadioButton
            {
                Text = "跳过（保留现有样式，不执行写入）",
                Location = new Point(22, 186),
                Size = new Size(470, 24),
                Checked = true
            };

            _rbRename = new RadioButton
            {
                Text = "重命名后写入新样式名称：",
                Location = new Point(22, 216),
                Size = new Size(210, 24)
            };

            _txtNewName = new TextBox
            {
                Text = styleName + "_StyleHub",
                Location = new Point(236, 216),
                Size = new Size(268, 24),
                Enabled = false
            };

            _rbOverwrite = new RadioButton
            {
                Text = "覆盖现有样式定义（会更新目标中该样式的格式）",
                Location = new Point(22, 248),
                Size = new Size(470, 24)
            };

            _rbRename.CheckedChanged += delegate { _txtNewName.Enabled = _rbRename.Checked; };

            int nextY = 282;
            _chkApplyAll = new CheckBox
            {
                Text = "对本次批量操作中的后续同类冲突执行相同操作",
                Location = new Point(22, nextY),
                Size = new Size(470, 24),
                Visible = showApplyToAll
            };

            int btnY = showApplyToAll ? 318 : 288;
            var btnOk = new Button
            {
                Text = "确定执行",
                Tag = "Primary",
                DialogResult = DialogResult.None,
                Location = new Point(320, btnY),
                Size = new Size(90, 30)
            };
            btnOk.Click += BtnOk_Click;

            var btnCancel = new Button
            {
                Text = "取消",
                DialogResult = DialogResult.Cancel,
                Location = new Point(418, btnY),
                Size = new Size(90, 30)
            };

            Controls.AddRange(new Control[]
            {
                lblTitle, grpCompare, _rbSkip, _rbRename, _txtNewName, _rbOverwrite, _chkApplyAll, btnOk, btnCancel
            });

            AcceptButton = btnOk;
            CancelButton = btnCancel;

            var palette = OfficeThemeHelper.GetCurrentPalette();
            OfficeThemeHelper.ApplyToControlTree(this, palette);
            _rbOverwrite.ForeColor = palette.Danger;
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            bool applyAll = _chkApplyAll.Visible && _chkApplyAll.Checked;
            if (_rbOverwrite.Checked)
            {
                Result = new ConflictResolutionResult
                {
                    Action = ConflictResolutionAction.Overwrite,
                    ApplyToAll = applyAll
                };
            }
            else if (_rbRename.Checked)
            {
                if (string.IsNullOrWhiteSpace(_txtNewName.Text))
                {
                    MessageBox.Show("请输入重命名后的样式名称。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                Result = new ConflictResolutionResult
                {
                    Action = ConflictResolutionAction.Rename,
                    NewStyleName = _txtNewName.Text.Trim(),
                    ApplyToAll = applyAll
                };
            }
            else
            {
                Result = new ConflictResolutionResult
                {
                    Action = ConflictResolutionAction.Skip,
                    ApplyToAll = applyAll
                };
            }

            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
