using System;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Win32;

namespace StyleHub.UI
{
    /// <summary>
    /// 读取本机 Microsoft Office 主题（深色/浅色）并自动为 WinForms 侧边栏与对话框配色。
    /// </summary>
    public static class OfficeThemeHelper
    {
        public class ThemePalette
        {
            public bool IsDark { get; set; }
            public Color Surface { get; set; }
            public Color ControlBg { get; set; }
            public Color PreviewBg { get; set; }
            public Color TextPrimary { get; set; }
            public Color TextMuted { get; set; }
            public Color Accent { get; set; }
            public Color Danger { get; set; }
            public Color Border { get; set; }
        }

        public static bool IsOfficeDarkTheme()
        {
            try
            {
                string[] paths = new string[]
                {
                    @"Software\Microsoft\Office\16.0\Common",
                    @"Software\Microsoft\Office\15.0\Common"
                };

                foreach (string p in paths)
                {
                    using (RegistryKey key = Registry.CurrentUser.OpenSubKey(p))
                    {
                        if (key != null)
                        {
                            object val = key.GetValue("UI Theme");
                            if (val != null)
                            {
                                int themeCode;
                                if (int.TryParse(val.ToString(), out themeCode))
                                {
                                    // Office UI Theme: 3 = Dark Gray, 4 = Black
                                    if (themeCode == 3 || themeCode == 4)
                                        return true;
                                    // 6 = Use System Setting -> check Windows AppsUseLightTheme
                                    if (themeCode == 6)
                                        return IsWindowsDarkMode();
                                    return false;
                                }
                            }
                        }
                    }
                }
            }
            catch { }
            return IsWindowsDarkMode();
        }

        private static bool IsWindowsDarkMode()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                {
                    if (key != null)
                    {
                        object val = key.GetValue("AppsUseLightTheme");
                        if (val != null)
                        {
                            int light;
                            if (int.TryParse(val.ToString(), out light))
                            {
                                return light == 0;
                            }
                        }
                    }
                }
            }
            catch { }
            return false;
        }

        public static ThemePalette GetCurrentPalette()
        {
            if (IsOfficeDarkTheme())
            {
                return new ThemePalette
                {
                    IsDark = true,
                    Surface = Color.FromArgb(38, 38, 38),
                    ControlBg = Color.FromArgb(51, 51, 51),
                    PreviewBg = Color.FromArgb(45, 45, 48),
                    TextPrimary = Color.FromArgb(240, 240, 240),
                    TextMuted = Color.FromArgb(180, 180, 180),
                    Accent = Color.FromArgb(0, 120, 212),
                    Danger = Color.FromArgb(242, 116, 116),
                    Border = Color.FromArgb(78, 78, 78)
                };
            }

            return new ThemePalette
            {
                IsDark = false,
                Surface = Color.White,
                ControlBg = Color.FromArgb(248, 249, 250),
                PreviewBg = Color.FromArgb(250, 250, 252),
                TextPrimary = Color.FromArgb(30, 30, 30),
                TextMuted = Color.FromArgb(90, 90, 90),
                Accent = Color.FromArgb(0, 120, 212),
                Danger = Color.FromArgb(180, 40, 40),
                Border = Color.FromArgb(210, 210, 210)
            };
        }

        public static void ApplyToControlTree(Control root, ThemePalette palette)
        {
            if (root == null || palette == null) return;

            root.BackColor = palette.Surface;
            root.ForeColor = palette.TextPrimary;

            ApplyRecursive(root, palette);
        }

        private static void ApplyRecursive(Control parent, ThemePalette palette)
        {
            foreach (Control c in parent.Controls)
            {
                if (c is Button)
                {
                    Button btn = (Button)c;
                    if (btn.Tag as string == "Primary")
                    {
                        btn.BackColor = palette.Accent;
                        btn.ForeColor = Color.White;
                        btn.FlatStyle = FlatStyle.Flat;
                        btn.FlatAppearance.BorderColor = palette.Accent;
                    }
                    else
                    {
                        btn.BackColor = palette.ControlBg;
                        btn.ForeColor = (btn.Tag as string == "Danger") ? palette.Danger : palette.TextPrimary;
                        btn.FlatStyle = FlatStyle.Flat;
                        btn.FlatAppearance.BorderColor = palette.Border;
                    }
                }
                else if (c is TextBox || c is ComboBox || c is ListBox || c is CheckedListBox || c is ListView)
                {
                    c.BackColor = palette.ControlBg;
                    c.ForeColor = palette.TextPrimary;
                }
                else if (c is GroupBox)
                {
                    c.BackColor = palette.Surface;
                    c.ForeColor = palette.TextPrimary;
                }
                else if (c is Label)
                {
                    if (c.Tag as string == "Muted")
                        c.ForeColor = palette.TextMuted;
                    else if (c.Tag as string == "Accent")
                        c.ForeColor = palette.IsDark ? Color.FromArgb(108, 188, 255) : Color.FromArgb(0, 90, 158);
                    else if (c.Tag as string != "PreviewSample")
                        c.ForeColor = palette.TextPrimary;
                }
                else if (c is Panel)
                {
                    if (c.Tag as string == "PreviewBox")
                        c.BackColor = palette.PreviewBg;
                    else if (c.Tag as string == "StyleCard")
                        c.BackColor = palette.ControlBg;
                    else
                        c.BackColor = palette.Surface;
                }

                if (c.HasChildren)
                {
                    ApplyRecursive(c, palette);
                }
            }
        }
    }
}
