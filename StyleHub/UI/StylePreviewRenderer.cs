using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using StyleHub.Models;

namespace StyleHub.UI
{
    /// <summary>
    /// 生成功能区样式卡片的真实格式预览位图（字体/字号/粗斜体/颜色/对齐）。
    /// </summary>
    internal static class StylePreviewRenderer
    {
        public static Image RenderCard(StyleEntry entry, bool active, int width, int height)
        {
            var bmp = new Bitmap(width, height);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
                g.Clear(Color.Transparent);

                var palette = OfficeThemeHelper.GetCurrentPalette();
                Color border = active ? palette.Accent : palette.Border;
                Color fill = active
                    ? (palette.IsDark ? Color.FromArgb(36, 66, 96) : Color.FromArgb(232, 242, 252))
                    : palette.PreviewBg;
                using (var path = RoundedRect(new Rectangle(0, 0, width - 1, height - 1), 4))
                using (var brush = new SolidBrush(fill))
                using (var pen = new Pen(border, active ? 2f : 1f))
                {
                    g.FillPath(brush, path);
                    g.DrawPath(pen, path);
                }

                var fmt = entry != null ? entry.Format : null;
                string name = entry != null ? (entry.Name ?? "") : "";
                using (var nameFont = new Font("Microsoft YaHei UI", 7.5f, FontStyle.Regular, GraphicsUnit.Point))
                using (var nameBrush = new SolidBrush(palette.TextMuted))
                {
                    var nameRect = new RectangleF(6, 3, width - 12, 14);
                    using (var sf = new StringFormat { Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
                    {
                        g.DrawString(name, nameFont, nameBrush, nameRect, sf);
                    }
                }

                using (var sampleFont = BuildSampleFont(fmt))
                using (var sampleBrush = new SolidBrush(ResolveSampleColor(fmt, palette)))
                {
                    var sampleRect = new RectangleF(6, 17, width - 12, height - 20);
                    using (var sf = new StringFormat { Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
                    {
                        g.DrawString("样式 AaBb 123", sampleFont, sampleBrush, sampleRect, sf);
                    }
                }
            }
            return bmp;
        }

        public static Image RenderGlyph(StyleEntry entry, int size)
        {
            var bmp = new Bitmap(size, size);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
                g.Clear(Color.Transparent);

                var fmt = entry != null ? entry.Format : null;
                var palette = OfficeThemeHelper.GetCurrentPalette();
                using (var sampleFont = BuildSampleFont(fmt, Math.Max(6f, Math.Min(16f, (fmt != null && fmt.FontSize > 0) ? fmt.FontSize : 9f))))
                using (var brush = new SolidBrush(ResolveSampleColor(fmt, palette)))
                using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                {
                    g.DrawString("A", sampleFont, brush, new RectangleF(0, 0, size, size), sf);
                }
            }
            return bmp;
        }

        /// <summary>功能区大按钮的 48×48 预览图：透明底、真实字体样张、当前样式蓝色描边。</summary>
        public static Image RenderButtonPreview(StyleEntry entry, bool active, int width, int height)
        {
            var bmp = new Bitmap(width, height);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
                g.Clear(Color.Transparent);

                var palette = OfficeThemeHelper.GetCurrentPalette();
                if (active)
                {
                    using (var path = RoundedRect(new Rectangle(0, 0, width - 1, height - 1), 5))
                    using (var fill = new SolidBrush(palette.IsDark ? Color.FromArgb(36, 66, 96) : Color.FromArgb(232, 242, 252)))
                    using (var pen = new Pen(palette.Accent, 2f))
                    {
                        g.FillPath(fill, path);
                        g.DrawPath(pen, path);
                    }
                }

                var fmt = entry != null ? entry.Format : null;
                using (var sampleFont = BuildSampleFont(fmt, 13f))
                using (var brush = new SolidBrush(ResolveSampleColor(fmt, palette)))
                using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                {
                    g.DrawString("Aa", sampleFont, brush, new RectangleF(1, 1, width - 2, height - 2), sf);
                }
            }
            return bmp;
        }

        private static Font BuildSampleFont(StyleFormatSummary fmt)
        {
            return BuildSampleFont(fmt, 10f);
        }

        private static Font BuildSampleFont(StyleFormatSummary fmt, float fallbackSize)
        {
            string family = "Microsoft YaHei UI";
            if (fmt != null)
            {
                if (!string.IsNullOrWhiteSpace(fmt.FontNameFarEast)) family = fmt.FontNameFarEast.Trim();
                else if (!string.IsNullOrWhiteSpace(fmt.FontNameAscii)) family = fmt.FontNameAscii.Trim();
            }

            float size = (fmt != null && fmt.FontSize > 0) ? fmt.FontSize : fallbackSize;
            size = Math.Max(6f, Math.Min(15f, size));

            FontStyle style = FontStyle.Regular;
            if (fmt != null)
            {
                if (fmt.Bold) style |= FontStyle.Bold;
                if (fmt.Italic) style |= FontStyle.Italic;
                if (fmt.Underline) style |= FontStyle.Underline;
            }

            try
            {
                return new Font(family, size, style, GraphicsUnit.Point);
            }
            catch
            {
                try { return new Font("Microsoft YaHei UI", size, style, GraphicsUnit.Point); }
                catch { return new Font(FontFamily.GenericSansSerif, 9f, style, GraphicsUnit.Point); }
            }
        }

        private static Color ResolveSampleColor(StyleFormatSummary fmt, OfficeThemeHelper.ThemePalette palette)
        {
            if (fmt != null && !string.IsNullOrWhiteSpace(fmt.ColorHex) &&
                !string.Equals(fmt.ColorHex, "#000000", StringComparison.OrdinalIgnoreCase))
            {
                try { return ColorTranslator.FromHtml(fmt.ColorHex); }
                catch { }
            }
            return palette.TextPrimary;
        }

        private static GraphicsPath RoundedRect(Rectangle rect, int radius)
        {
            var path = new GraphicsPath();
            int d = radius * 2;
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}
