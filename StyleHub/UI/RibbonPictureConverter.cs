using System;
using System.Drawing;
using System.Windows.Forms;

namespace StyleHub.UI
{
    /// <summary>
    /// 把 GDI+ 位图转换为 Office RibbonX 回调要求的 IPictureDisp。
    /// </summary>
    internal sealed class RibbonPictureConverter : AxHost
    {
        private RibbonPictureConverter() : base(string.Empty)
        {
        }

        public static object ToPicture(Image image)
        {
            if (image == null) return null;
            return GetIPictureDispFromPicture(image);
        }
    }
}
