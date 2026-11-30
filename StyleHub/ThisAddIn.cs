using System;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Microsoft.Office.Tools;
using StyleHub.Core;
using StyleHub.UI;

namespace StyleHub
{
    public partial class ThisAddIn
    {
        public StyleLibraryRepository Repository { get; private set; }
        public WordStyleService StyleService { get; private set; }
        public CustomTaskPane StyleHubTaskPane { get; private set; }
        public StyleHubTaskPaneControl TaskPaneControl { get; private set; }
        private StyleHubRibbon _ribbon;

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            _ribbon = new StyleHubRibbon();
            return _ribbon;
        }

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                Logger.Info("StyleHub 插件启动...");
                Repository = new StyleLibraryRepository();
                StyleService = new WordStyleService(Application, Repository);

                TaskPaneControl = new StyleHubTaskPaneControl(Repository, StyleService, RefreshRibbon);
                StyleHubTaskPane = CustomTaskPanes.Add(TaskPaneControl, "StyleHub 样式中心");
                StyleHubTaskPane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                StyleHubTaskPane.Width = Math.Max(380, Math.Min(620, Repository.Settings.TaskPaneWidth));
                StyleHubTaskPane.Visible = Repository.Settings.ShowTaskPaneOnStartup;
                StyleHubTaskPane.VisibleChanged += StyleHubTaskPane_VisibleChanged;

                Application.WindowSelectionChange += Application_WindowSelectionChange;
                Logger.Info("StyleHub 插件初始化完成。数据目录：" + Repository.RootDirectory);
            }
            catch (Exception ex)
            {
                Logger.Error("StyleHub 启动失败", ex);
                MessageBox.Show(
                    "StyleHub 样式中心启动时发生异常：\n" + ex.Message,
                    "StyleHub 错误",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void StyleHubTaskPane_VisibleChanged(object sender, EventArgs e)
        {
            if (StyleHubTaskPane != null && Repository != null)
            {
                Repository.Settings.ShowTaskPaneOnStartup = StyleHubTaskPane.Visible;
                    // 窗口很窄时 Word 会把窗格压缩到几十像素，不应把这个不可用宽度写回设置。
                    if (StyleHubTaskPane.Width >= 300)
                        Repository.Settings.TaskPaneWidth = StyleHubTaskPane.Width;
                Repository.SaveSettings();
            }
            RefreshRibbon();
        }

        public void ToggleTaskPane()
        {
            if (StyleHubTaskPane == null) return;
            StyleHubTaskPane.Visible = !StyleHubTaskPane.Visible;
            if (StyleHubTaskPane.Visible && TaskPaneControl != null)
            {
                EnsureTaskPaneWidth();
                TaskPaneControl.ReloadAll();
            }
        }

        /// <summary>
        /// Word 在某些窗口尺寸下会把任务窗格压缩到几十像素；打开时恢复一个可用宽度。
        /// </summary>
        public void EnsureTaskPaneWidth()
        {
            if (StyleHubTaskPane == null) return;
            int desired = Repository != null
                ? Math.Max(380, Math.Min(620, Repository.Settings.TaskPaneWidth))
                : 400;
            if (StyleHubTaskPane.Width < 300)
            {
                StyleHubTaskPane.Width = desired;
            }
        }

        public void ShowNativeGallery(Models.StyleLibrary library)
        {
            try
            {
                string message;
                // 切库只做隔离式写入，绝不弹出样式冲突对话框，也不覆盖文档原有同名样式。
                if (!StyleService.ShowLibraryInGallery(library, null, out message))
                    MessageBox.Show(message, "当前文档的样式栏", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Logger.Error("更新 Word 样式栏失败", ex);
                MessageBox.Show(ex.Message, "更新 Word 样式栏失败");
            }
        }

        public void RefreshUI()
        {
            if (TaskPaneControl != null)
            {
                TaskPaneControl.ReloadAll();
            }
            RefreshRibbon();
        }

        public void RefreshRibbon()
        {
            if (_ribbon != null)
            {
                _ribbon.Invalidate();
            }
        }

        public void SetRibbonCategoryFilter(string category)
        {
            if (_ribbon != null)
            {
                _ribbon.SetCategoryFilter(category);
            }
        }

        private void Application_WindowSelectionChange(Microsoft.Office.Interop.Word.Selection sel)
        {
            try
            {
                if (_ribbon != null) _ribbon.InvalidateScenarioCards();
                if (TaskPaneControl != null)
                {
                    TaskPaneControl.RefreshCardHighlight();
                }
            }
            catch { }
            finally
            {
                ComReleaseScope.SafeRelease(sel);
            }
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                Logger.Info("StyleHub 插件正在卸载...");
                try { Application.WindowSelectionChange -= Application_WindowSelectionChange; } catch { }
                if (StyleHubTaskPane != null)
                {
                    StyleHubTaskPane.VisibleChanged -= StyleHubTaskPane_VisibleChanged;
                    if (Repository != null)
                    {
                        Repository.Settings.TaskPaneWidth = StyleHubTaskPane.Width;
                        Repository.SaveSettings();
                    }
                    CustomTaskPanes.Remove(StyleHubTaskPane);
                    StyleHubTaskPane = null;
                }

                if (TaskPaneControl != null)
                {
                    TaskPaneControl.Dispose();
                    TaskPaneControl = null;
                }

                StyleService = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                Logger.Info("StyleHub 插件已干净退出。");
            }
            catch (Exception ex)
            {
                Logger.Error("StyleHub 卸载清理异常", ex);
            }
        }

        #region VSTO 生成的代码

        private void InternalStartup()
        {
            this.Startup += new EventHandler(ThisAddIn_Startup);
            this.Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
