using ORT一键报告.Services;
using System;
using System.Linq;
using System.Windows;
using System.Windows.Threading;

namespace ORT一键报告
{
    /// <summary>
    /// 统一的提示框入口：外观与交互都用本程序的 <see cref="Main.Views.WindowMessageBox"/>，
    /// 签名对齐 <see cref="System.Windows.MessageBox"/> 的常用重载，所以调用处只要把
    /// <c>MessageBox.Show(…)</c> 换成 <c>MessageBoxEx.Show(…)</c>，其余参数与返回值都不用动。
    ///
    /// 放在根命名空间是有意的：各层（Plans/Admin/Review/…）都在 ORT一键报告.* 下，
    /// 不用再补 using。
    /// </summary>
    public static class MessageBoxEx
    {
        /// <summary>只有一句正文（标题取默认的「提示」）</summary>
        public static MessageBoxResult Show(string messageBoxText) => ShowCore(null, messageBoxText, null, MessageBoxButton.OK, MessageBoxImage.None);

        /// <summary>正文 + 标题</summary>
        public static MessageBoxResult Show(string messageBoxText, string caption)
            => ShowCore(null, messageBoxText, caption, MessageBoxButton.OK, MessageBoxImage.None);

        /// <summary>正文 + 标题 + 按钮</summary>
        public static MessageBoxResult Show(string messageBoxText, string caption, MessageBoxButton button)
            => ShowCore(null, messageBoxText, caption, button, MessageBoxImage.None);

        /// <summary>正文 + 标题 + 按钮 + 图标</summary>
        public static MessageBoxResult Show(string messageBoxText, string caption, MessageBoxButton button, MessageBoxImage icon)
            => ShowCore(null, messageBoxText, caption, button, icon);

        /// <summary>指定属主窗口</summary>
        public static MessageBoxResult Show(Window owner, string messageBoxText)
            => ShowCore(owner, messageBoxText, null, MessageBoxButton.OK, MessageBoxImage.None);

        /// <summary>指定属主窗口 + 标题</summary>
        public static MessageBoxResult Show(Window owner, string messageBoxText, string caption)
            => ShowCore(owner, messageBoxText, caption, MessageBoxButton.OK, MessageBoxImage.None);

        /// <summary>指定属主窗口 + 标题 + 按钮</summary>
        public static MessageBoxResult Show(Window owner, string messageBoxText, string caption, MessageBoxButton button)
            => ShowCore(owner, messageBoxText, caption, button, MessageBoxImage.None);

        /// <summary>指定属主窗口 + 标题 + 按钮 + 图标</summary>
        public static MessageBoxResult Show(Window owner, string messageBoxText, string caption, MessageBoxButton button, MessageBoxImage icon)
            => ShowCore(owner, messageBoxText, caption, button, icon);

        /// <summary>
        /// 真正弹窗：自动挑属主（传进来的 > 当前激活窗口 > 主窗口），
        /// 不在 UI 线程时切回 UI 线程，避免后台任务里弹框直接抛「调用线程必须为 STA」。
        /// </summary>
        private static MessageBoxResult ShowCore(Window owner, string message, string caption,
            MessageBoxButton button, MessageBoxImage icon)
        {
            Application app = Application.Current;
            if (app?.Dispatcher != null && !app.Dispatcher.CheckAccess())
            {
                return app.Dispatcher.Invoke(
                    () => ShowCore(owner, message, caption, button, icon),
                    DispatcherPriority.Normal);
            }

            Window actualOwner = owner
                ?? app?.Windows.OfType<Window>().FirstOrDefault(w => w.IsActive && w.IsVisible)
                ?? app?.MainWindow;

            var window = new Main.Views.WindowMessageBox(message, caption, button, icon);
            if (actualOwner != null && actualOwner.IsVisible && !ReferenceEquals(actualOwner, window))
            {
                window.Owner = actualOwner;
                window.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            }
            else
            {
                window.WindowStartupLocation = WindowStartupLocation.CenterScreen;
            }

            window.ShowDialog();
            return window.Result;
        }
    }
}
