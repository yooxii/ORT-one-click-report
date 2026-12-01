using ORT一键报告.Services;
using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;

namespace ORT一键报告.Main.Views
{
    /// <summary>
    /// 自定义提示窗口：替代系统 MessageBox，外观跟随主题（窗口底色、边框圆角、正文颜色都用主题画刷），
    /// 正文支持换行与超长滚动。由 <see cref="MessageBoxEx"/> 统一调用，业务代码不要直接 new。
    /// </summary>
    public partial class WindowMessageBox : Window
    {
        /// <summary>用户的选择（未点按钮就关窗时由 <see cref="OnClosed"/> 补默认值）</summary>
        public MessageBoxResult Result { get; private set; } = MessageBoxResult.None;

        public WindowMessageBox(string message, string caption, MessageBoxButton button, MessageBoxImage icon)
        {
            InitializeComponent();
            txt_caption.Text = string.IsNullOrWhiteSpace(caption) ? LanguageService.Get("Msg_Title_Info") : caption;
            txt_message.Text = message ?? string.Empty;
            ApplyIcon(icon);
            BuildButtons(button);
        }

        /// <summary>按图标类型上色填字形；None 就把图标整个藏起来</summary>
        private void ApplyIcon(MessageBoxImage icon)
        {
            string glyph;
            Brush brush;
            switch (icon)
            {
                case MessageBoxImage.Warning:
                    glyph = "!";
                    brush = new SolidColorBrush(Color.FromRgb(0xB7, 0x79, 0x1F));
                    break;
                case MessageBoxImage.Error:
                    glyph = "✕";
                    brush = new SolidColorBrush(Color.FromRgb(0xC5, 0x30, 0x30));
                    break;
                case MessageBoxImage.Question:
                    glyph = "?";
                    brush = new SolidColorBrush(Color.FromRgb(0x2B, 0x6C, 0xB0));
                    break;
                case MessageBoxImage.Information:
                    glyph = "i";
                    brush = new SolidColorBrush(Color.FromRgb(0x2B, 0x6C, 0xB0));
                    break;
                default:
                    pnl_icon.Visibility = Visibility.Collapsed;
                    return;
            }
            brush.Freeze();
            ell_icon.Fill = brush;
            txt_iconGlyph.Text = glyph;
        }

        /// <summary>
        /// 按 MessageBoxButton 生成按钮：主按钮（确定 / 是）回车触发，取消类按钮 Esc 触发；
        /// 关闭窗口时的返回值按 Windows 的老规矩来（只有 OK 的窗口关掉算 OK）。
        /// </summary>
        private void BuildButtons(MessageBoxButton button)
        {
            switch (button)
            {
                case MessageBoxButton.OKCancel:
                    AddButton(LanguageService.Get("Common_Cancel"), MessageBoxResult.Cancel, false, true);
                    AddButton(LanguageService.Get("Common_OK"), MessageBoxResult.OK, true, false);
                    break;
                case MessageBoxButton.YesNo:
                    AddButton(LanguageService.Get("Common_No"), MessageBoxResult.No, false, true);
                    AddButton(LanguageService.Get("Common_Yes"), MessageBoxResult.Yes, true, false);
                    break;
                case MessageBoxButton.YesNoCancel:
                    AddButton(LanguageService.Get("Common_Cancel"), MessageBoxResult.Cancel, false, true);
                    AddButton(LanguageService.Get("Common_No"), MessageBoxResult.No, false, false);
                    AddButton(LanguageService.Get("Common_Yes"), MessageBoxResult.Yes, true, false);
                    break;
                default:
                    AddButton(LanguageService.Get("Common_OK"), MessageBoxResult.OK, true, false);
                    break;
            }
        }

        private void AddButton(string text, MessageBoxResult result, bool isDefault, bool isCancel)
        {
            var button = new Button
            {
                Content = text,
                MinWidth = 88,
                Padding = new Thickness(12, 3, 12, 3),
                Margin = new Thickness(8, 0, 0, 0),
                IsDefault = isDefault,
                IsCancel = isCancel
            };
            button.Click += (s, e) =>
            {
                Result = result;
                DialogResult = true;
            };
            pnl_buttons.Children.Add(button);
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();

        /// <summary>点标题/空白区域可以拖动窗口（按钮和正文滚动区除外）</summary>
        private void Border_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.OriginalSource is DependencyObject source && IsInteractive(source))
            {
                return;
            }
            try
            {
                DragMove();
            }
            catch (InvalidOperationException)
            {
                // 没按下主键就调 DragMove 会抛，忽略即可
            }
        }

        /// <summary>落在按钮 / 滚动区里的点击不当作拖动</summary>
        private static bool IsInteractive(DependencyObject source)
        {
            DependencyObject current = source;
            while (current != null)
            {
                if (current is Button || current is ScrollBar || current is ScrollViewer)
                {
                    return true;
                }
                current = VisualTreeHelper.GetParent(current);
            }
            return false;
        }

        /// <summary>关闭窗口（✕ / Esc / Alt+F4）时按按钮类型给出默认结果</summary>
        protected override void OnClosed(System.EventArgs e)
        {
            if (Result == MessageBoxResult.None)
            {
                Result = DefaultResultOnClose();
            }
            base.OnClosed(e);
        }

        /// <summary>直接关窗时的返回值：只有「确定」才是 OK，带取消的算 Cancel，是/否算 No</summary>
        private MessageBoxResult DefaultResultOnClose()
        {
            if (pnl_buttons.Children.Count == 1 && pnl_buttons.Children[0] is Button only)
            {
                return string.Equals(only.Content?.ToString(), LanguageService.Get("Common_OK"))
                    ? MessageBoxResult.OK
                    : MessageBoxResult.Cancel;
            }
            foreach (object child in pnl_buttons.Children)
            {
                if (child is Button button && button.IsCancel)
                {
                    return button.Content?.ToString() == LanguageService.Get("Common_Cancel")
                        ? MessageBoxResult.Cancel
                        : MessageBoxResult.No;
                }
            }
            return MessageBoxResult.Cancel;
        }
    }
}
