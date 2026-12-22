using ORT一键报告.Services;
using System.Reflection;
using System.Windows;

namespace ORT一键报告.Main.Views
{
    public partial class WindowAbout : Window
    {
        public WindowAbout()
        {
            InitializeComponent();
            var version = Assembly.GetEntryAssembly()?.GetName().Version;
            txt_version.Text = "当前版本：" + (version?.ToString(4) ?? "未知");
        }

        private async void CheckUpdate_Click(object sender, RoutedEventArgs e)
        {
            IsEnabled = false;
            try { await UpdateService.CheckAndPromptAsync(this, manual: true); }
            finally { if (IsVisible) IsEnabled = true; }
        }

        private void Close_Click(object sender, RoutedEventArgs e) => Close();
    }
}
