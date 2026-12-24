using System;
using System.ComponentModel;
using System.Windows;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 下载/解压更新包时的进度窗口：显示两条进度条与当前正在做的事。
    /// 更新期间不允许手动关掉，避免下载/解压半途而废；出错或完成由 UpdateService 关闭。
    /// </summary>
    public partial class WindowUpdateProgress : Window
    {
        private bool _allowClose;

        public WindowUpdateProgress(string currentVersion, string targetVersion)
        {
            InitializeComponent();
            txt_version.Text = "当前版本：" + currentVersion + "    目标版本：" + targetVersion;
            txt_title.Text = "正在更新到 " + targetVersion;
        }

        public void Apply(UpdateProgressInfo info)
        {
            if (info == null)
            {
                return;
            }
            if (info.Status != null)
            {
                txt_status.Text = info.Status;
            }
            if (info.DownloadPercent >= 0)
            {
                pb_download.Value = Math.Max(0, Math.Min(100, info.DownloadPercent));
            }
            if (info.DownloadText != null)
            {
                txt_download.Text = info.DownloadText;
            }
            if (info.ExtractPercent >= 0)
            {
                pb_extract.Value = Math.Max(0, Math.Min(100, info.ExtractPercent));
            }
            if (info.ExtractText != null)
            {
                txt_extract.Text = info.ExtractText;
            }
        }

        /// <summary>允许关闭并关闭（完成或失败时由 UpdateService 调用）。</summary>
        public void CloseForUpdate()
        {
            _allowClose = true;
            Close();
        }

        private void Window_Closing(object sender, CancelEventArgs e)
        {
            if (!_allowClose)
            {
                e.Cancel = true;
            }
        }
    }

    /// <summary>进度窗口的一次刷新；-1 / null 表示该项保持不变。</summary>
    public sealed class UpdateProgressInfo
    {
        public string Status { get; set; }
        public double DownloadPercent { get; set; } = -1;
        public string DownloadText { get; set; }
        public double ExtractPercent { get; set; } = -1;
        public string ExtractText { get; set; }
    }
}
