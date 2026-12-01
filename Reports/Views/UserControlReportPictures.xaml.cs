using Microsoft.Win32;
using NLog;
using ORT一键报告.Services;
using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media.Imaging;

namespace ORT一键报告.Reports.Views
{
    /// <summary>
    /// ReportPicturesWidget.xaml 的交互逻辑
    /// </summary>
    public partial class ReportPicturesWidget : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();

        public ReportPicturesWidget()
        {
            InitializeComponent();
        }

        private void Label_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (sender is Label label && label.Tag is string imageName)
            {
                FileDialog img = new OpenFileDialog
                {
                    Filter = "图片文件|*.png;*.jpg;*.jpeg;*.gif"
                };
                _ = img.ShowDialog();

                if (img.FileName is string img_path && img_path != "")
                {
                    if (FindName(imageName) is Image image)
                    {
                        image.Source = new BitmapImage(new Uri(img_path));
                    }
                }
                else
                {
                    _logger.Warn("未选择图片");
                    _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_NoImage"));
                }
            }
        }

        private void Image_MouseRightButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (sender is Image image)
            {
                FileDialog imgDialog = new OpenFileDialog()
                {
                    Filter = "图片|*.png;*.jpg;*.jepg",
                };
                if (imgDialog.ShowDialog() == true)
                {
                    string imgName = imgDialog.FileName;
                    image.Source = new BitmapImage(new Uri(imgName));
                }
            }
            else
            {
                _logger.Warn("未选择图片");
                _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_NoImage"));
            }
        }
    }
}
