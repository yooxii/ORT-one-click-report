using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 计划表/领退表右键「检查完成情况」的结果窗口：显示该记录的报告文件夹、
    /// 报告检查明细与打包结果；检查通过时已生成供上传的 zip，但本窗口不写数据库、不改报告状态。
    /// </summary>
    public partial class WindowOrtReportCompletion : Window
    {
        private readonly List<OrtReportCompletionItem> _items;

        /// <summary>点「自动上传」后带出的选中项；窗口关闭后由调用方执行真正的自动补录+上传</summary>
        public OrtReportCompletionItem AutoUploadItem { get; private set; }

        public WindowOrtReportCompletion(IEnumerable<OrtReportCompletionItem> items, string sourceLabel)
        {
            InitializeComponent();
            _items = items == null ? new List<OrtReportCompletionItem>() : items.ToList();
            txt_source.Text = sourceLabel ?? string.Empty;
            grid_results.ItemsSource = _items;
            if (_items.Count > 0)
            {
                grid_results.SelectedIndex = 0;
            }
            else
            {
                ShowSelected();
            }
        }

        private void Grid_Results_SelectionChanged(object sender, SelectionChangedEventArgs e) => ShowSelected();

        private void ShowSelected()
        {
            OrtReportCompletionItem item = grid_results.SelectedItem as OrtReportCompletionItem;
            grid_items.ItemsSource = item?.Result?.Items ?? new List<OrtReportTestItem>();
            txt_details.Text = BuildDetails(item);
            btn_openFolder.IsEnabled = item != null && item.FolderExists;
            btn_openPackage.IsEnabled = item != null && !string.IsNullOrWhiteSpace(item.PackagePath)
                                        && System.IO.File.Exists(item.PackagePath);
            btn_autoUpload.IsEnabled = item != null && item.PlanId > 0 && item.FolderExists;
        }

        private static string BuildDetails(OrtReportCompletionItem item)
        {
            if (item == null)
            {
                return "没有检查结果";
            }
            var sb = new StringBuilder();
            sb.AppendLine("工令：" + item.JobNo + "    机种：" + item.Model
                          + (string.IsNullOrWhiteSpace(item.TestProject) ? "" : "    测试项目：" + item.TestProject));
            sb.AppendLine("报告文件夹：" + (string.IsNullOrWhiteSpace(item.ReportFolder)
                ? "（未找到）"
                : item.ReportFolder));
            OrtReportCheckResult result = item.Result;
            if (result != null)
            {
                if (item.FolderExists)
                {
                    sb.AppendLine("报告名：" + (result.Name ?? "") + "    S/N：" + (result.Sn ?? ""));
                    sb.AppendLine("机种：" + (result.Model ?? "") + "    测试日期：" + (result.TestDate ?? "")
                                  + "    开始：" + item.StartDate + "    结束：" + item.EndDate
                                  + "    测试结果：" + (string.IsNullOrWhiteSpace(item.TestResult) ? "未知" : item.TestResult));
                }
                sb.AppendLine("检查判定：" + item.Verdict);
                sb.AppendLine("打包输出：" + (string.IsNullOrWhiteSpace(item.PackagePath)
                    ? "（未生成）"
                    : item.PackagePath));
                if (result.Issues != null && result.Issues.Count > 0)
                {
                    sb.AppendLine("问题：");
                    foreach (string issue in result.Issues)
                    {
                        sb.AppendLine("  - " + issue);
                    }
                }
                if (result.Warnings != null && result.Warnings.Count > 0)
                {
                    sb.AppendLine("提示：");
                    foreach (string warning in result.Warnings)
                    {
                        sb.AppendLine("  - " + warning);
                    }
                }
            }
            return sb.ToString();
        }

        private void Btn_OpenFolder_Click(object sender, RoutedEventArgs e)
        {
            OrtReportCompletionItem item = grid_results.SelectedItem as OrtReportCompletionItem;
            if (item == null || string.IsNullOrWhiteSpace(item.ReportFolder) || !System.IO.Directory.Exists(item.ReportFolder))
            {
                return;
            }
            try
            {
                Process.Start("explorer.exe", $"\"{item.ReportFolder}\"");
            }
            catch (Exception ex)
            {
                MessageBoxEx.Show("打开报告文件夹失败：" + ex.Message, "检查完成情况");
            }
        }

        private void Btn_OpenPackage_Click(object sender, RoutedEventArgs e)
        {
            OrtReportCompletionItem item = grid_results.SelectedItem as OrtReportCompletionItem;
            if (item == null || string.IsNullOrWhiteSpace(item.PackagePath)
                || !System.IO.File.Exists(item.PackagePath))
            {
                return;
            }
            try
            {
                Process.Start("explorer.exe", $"/select,\"{item.PackagePath}\"");
            }
            catch (Exception ex)
            {
                MessageBoxEx.Show("打开压缩包位置失败：" + ex.Message, "检查完成情况");
            }
        }

        private void Btn_AutoUpload_Click(object sender, RoutedEventArgs e)
        {
            OrtReportCompletionItem item = grid_results.SelectedItem as OrtReportCompletionItem;
            if (item == null)
            {
                MessageBoxEx.Show(this, "请先选中一条计划记录。", "自动上传");
                return;
            }
            if (item.PlanId <= 0)
            {
                MessageBoxEx.Show(this, "这条记录没有关联到计划，无法自动上传。", "自动上传");
                return;
            }
            if (!item.FolderExists)
            {
                MessageBoxEx.Show(this, "未找到报告文件夹，请先更新报告索引。", "自动上传");
                return;
            }
            AutoUploadItem = item;
            DialogResult = true;
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();
    }
}
