using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 计划表/领退表右键「检查完成情况」的结果窗口：显示该记录的报告文件夹、
    /// 报告检查明细与打包结果；检查通过时已生成供上传的 zip，但本窗口不写数据库、不改报告状态。
    /// </summary>
    public partial class WindowOrtReportCompletion : Window
    {
        private readonly List<OrtReportCompletionItem> _items;
        private readonly Func<IProgress<string>, CancellationToken, Task<OrtReportCompletionLoadResult>> _loader;
        private readonly Func<OrtReportCompletionItem, Task> _refreshElab;
        private readonly Dictionary<long, List<string>> _uploadLogs = new();
        private bool _busy;
        private bool _closed;
        private bool _initialLoadStarted;
        private CancellationTokenSource _loadCts;

        /// <summary>窗口打开后启动的初始检查任务；父窗口在对话框关闭后（含加载途中关闭）等待它收尾，避免后台仍在跑时又开一轮。</summary>
        public Task InitialLoadTask { get; private set; }

        /// <summary>点「自动上传」后带出的选中项；关闭本窗口后由调用方执行真正的自动补录+上传</summary>
        public OrtReportCompletionItem AutoUploadItem { get; private set; }

        /// <summary>点的是「覆盖上传」并已确认：调用方上传时允许覆盖 eLab 已有压缩包 / 共享同名 zip</summary>
        public bool OverwriteUpload { get; private set; }

        /// <summary>窗口内重新检查后出现 No Pass，已把计划报告状态改为进行中；调用方可据此刷新计划表</summary>
        public bool ReportStatusChanged { get; private set; }

        /// <summary>用户点了「自动上传 / 覆盖上传」：由调用方在计划窗口执行上传，结果再回添到本窗口底部日志</summary>
        public event Action<OrtReportCompletionItem, bool> AutoUploadRequested;

        public WindowOrtReportCompletion(string sourceLabel,
            Func<IProgress<string>, CancellationToken, Task<OrtReportCompletionLoadResult>> loader,
            Func<OrtReportCompletionItem, Task> refreshElab = null)
        {
            InitializeComponent();
            _items = new List<OrtReportCompletionItem>();
            _loader = loader;
            _refreshElab = refreshElab;
            txt_source.Text = sourceLabel ?? string.Empty;
            ContentRendered += Window_ContentRendered;
            Closed += (_, _) =>
            {
                _closed = true;
                try { _loadCts?.Cancel(); } catch { }
            };
            ShowSelected();
        }

        /// <summary>窗口先画出来，再启动后台检查；在此之前关闭窗口会取消后续结果的应用。</summary>
        private async void Window_ContentRendered(object sender, EventArgs e)
        {
            if (_initialLoadStarted)
            {
                return;
            }
            _initialLoadStarted = true;
            InitialLoadTask = LoadInitialAsync();
            await InitialLoadTask;
        }

        private async Task LoadInitialAsync()
        {
            if (_loader == null)
            {
                SetBusy(false, null);
                return;
            }
            _loadCts = new CancellationTokenSource();
            SetBusy(true, "正在检查完成情况…");
            try
            {
                var progress = new Progress<string>(message =>
                {
                    if (!_closed) txt_progress.Text = message ?? "";
                });
                OrtReportCompletionLoadResult result = await _loader(progress, _loadCts.Token);
                if (_closed || _loadCts.IsCancellationRequested || result == null)
                {
                    return;
                }
                _items.Clear();
                _items.AddRange(result.Items ?? new List<OrtReportCompletionItem>());
                ReportStatusChanged = result.ReportStatusChanged;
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
            catch (OperationCanceledException)
            {
                // 用户在加载途中关闭窗口：结果丢弃
            }
            catch (Exception ex)
            {
                Debug.WriteLine(ex);
                if (!_closed)
                {
                    SetBusy(false, null);
                    MessageBoxEx.Show(this, "检查完成情况失败：" + ex.Message, "检查完成情况");
                }
            }
            finally
            {
                if (!_closed)
                {
                    SetBusy(false, null);
                }
            }
        }

        /// <summary>加载/刷新/重新检查时显示窗口内进度条；false 时隐藏并恢复按钮可用状态。</summary>
        private void SetBusy(bool busy, string message)
        {
            _busy = busy;
            panel_progress.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            if (busy)
            {
                txt_progress.Text = message ?? "正在处理…";
                grid_results.IsEnabled = false;
                btn_refresh.IsEnabled = false;
                btn_manualPass.IsEnabled = false;
                btn_autoUpload.IsEnabled = false;
                btn_openFolder.IsEnabled = false;
                btn_openPackage.IsEnabled = false;
            }
            else
            {
                grid_results.IsEnabled = true;
                ShowSelected();
            }
        }

        private void Grid_Results_SelectionChanged(object sender, SelectionChangedEventArgs e) => ShowSelected();

        private void ShowSelected()
        {
            OrtReportCompletionItem item = grid_results.SelectedItem as OrtReportCompletionItem;
            grid_items.ItemsSource = item?.Result?.Items ?? new List<OrtReportTestItem>();
            txt_details.Text = BuildDetails(item);
            bool idle = !_busy;
            btn_openFolder.IsEnabled = idle && item != null && item.FolderExists;
            btn_openPackage.IsEnabled = idle && item != null && !string.IsNullOrWhiteSpace(item.PackagePath)
                                        && System.IO.File.Exists(item.PackagePath);
            btn_autoUpload.IsEnabled = idle && item != null && item.PlanId > 0 && item.FolderExists;
            btn_autoUpload.Content = item?.ElabPackageExists == true ? "覆盖上传" : "自动上传";
            btn_refresh.IsEnabled = idle && item != null && item.PlanId > 0;
            OrtReportCheckResult result = item?.Result;
            btn_manualPass.IsEnabled = idle && item != null && item.FolderExists && result != null
                                       && (result.ManualPass || (!result.Ok && result.Issues.Count > 0));
            btn_manualPass.Content = result?.ManualPass == true ? "取消人工判定" : "人工判定 PASS";
        }

        /// <summary>上传进行中：本窗口显示进度并禁用按钮；不影响计划表/领退表继续操作。</summary>
        public void SetUploading(bool uploading, string message = null)
        {
            if (_closed)
            {
                return;
            }
            SetBusy(uploading, message ?? "正在自动上传…");
        }

        /// <summary>把自动上传的成功/失败原因追加到本窗口底部日志；失败原因不再只在会消失的提示里。</summary>
        public void AppendUploadLog(long planId, bool ok, string message)
        {
            if (_closed)
            {
                return;
            }
            if (!_uploadLogs.TryGetValue(planId, out List<string> logs))
            {
                logs = new List<string>();
                _uploadLogs[planId] = logs;
            }
            string prefix = ok ? "自动上传完成：" : "自动上传失败：";
            logs.Add(prefix + (message ?? ""));
            txt_details.Text = BuildDetails(grid_results.SelectedItem as OrtReportCompletionItem);
            txt_details.ScrollToEnd();
        }

        private string BuildDetails(OrtReportCompletionItem item)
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
                if (item.CheckedAt.HasValue)
                {
                    sb.AppendLine("检查记录：" + (item.FromCache ? "使用上次保存的结果" : "已保存")
                                  + "（" + item.CheckedAt.Value.ToString("yyyy/M/d HH:mm")
                                  + (string.IsNullOrWhiteSpace(item.CheckedBy) ? "" : "，" + item.CheckedBy) + "）"
                                  + (item.FromCache ? "；点「刷新」可重新检查" : ""));
                }
                sb.AppendLine("检查判定：" + item.Verdict);
                sb.AppendLine("打包输出：" + (string.IsNullOrWhiteSpace(item.PackagePath)
                    ? "（未生成）"
                    : item.PackagePath));
                if (result.ManualPass)
                {
                    sb.AppendLine("人工判定：" + (string.IsNullOrWhiteSpace(result.ManualPassNote)
                        ? "人工判定 PASS"
                        : result.ManualPassNote));
                    if (result.WaivedIssues != null && result.WaivedIssues.Count > 0)
                    {
                        sb.AppendLine("已人工放行的自动检查问题：");
                        foreach (string waived in result.WaivedIssues)
                        {
                            sb.AppendLine("  - " + waived);
                        }
                    }
                }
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
            if (item.PlanId > 0 && _uploadLogs.TryGetValue(item.PlanId, out List<string> uploadLogs)
                && uploadLogs.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine("上传记录：");
                foreach (string log in uploadLogs)
                {
                    sb.AppendLine("  - " + log);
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

        /// <summary>检查明细「报告文件」列的超链接：点击用系统默认程序打开该报告文件。</summary>
        private void ReportFileLink_Click(object sender, RoutedEventArgs e)
        {
            if (sender is not Hyperlink link || link.DataContext is not OrtReportTestItem testItem)
            {
                return;
            }
            string file = (testItem.ReportFile ?? "").Trim();
            if (file.Length == 0)
            {
                return;
            }
            OrtReportCompletionItem item = grid_results.SelectedItem as OrtReportCompletionItem;
            string folder = item?.ReportFolder ?? "";
            string path = OrtReportFileLocator.Resolve(folder, file);
            if (string.IsNullOrEmpty(path))
            {
                MessageBoxEx.Show(this,
                    "没有找到报告文件：" + file + (string.IsNullOrWhiteSpace(folder) ? "" : "\n报告文件夹：" + folder),
                    "打开报告文件");
                return;
            }
            try
            {
                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBoxEx.Show(this, "打开报告文件失败：" + ex.Message, "打开报告文件");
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

        /// <summary>
        /// 刷新：重新检查并打包当前选中的报告（结果同时写入数据库），并重新查询 eLab 是否已有压缩包。
        /// </summary>
        private async void Btn_Refresh_Click(object sender, RoutedEventArgs e)
        {
            if (_busy)
            {
                return;
            }
            OrtReportCompletionItem item = grid_results.SelectedItem as OrtReportCompletionItem;
            if (item == null || item.PlanId <= 0)
            {
                MessageBoxEx.Show(this, "请先选中一条报告记录。", "刷新");
                return;
            }
            if (string.IsNullOrWhiteSpace(item.ReportFolder))
            {
                MessageBoxEx.Show(this, "这条记录没有绑定报告文件夹，请先更新报告索引。", "刷新");
                return;
            }
            int index = grid_results.SelectedIndex;
            SetBusy(true, "正在重新检查并打包当前报告…");
            btn_refresh.Content = "刷新中…";
            try
            {
                SapSettings settings = SapService.ReadSettings();
                Plan plan = new Plan
                {
                    Id = item.PlanId,
                    JobNo = item.JobNo,
                    ModelName = item.Model,
                    TestItem = item.TestProject,
                };
                ReportLink link = new ReportLink { ReportDir = item.ReportFolder };
                OrtReportCompletionItem refreshed = await Task.Run(() =>
                    OrtReportCheckService.CheckCompletion(plan, link, settings));
                if (_refreshElab != null)
                {
                    await _refreshElab(refreshed);
                }
                if (refreshed.Result != null && !refreshed.Result.Ok)
                {
                    try
                    {
                        OrtReportStatusService status =
                            App.ServiceProvider?.GetService(typeof(OrtReportStatusService)) as OrtReportStatusService;
                        if (status != null && status.MarkLocalCheckNotPass(new[] { refreshed.PlanId }) > 0)
                        {
                            ReportStatusChanged = true;
                        }
                    }
                    catch (Exception statusEx)
                    {
                        Debug.WriteLine(statusEx);
                    }
                }
                if (index >= 0 && index < _items.Count)
                {
                    _items[index] = refreshed;
                }
                grid_results.ItemsSource = null;
                grid_results.ItemsSource = _items;
                if (index >= 0 && index < _items.Count)
                {
                    grid_results.SelectedIndex = index;
                }
            }
            catch (Exception ex)
            {
                MessageBoxEx.Show(this, "刷新报告检查失败：" + ex.Message, "刷新");
            }
            finally
            {
                btn_refresh.Content = "刷新";
                SetBusy(false, null);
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
            if (item.ElabPackageExists)
            {
                string existing = string.IsNullOrWhiteSpace(item.ElabPackageName) ? "" : item.ElabPackageName;
                if (!string.IsNullOrWhiteSpace(item.ElabPackageVersion))
                {
                    existing += (existing.Length > 0 ? " / " : "") + item.ElabPackageVersion;
                }
                string ask = "eLab 系统里这条记录已有压缩包"
                    + (existing.Length > 0 ? $"（{existing}）" : "")
                    + "。\n是否覆盖上传？\n\n覆盖会替换共享目录里的压缩包并更新 eLab 的同一条记录。";
                if (MessageBoxEx.Show(this, ask, "覆盖上传", MessageBoxButton.YesNo, MessageBoxImage.Warning)
                    != MessageBoxResult.Yes)
                {
                    return;
                }
                OverwriteUpload = true;
            }
            else
            {
                OverwriteUpload = false;
            }
            AutoUploadItem = item;
            if (AutoUploadRequested != null)
            {
                // 窗口保持打开，由调用方执行上传并把结果/失败原因回添到底部日志
                AutoUploadRequested.Invoke(item, OverwriteUpload);
            }
            else
            {
                Close();
            }
        }

        /// <summary>操作人名称：优先当前程序登录人的显示名 + 账号，取不到留空。</summary>
        private static string CurrentOperator()
        {
            try
            {
                AuthService auth = App.ServiceProvider?.GetService(typeof(AuthService)) as AuthService;
                User user = auth?.CurrentUser;
                if (user == null)
                {
                    return string.Empty;
                }
                string name = (user.DisplayName ?? string.Empty).Trim();
                string account = (user.Username ?? string.Empty).Trim();
                if (name.Length > 0 && account.Length > 0)
                {
                    return name + "（" + account + "）";
                }
                return name.Length > 0 ? name : account;
            }
            catch
            {
                return string.Empty;
            }
        }

        /// <summary>
        /// 人工判定 PASS / 取消人工判定：登记（或删除）人工判定后，对同一条计划重新检查并打包。
        /// 登记后右键/窗口的自动上传都会通过报告检查；报告文件改过则原人工判定自动失效。
        /// </summary>
        private async void Btn_ManualPass_Click(object sender, RoutedEventArgs e)
        {
            OrtReportCompletionItem item = grid_results.SelectedItem as OrtReportCompletionItem;
            if (item == null || item.Result == null || item.PlanId <= 0)
            {
                return;
            }
            OrtReportCheckResult result = item.Result;
            string folder = string.IsNullOrWhiteSpace(result.Folder) ? item.ReportFolder : result.Folder;
            int index = grid_results.SelectedIndex;
            if (result.ManualPass)
            {
                if (MessageBoxEx.Show(this, "确定取消这份报告的人工判定 PASS 吗？\n取消后会恢复自动检查结果。",
                        "人工判定 PASS", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                {
                    return;
                }
                try
                {
                    OrtReportManualPassStore.Remove(folder);
                }
                catch (Exception ex)
                {
                    MessageBoxEx.Show(this, "取消人工判定失败：" + ex.Message, "人工判定 PASS");
                    return;
                }
            }
            else
            {
                string issues = result.Issues == null || result.Issues.Count == 0
                    ? "（无）"
                    : string.Join("\n", result.Issues.Select(i => "· " + i));
                string confirm = "自动检查有以下问题：\n" + issues
                    + "\n\n确认人工判断这份报告为 PASS 吗？\n判定通过后会允许打包并自动上传；若报告文件之后被修改，本次人工判定会自动失效。";
                if (MessageBoxEx.Show(this, confirm, "人工判定 PASS", MessageBoxButton.YesNo, MessageBoxImage.Warning)
                    != MessageBoxResult.Yes)
                {
                    return;
                }
                try
                {
                    OrtReportManualPassStore.MarkPassed(folder, result.Issues, CurrentOperator(), "人工判定 PASS");
                }
                catch (Exception ex)
                {
                    MessageBoxEx.Show(this, "登记人工判定失败：" + ex.Message, "人工判定 PASS");
                    return;
                }
            }

            SetBusy(true, "正在重新检查并打包当前报告…");
            try
            {
                SapSettings settings = SapService.ReadSettings();
                Plan plan = new Plan
                {
                    Id = item.PlanId,
                    JobNo = item.JobNo,
                    ModelName = item.Model,
                    TestItem = item.TestProject,
                };
                ReportLink link = new ReportLink { ReportDir = folder };
                OrtReportCompletionItem refreshed = await Task.Run(() =>
                    OrtReportCheckService.CheckCompletion(plan, link, settings));
                // 重新检查（例如取消人工判定后）又变成 No Pass：计划报告状态改回进行中
                if (!refreshed.Result.Ok)
                {
                    try
                    {
                        OrtReportStatusService status =
                            App.ServiceProvider?.GetService(typeof(OrtReportStatusService)) as OrtReportStatusService;
                        if (status != null && status.MarkLocalCheckNotPass(new[] { refreshed.PlanId }) > 0)
                        {
                            ReportStatusChanged = true;
                        }
                    }
                    catch (Exception statusEx)
                    {
                        // 状态回写失败不影响重新检查结果展示
                        System.Diagnostics.Debug.WriteLine(statusEx);
                    }
                }
                if (index >= 0 && index < _items.Count)
                {
                    refreshed.ElabPackageExists = _items[index].ElabPackageExists;
                    refreshed.ElabPackageName = _items[index].ElabPackageName;
                    refreshed.ElabPackageVersion = _items[index].ElabPackageVersion;
                }
                if (index >= 0 && index < _items.Count && grid_results.SelectedIndex == index)
                {
                    _items[index] = refreshed;
                    grid_results.ItemsSource = null;
                    grid_results.ItemsSource = _items;
                    grid_results.SelectedIndex = index;
                }
            }
            catch (Exception ex)
            {
                MessageBoxEx.Show(this, "重新检查报告失败：" + ex.Message, "人工判定 PASS");
            }
            finally
            {
                SetBusy(false, null);
            }
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();
    }
}
