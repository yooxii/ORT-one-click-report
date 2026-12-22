using Microsoft.Extensions.DependencyInjection;
using Microsoft.Win32;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    public partial class WindowOrtAutoUpload : Window
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly DatabaseService _db;
        private readonly SapService _sap;
        private readonly OrtAutoUploadService _auto;
        private readonly OrtUploadService _upload;
        private readonly ObservableCollection<OrtAutoPlanRow> _planRows = new();
        private readonly ObservableCollection<OrtAutoReportRow> _reportRows = new();
        private List<OrtReportRow> _manifestRows = new();
        private HashSet<long> _initialPlanIds = new();
        private CancellationTokenSource _cts;
        private bool _busy;

        public WindowOrtAutoUpload(IEnumerable<OrtReportRow> initialReports = null,
            IEnumerable<long> initialPlanIds = null)
        {
            InitializeComponent();
            if (initialPlanIds != null)
            {
                _initialPlanIds = new HashSet<long>(initialPlanIds);
            }
            _db = App.ServiceProvider.GetRequiredService<DatabaseService>();
            _sap = App.ServiceProvider.GetRequiredService<SapService>();
            _auto = App.ServiceProvider.GetRequiredService<OrtAutoUploadService>();
            _upload = App.ServiceProvider.GetRequiredService<OrtUploadService>();
            grid_plans.ItemsSource = _planRows;
            grid_reports.ItemsSource = _reportRows;
            DateTime today = DateTime.Today;
            dp_planFrom.SelectedDate = new DateTime(today.Year, 1, 1);
            dp_planTo.SelectedDate = new DateTime(today.Year, 12, 31);
            if (initialReports != null)
            {
                _manifestRows = initialReports.Where(r => r != null).ToList();
                txt_manifest.Text = $"来自报告检查：{_manifestRows.Count} 行";
            }
            Loaded += async (_, _) =>
            {
                if (_manifestRows.Count > 0)
                {
                    await PreviewReportsAsync();
                }
            };
            Closed += (_, _) => _cts?.Cancel();
        }

        private async void Btn_PreviewPlans_Click(object sender, RoutedEventArgs e)
        {
            await PreviewPlansAsync();
        }

        private async Task PreviewPlansAsync()
        {
            if (_busy) return;
            if (!EnsureLogin()) return;
            SetBusy(true);
            try
            {
                string filter = txt_models.Text.Trim();
                DateTime? from = dp_planFrom.SelectedDate;
                DateTime? to = dp_planTo.SelectedDate;
                SapSettings settings = SapService.ReadSettings();
                (List<OrtAutoPlanRow> rows, string error) = await Task.Run(() =>
                {
                    var result = _auto.PreviewPlans(_auto.LoadPlans(), _auto.LoadRequisitions(), filter, from, to, settings,
                        out string err);
                    return (result, err);
                });
                if (!string.IsNullOrWhiteSpace(error))
                {
                    txt_planStatus.Text = "查询失败：" + error;
                    return;
                }
                if (_initialPlanIds.Count > 0)
                {
                    rows = rows.Where(r => _initialPlanIds.Contains(r.PlanId)).ToList();
                }
                _planRows.Clear();
                foreach (OrtAutoPlanRow row in rows) _planRows.Add(row);
                SetPlanStatus("预览完成：" + SummarizePlans(rows));
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "自动上传第一步预览失败");
                txt_planStatus.Text = "查询失败：" + ex.Message;
            }
            finally { SetBusy(false); }
        }

        private async void Btn_Insert_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;
            SapSettings settings = PromptUploadSettings(requireTestUser: true, requireUploadUser: false);
            if (settings == null) return;
            List<(int index, OrtAutoPlanRow row)> targets = new();
            for (int i = 0; i < _planRows.Count; i++)
            {
                if (_planRows[i].CanInsert) targets.Add((i, ClonePlan(_planRows[i])));
            }
            if (targets.Count == 0)
            {
                txt_planStatus.Text = "没有可新增的行";
                return;
            }
            if (!EnsureLogin()) return;
            SetBusy(true);
            _cts = new CancellationTokenSource();
            btn_stopPlans.IsEnabled = true;
            var updated = new List<(int index, OrtAutoPlanRow row)>();
            try
            {
                await Task.Run(() =>
                {
                    foreach ((int index, OrtAutoPlanRow row) in targets)
                    {
                        if (_cts.IsCancellationRequested) break;
                        updated.Add((index, _auto.ExecuteInsertPlan(row, settings)));
                    }
                });
                foreach ((int index, OrtAutoPlanRow row) in updated)
                {
                    if (index >= 0 && index < _planRows.Count) _planRows[index] = row;
                }
                List<long> ids = updated.Where(x => x.row.Status == "新增成功" || x.row.Status == "已存在")
                    .Select(x => x.row.PlanId).Distinct().ToList();
                if (ids.Count > 0) await Task.Run(() => _auto.SyncStatuses(ids));
                SetPlanStatus("执行完成：" + SummarizePlans(_planRows));
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "自动上传新增失败");
                txt_planStatus.Text = "执行失败：" + ex.Message;
            }
            finally
            {
                btn_stopPlans.IsEnabled = false;
                _cts?.Dispose();
                _cts = null;
                SetBusy(false);
            }
        }

        private async void Btn_PreviewReports_Click(object sender, RoutedEventArgs e)
        {
            await PreviewReportsAsync();
        }

        private async Task PreviewReportsAsync()
        {
            if (_busy) return;
            if (_manifestRows.Count == 0)
            {
                txt_reportStatus.Text = "请先打开报告检查/打包工具生成的上传清单";
                return;
            }
            if (!EnsureLogin()) return;
            SetBusy(true);
            try
            {
                SapSettings settings = SapService.ReadSettings();
                (List<OrtAutoReportRow> rows, string error) = await Task.Run(() =>
                {
                    var result = _auto.PreviewReports(_manifestRows, settings, out string err);
                    return (result, err);
                });
                if (!string.IsNullOrWhiteSpace(error))
                {
                    txt_reportStatus.Text = "查询失败：" + error;
                    return;
                }
                _reportRows.Clear();
                foreach (OrtAutoReportRow row in rows) _reportRows.Add(row);
                txt_reportStatus.Text = "预览完成：" + SummarizeReports(rows);
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "自动上传第二步预览失败");
                txt_reportStatus.Text = "查询失败：" + ex.Message;
            }
            finally { SetBusy(false); }
        }

        private async void Btn_LoadManifest_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog
            {
                Title = "选择报告上传清单",
                Filter = "上传清单 (*.json;*.csv;*.xlsx)|*.json;*.csv;*.xlsx|所有文件|*.*"
            };
            if (dialog.ShowDialog(this) != true) return;
            try
            {
                _manifestRows = OrtReportPackageService.LoadManifest(dialog.FileName);
                txt_manifest.Text = $"{System.IO.Path.GetFileName(dialog.FileName)}（{_manifestRows.Count} 行）";
                if (_manifestRows.Count == 0)
                {
                    _reportRows.Clear();
                    txt_reportStatus.Text = "清单里没有可读取的行";
                    return;
                }
                await PreviewReportsAsync();
            }
            catch (Exception ex)
            {
                MessageBoxEx.Show("读取上传清单失败：" + ex.Message, "自动上传报告");
            }
        }

        private async void Btn_Upload_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;
            SapSettings settings = PromptUploadSettings(requireTestUser: false, requireUploadUser: true);
            if (settings == null) return;
            List<(int index, OrtAutoReportRow row)> targets = new();
            for (int i = 0; i < _reportRows.Count; i++)
            {
                if (_reportRows[i].CanUpload) targets.Add((i, CloneReport(_reportRows[i])));
            }
            if (targets.Count == 0)
            {
                txt_reportStatus.Text = "没有可上传的行";
                return;
            }
            if (!EnsureLogin()) return;
            SetBusy(true);
            _cts = new CancellationTokenSource();
            btn_stopReports.IsEnabled = true;
            var updated = new List<(int index, OrtAutoReportRow row)>();
            try
            {
                await Task.Run(() =>
                {
                    foreach ((int index, OrtAutoReportRow row) in targets)
                    {
                        if (_cts.IsCancellationRequested) break;
                        updated.Add((index, _auto.ExecuteUploadReport(row, settings)));
                    }
                });
                foreach ((int index, OrtAutoReportRow row) in updated)
                {
                    if (index >= 0 && index < _reportRows.Count) _reportRows[index] = row;
                }
                txt_reportStatus.Text = "执行完成：" + SummarizeReports(_reportRows);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "自动上传报告失败");
                txt_reportStatus.Text = "执行失败：" + ex.Message;
            }
            finally
            {
                btn_stopReports.IsEnabled = false;
                _cts?.Dispose();
                _cts = null;
                SetBusy(false);
            }
        }

        private void Btn_Stop_Click(object sender, RoutedEventArgs e)
        {
            _cts?.Cancel();
            txt_status.Text = "已请求停止：正在结束当前行，完成后不再处理后续行";
        }

        private void Btn_Settings_Click(object sender, RoutedEventArgs e)
        {
            new WindowOrtUploadSettings { Owner = this }.ShowDialog();
        }

        /// <summary>
        /// 缺少预设测试/上传人员时直接打开「上传预设」窗口；点保存且所需项目填齐后返回最新设置，
        /// 调用方随即继续本次操作；取消或仍未填齐返回 null。
        /// </summary>
        private SapSettings PromptUploadSettings(bool requireTestUser, bool requireUploadUser)
        {
            SapSettings settings = SapService.ReadSettings();
            if (OrtUploadSettingsRules.IsComplete(settings, requireTestUser, requireUploadUser))
            {
                return settings;
            }
            string missing = OrtUploadSettingsRules.MissingUsers(settings, requireTestUser, requireUploadUser);
            MessageBoxEx.Show($"未设置{missing}，已为你打开「上传预设…」窗口；填写并保存后将继续。", "自动上传报告");
            new WindowOrtUploadSettings { Owner = this }.ShowDialog();
            settings = SapService.ReadSettings();
            if (OrtUploadSettingsRules.IsComplete(settings, requireTestUser, requireUploadUser))
            {
                return settings;
            }
            MessageBoxEx.Show($"仍未设置{missing}，本次操作没有执行。", "自动上传报告");
            return null;
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();

        private bool EnsureLogin()
        {
            if (_upload.EnsureLogin(this)) return true;
            txt_status.Text = "尚未登录 SAP和BAP";
            return false;
        }

        private void SetBusy(bool busy)
        {
            _busy = busy;
            btn_previewPlans.IsEnabled = btn_insert.IsEnabled = btn_loadManifest.IsEnabled =
                btn_previewReports.IsEnabled = btn_upload.IsEnabled = !busy;
        }

        private void SetPlanStatus(string text)
        {
            txt_planStatus.Text = text;
            txt_status.Text = text;
        }

        private static string SummarizePlans(IEnumerable<OrtAutoPlanRow> rows)
        {
            List<OrtAutoPlanRow> list = rows?.ToList() ?? new List<OrtAutoPlanRow>();
            string[] keys = { "待新增", "已存在", "新增成功", "跳过", "失败" };
            return string.Join("，", keys.Select(k => $"{k} {list.Count(r => r.Status == k)}"));
        }

        private static string SummarizeReports(IEnumerable<OrtAutoReportRow> rows)
        {
            List<OrtAutoReportRow> list = rows?.ToList() ?? new List<OrtAutoReportRow>();
            string[] keys = { "待上传", "已上传", "跳过", "失败" };
            return string.Join("，", keys.Select(k => $"{k} {list.Count(r => r.Status == k)}"));
        }

        private static OrtAutoPlanRow ClonePlan(OrtAutoPlanRow r)
        {
            return new OrtAutoPlanRow
            {
                PlanId = r.PlanId, RequisitionId = r.RequisitionId, JobNo = r.JobNo, PlanModel = r.PlanModel,
                RequisitionNo = r.RequisitionNo, WorkOrder = r.WorkOrder, Barcode = r.Barcode, Model = r.Model,
                TestProject = r.TestProject, SampleSize = r.SampleSize, Stage = r.Stage, StartDate = r.StartDate,
                TestUser = r.TestUser, Status = r.Status, Message = r.Message, ElabRowId = r.ElabRowId,
                ElabMoNo = r.ElabMoNo, ElabBarCode = r.ElabBarCode, ElabFileName = r.ElabFileName,
                ElabFilePath = r.ElabFilePath, CanInsert = r.CanInsert
            };
        }

        private static OrtAutoReportRow CloneReport(OrtAutoReportRow r)
        {
            return new OrtAutoReportRow
            {
                Source = r.Source == null ? null : new OrtReportRow
                {
                    Model = r.Source.Model, Folder = r.Source.Folder, Sn = r.Source.Sn, StartDate = r.Source.StartDate,
                    EndDate = r.Source.EndDate, Zip = r.Source.Zip, ReportName = r.Source.ReportName,
                    TestResult = r.Source.TestResult, Status = r.Source.Status, Note = r.Source.Note
                },
                Model = r.Model, Sn = r.Sn, StartDate = r.StartDate, EndDate = r.EndDate, ReportName = r.ReportName,
                Zip = r.Zip, FileVer = r.FileVer, Result = r.Result, MatchedRowId = r.MatchedRowId,
                MatchedMoNo = r.MatchedMoNo, MatchedBarCode = r.MatchedBarCode,
                MatchedFileName = r.MatchedFileName, MatchedFileVer = r.MatchedFileVer,
                MatchedFilePath = r.MatchedFilePath, Status = r.Status, Message = r.Message, CanUpload = r.CanUpload
            };
        }
    }
}
