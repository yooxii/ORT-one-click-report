using Microsoft.Win32;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// ORT 报告上传窗口（对应老程式 C_SIM529 的 Test Report 窗口）：
    /// 查 SIM621 的测试记录 → 选中一条 → 填报告名/版本/结果/上传人 → 选 zip → 上传 → 呈核。
    ///
    /// 「上传」= 把压缩包复制到报告共享目录（先写 .part 再改名）+ 写回 SIM621 的报告列；
    /// 「呈核」= 调存储过程 SEND_ORT_SIM621。成功后顺带把计划表的「上傳系統」与已完成清单一起更新。
    /// </summary>
    public partial class WindowOrtUpload : Window
    {
        /// <summary>已完成清单文件名（与检查打包工具共用一份归档）</summary>
        private const string LedgerFileName = "ORT已完成清单.json";

        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly OrtUploadService _service;
        private readonly DatabaseService _db;
        private readonly string _initialPartNo;
        private readonly string _initialZip;
        private readonly string _initialFileName;
        private readonly string _initialResult;
        private readonly string _initialEndDate;

        private List<OrtReportRecord> _records = new List<OrtReportRecord>();

        public WindowOrtUpload(OrtUploadService service, DatabaseService db,
            string initialPartNo = null, string initialZip = null, string initialFileName = null,
            string initialResult = null, string initialEndDate = null)
        {
            InitializeComponent();
            _service = service;
            _db = db;
            _initialPartNo = initialPartNo ?? "";
            _initialZip = initialZip ?? "";
            _initialFileName = initialFileName ?? "";
            _initialResult = initialResult ?? "";
            _initialEndDate = initialEndDate ?? "";

            cb_result.ItemsSource = new[] { "PASS", "FAIL" };
            cb_result.SelectedItem = "PASS";

            SapSettings settings = SapService.ReadSettings();
            txt_uploadUser.Text = settings.OrtUploadUser ?? "";
            DateTime today = DateTime.Today;
            dp_from.SelectedDate = new DateTime(today.Year, 1, 1);
            dp_to.SelectedDate = new DateTime(today.Year, 12, 31);
            txt_partNo.Text = _initialPartNo;
            txt_zip.Text = _initialZip;
            txt_fileName.Text = _initialFileName;
            if (!string.IsNullOrWhiteSpace(_initialResult)) cb_result.SelectedItem = _initialResult.Trim().ToUpperInvariant();
            dp_endDate.SelectedDate = ParseDate(_initialEndDate) ?? today;

            SetStatus(LanguageService.Get("OrtUpload_Msg_Ready"));
            Loaded += (s, e) =>
            {
                if (!string.IsNullOrWhiteSpace(_initialPartNo) || !string.IsNullOrWhiteSpace(_initialZip))
                {
                    Btn_Query_Click(null, null);
                }
            };
        }

        /* ###############################  查询  ################################ */

        private void Btn_Query_Click(object sender, RoutedEventArgs e)
        {
            if (!_service.EnsureLogin(this))
            {
                SetStatus(LanguageService.Get("OrtUpload_Msg_NeedLogin"));
                return;
            }
            try
            {
                _records = _service.Query(txt_partNo.Text.Trim(), txt_testProject.Text.Trim(),
                    txt_palletNo.Text.Trim(), txt_testUser.Text.Trim(), dp_from.SelectedDate, dp_to.SelectedDate);
                // 没上传的排前面，再按开始日期倒序（同机种同月多条时一眼能看出来）
                _records = _records
                    .OrderBy(record => record.HasReport)
                    .ThenByDescending(record => record.StartDate)
                    .ThenBy(record => record.PalletNo)
                    .ToList();
                grid_records.ItemsSource = _records;
                SetStatus(string.Format(LanguageService.Get("OrtUpload_Msg_QueryDone"), _records.Count,
                    _records.Count(record => !record.HasReport)));
                if (_records.Count > 0)
                {
                    grid_records.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "查询 ORT 测试记录失败");
                SetStatus(string.Format(LanguageService.Get("OrtUpload_Msg_QueryFailed"), ex.Message));
            }
        }

        private void Grid_Records_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (grid_records.SelectedItem is not OrtReportRecord record)
            {
                return;
            }
            // 选中后把建议值填好：报告名沿用已有/压缩包名，版本在已有基础上递增
            string fileName = !string.IsNullOrWhiteSpace(record.FileName)
                ? record.FileName
                : OrtUploadService.SuggestFileName(record, txt_zip.Text);
            txt_fileName.Text = fileName;
            txt_fileVer.Text = OrtUploadService.SuggestVersion(record);
            cb_result.SelectedItem = string.IsNullOrWhiteSpace(record.Result) ? "PASS" : record.Result;
            dp_endDate.SelectedDate = ParseDate(record.EndDate) ?? dp_endDate.SelectedDate ?? DateTime.Today;
            if (string.IsNullOrWhiteSpace(txt_uploadUser.Text))
            {
                txt_uploadUser.Text = SapService.ReadSettings().OrtUploadUser ?? "";
            }
            UpdateTargetText();
        }

        private void Grid_Records_MouseDoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            Btn_Upload_Click(null, null);
        }

        /* ###############################  上传 / 呈核  ################################ */

        private void Btn_Browse_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog
            {
                Title = LanguageService.Get("OrtUpload_PickZip"),
                Filter = "ZIP (*.zip)|*.zip|所有文件 (*.*)|*.*",
                CheckFileExists = true
            };
            if (dialog.ShowDialog(this) != true)
            {
                return;
            }
            txt_zip.Text = dialog.FileName;
            if (string.IsNullOrWhiteSpace(txt_fileName.Text)
                || grid_records.SelectedItem is OrtReportRecord record && string.IsNullOrWhiteSpace(record.FileName))
            {
                txt_fileName.Text = OrtUploadService.SuggestFileName(grid_records.SelectedItem as OrtReportRecord,
                    dialog.FileName);
            }
            UpdateTargetText();
        }

        private void Btn_Upload_Click(object sender, RoutedEventArgs e)
        {
            if (grid_records.SelectedItem is not OrtReportRecord record)
            {
                MessageBoxEx.Show(LanguageService.Get("OrtUpload_Msg_PickRecord"), LanguageService.Get("Cap_Info"));
                return;
            }
            if (!_service.EnsureLogin(this))
            {
                SetStatus(LanguageService.Get("OrtUpload_Msg_NeedLogin"));
                return;
            }

            string zip = txt_zip.Text.Trim();
            (bool ok, string message, string filePath, bool needOverwrite) = _service.Upload(
                record, zip, txt_fileName.Text.Trim(), txt_fileVer.Text.Trim(), cb_result.SelectedItem as string,
                txt_uploadUser.Text.Trim(), dp_endDate.SelectedDate?.ToString("yyyyMMdd") ?? "", false);

            if (!ok && needOverwrite
                && MessageBoxEx.Show(message, LanguageService.Get("OrtUpload_Msg_ConfirmOverwrite"),
                    MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
            {
                (ok, message, filePath, _) = _service.Upload(
                    record, zip, txt_fileName.Text.Trim(), txt_fileVer.Text.Trim(), cb_result.SelectedItem as string,
                    txt_uploadUser.Text.Trim(), dp_endDate.SelectedDate?.ToString("yyyyMMdd") ?? "", true);
            }

            if (!ok)
            {
                SetStatus(string.Format(LanguageService.Get("OrtUpload_Msg_UploadFailed"), message));
                if (needOverwrite)
                {
                    return;   // 用户在「是否覆盖」上选了否：只提示，不弹二次框
                }
                MessageBoxEx.Show(message, LanguageService.Get("Cap_Error"), MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // 本地记录同步，省得再查一次
            record.FileName = txt_fileName.Text.Trim();
            record.FileVer = txt_fileVer.Text.Trim();
            record.FilePath = filePath;
            record.UploadUser = txt_uploadUser.Text.Trim();
            record.EndDate = dp_endDate.SelectedDate?.ToString("yyyyMMdd") ?? "";
            record.Result = (cb_result.SelectedItem as string ?? "").Trim();
            grid_records.Items.Refresh();

            int plans = OrtUploadService.MarkPlanUploaded(_db, record.PalletNo, DateTime.Now);
            WriteLedger(record);

            SetStatus(string.Format(LanguageService.Get("OrtUpload_Msg_UploadOk"), filePath, plans));
            UpdateTargetText();
        }

        private void Btn_SignOff_Click(object sender, RoutedEventArgs e)
        {
            if (grid_records.SelectedItem is not OrtReportRecord record)
            {
                MessageBoxEx.Show(LanguageService.Get("OrtUpload_Msg_PickRecord"), LanguageService.Get("Cap_Info"));
                return;
            }
            (bool ok, string message) = _service.SignOff(record);
            if (!ok)
            {
                SetStatus(string.Format(LanguageService.Get("OrtUpload_Msg_SignOffFailed"), message));
                MessageBoxEx.Show(message, LanguageService.Get("Cap_Error"), MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            SetStatus(string.Format(LanguageService.Get("OrtUpload_Msg_SignOffOk"), record.PalletNo));
        }

        private void Btn_Settings_Click(object sender, RoutedEventArgs e)
        {
            WindowOrtUploadSettings settings = new() { Owner = this };
            settings.ShowDialog();
            txt_uploadUser.Text = SapService.ReadSettings().OrtUploadUser ?? txt_uploadUser.Text;
            UpdateTargetText();
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();

        /* ###############################  小工具  ################################ */

        /// <summary>把上传成功的这条记进「已完成清单」归档（失败只记日志，不影响上传结果）</summary>
        private void WriteLedger(OrtReportRecord record)
        {
            try
            {
                string ledger = Path.Combine(_db.DataDir ?? "", LedgerFileName);
                bool written = OrtReportPackageService.AppendDoneRecord(ledger, new OrtReportRow
                {
                    Model = record.PartNo,
                    Folder = record.FileName,
                    Sn = record.BarCode,
                    StartDate = record.StartDate,
                    EndDate = record.EndDate,
                    Status = OrtReportStatus.Done,
                    ReportName = record.FileName,
                    TestResult = record.Result
                }, Path.Combine(OrtUploadService.ReportShareRoot, Path.GetFileName(record.FilePath)));
                if (!written)
                {
                    _logger.Warn("写完 ORT 已完成清单失败（不影响上传结果）");
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"写完 ORT 已完成清单失败：{ex.Message}");
            }
        }

        private void UpdateTargetText()
        {
            string zipName = Path.GetFileName(txt_zip.Text.Trim());
            string target = string.IsNullOrWhiteSpace(zipName) ? "" : Path.Combine(OrtUploadService.ReportShareRoot, zipName);
            txt_target.Text = string.IsNullOrWhiteSpace(target)
                ? LanguageService.Get("OrtUpload_Msg_NoShareRoot")
                : string.Format(LanguageService.Get("OrtUpload_Msg_TargetFormat"), target);
        }

        private void SetStatus(string text) => txt_status.Text = text ?? "";

        private static DateTime? ParseDate(string text)
        {
            return OrtRecordRules.NormalizeDate(text);
        }
    }
}
