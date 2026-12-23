using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 仿 C_SIM529「ORT e-Lab 管理系統」的主窗体（TMASTERFM）：
    /// 多条件查询 SIM621 → 选中看详情 → 新增 / 修改 / 删除 / 下载报告；
    /// Test Report 菜单直接打开现有的报告上传窗口。
    ///
    /// 数据访问仍走 SapService → SapBridge（个人账号验证身份 + 管理员配置的读写共用账号）。
    /// </summary>
    public partial class OrtElabPage : UserControl
    {
        private enum EditMode { None, Add, Edit }

        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _sap;
        private readonly DispatcherTimer _clock = new() { Interval = TimeSpan.FromSeconds(1) };

        /// <summary>點「結束」時通知外層（獨立視窗或統一介面外殼）</summary>
        public event EventHandler CloseRequested;

        /// <summary>內嵌在統一介面時：隱藏「結束」選單（由左側選單切換程式）</summary>
        public bool IsEmbedded
        {
            set { mi_exit.Visibility = value ? Visibility.Collapsed : Visibility.Visible; }
        }

        private EditMode _mode = EditMode.None;
        private List<OrtReportRecord> _records = new();
        private OrtReportRecord _selectedRecord;
        private string _palletNo = "";
        private string _seqNo = "";
        private string _facCode = "";
        private bool _lookupBusy;

        public OrtElabPage(SapService sap)
        {
            _sap = sap ?? throw new ArgumentNullException(nameof(sap));
            InitializeComponent();
            InitComboItems();
            _clock.Tick += Clock_Tick;
            UpdateClock();
            SetMode(EditMode.None);
            UpdateUserText();
            Loaded += (_, _) =>
            {
                _clock.Start();
                UpdateClock();
                UpdateUserText();
            };
            Unloaded += (_, _) => _clock.Stop();
        }

        private void InitComboItems()
        {
            foreach (string value in OrtRecordRules.Products)
            {
                cb_Product.Items.Add(value);
            }
            foreach (string value in OrtRecordRules.TestTypes)
            {
                cb_TestType.Items.Add(value);
            }
            foreach (string value in OrtRecordRules.Disposes)
            {
                cb_Dispose.Items.Add(value);
            }
            foreach (string value in new[] { "H", "P", "E" })
            {
                cb_Division.Items.Add(value);
            }
        }

        /* ###############################  窗口生命周期  ################################ */

        private void Clock_Tick(object sender, EventArgs e) => UpdateClock();

        private void UpdateClock()
        {
            DateTime now = DateTime.Now;
            txt_clockDate.Text = now.ToString("yyyy/MM/dd");
            txt_clockTime.Text = now.ToString("HH:mm:ss");
        }

        private void UpdateUserText()
        {
            txt_user.Text = _sap.IsLoggedIn && !string.IsNullOrWhiteSpace(_sap.IdentityUser)
                ? _sap.IdentityUser
                : "未登入";
            txt_user.ToolTip = _sap.IsLoggedIn
                ? $"個人身份：{_sap.IdentityUser}\n連線帳號：{_sap.CurrentUser}\n資料源：{_sap.CurrentSource}"
                : "尚未登入 SAP和BAP";
        }

        private bool EnsureLogin()
        {
            if (_sap.IsLoggedIn)
            {
                UpdateUserText();
                return true;
            }
            if (_sap.TryAutoLogin(out _))
            {
                UpdateUserText();
                return true;
            }
            WindowSapLogin dialog = new(_sap) { Owner = Window.GetWindow(this) };
            bool ok = dialog.ShowDialog() == true;
            UpdateUserText();
            return ok;
        }

        private void SetStatus(string text) => txt_status.Text = text ?? "";

        /* ###############################  编辑模式  ################################ */

        private void SetMode(EditMode mode)
        {
            _mode = mode;
            bool add = mode == EditMode.Add;
            bool editing = add || mode == EditMode.Edit;

            // 新增：全部字段开放；修改：只开放老程式 ModifySQL 会回写的几列。
            cb_Product.IsEnabled = add;
            cb_TestType.IsEnabled = add;
            cb_TestProject.IsEnabled = add;
            txt_PartNo.IsEnabled = add;
            txt_MoNo.IsEnabled = add;
            txt_PartVer.IsEnabled = add;
            txt_PartName.IsEnabled = add;
            cb_Division.IsEnabled = add;
            txt_CustName.IsEnabled = add;
            txt_ProdType.IsEnabled = add;

            txt_InternalSr.IsEnabled = editing;
            txt_BarCode.IsEnabled = editing;
            cb_Dispose.IsEnabled = editing;
            txt_Qty.IsEnabled = editing;
            txt_StartDate.IsEnabled = editing;
            txt_DateCode.IsEnabled = editing;
            txt_TestUser.IsEnabled = editing;

            btn_Confirm.IsEnabled = editing;
            btn_CancelEdit.IsEnabled = editing;
            txt_editMode.Text = add ? "新增中" : (mode == EditMode.Edit ? "修改中" : "");
            UpdateUserText();
        }

        private void ClearForm()
        {
            foreach (TextBox box in new[]
                     {
                         txt_BarCode, txt_InternalSr, txt_PartNo, txt_MoNo, txt_PartVer, txt_PartName,
                         txt_CustName, txt_ProdType, txt_StartDate, txt_DateCode, txt_TestUser, txt_Qty
                     })
            {
                box.Text = "";
            }
            ClearCombo(cb_Product);
            ClearCombo(cb_TestType);
            ClearCombo(cb_TestProject);
            ClearCombo(cb_Dispose);
            ClearCombo(cb_Division);
            _palletNo = "";
            _seqNo = "";
            _facCode = "";
        }

        private static void ClearCombo(ComboBox combo)
        {
            if (combo.IsEditable)
            {
                combo.Text = "";
            }
            else
            {
                combo.SelectedIndex = -1;
            }
        }

        private static void SetComboValue(ComboBox combo, string value)
        {
            string text = (value ?? "").Trim();
            if (text.Length > 0 && !combo.Items.Contains(text))
            {
                combo.Items.Add(text);
            }
            if (combo.IsEditable)
            {
                combo.Text = text;
            }
            else
            {
                combo.SelectedItem = text.Length == 0 ? null : text;
            }
        }

        private void FillForm(OrtReportRecord record)
        {
            if (record == null)
            {
                ClearForm();
                return;
            }
            txt_BarCode.Text = record.BarCode;
            txt_InternalSr.Text = record.InternalSr;
            txt_PartNo.Text = record.PartNo;
            txt_MoNo.Text = record.MoNo;
            txt_PartVer.Text = record.PartVer;
            txt_PartName.Text = record.PartName;
            txt_CustName.Text = record.CustName;
            txt_ProdType.Text = record.ProdType;
            txt_StartDate.Text = record.StartDate;
            txt_DateCode.Text = record.DateCode;
            txt_TestUser.Text = record.TestUser;
            txt_Qty.Text = record.Qty;
            SetComboValue(cb_Product, record.Product);
            SetComboValue(cb_TestType, record.TestType);
            SetComboValue(cb_TestProject, record.TestProject);
            SetComboValue(cb_Dispose, record.Dispose);
            SetComboValue(cb_Division, record.DivisionCode);
            _palletNo = record.PalletNo ?? "";
            _seqNo = record.SeqNo ?? "";
            _facCode = record.FacCode ?? "";
        }

        private void AddTestProjectSuggestions(IEnumerable<OrtReportRecord> rows)
        {
            foreach (string item in rows.Select(r => (r.TestProject ?? "").Trim())
                         .Where(s => s.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (!cb_TestProject.Items.Contains(item))
                {
                    cb_TestProject.Items.Add(item);
                }
            }
        }

        /* ###############################  查询  ################################ */

        private void Btn_Query_Click(object sender, RoutedEventArgs e)
        {
            if (_mode != EditMode.None)
            {
                SetStatus("請先按「確認」儲存或按「放棄」取消目前編輯，再重新查詢。");
                return;
            }
            DoQuery();
        }

        /// <summary>
        /// 计划表右键「查找测试记录」调用：只带机种和日期区间，其它条件全部清空，自动查询
        /// （不勾「只列已上传报告」，未上传/已上传的测试记录都会列出）。
        /// </summary>
        public void SearchModel(string model, DateTime from, DateTime to)
        {
            string partNo = (model ?? "").Trim();
            if (partNo.Length == 0)
            {
                return;
            }
            if (_mode != EditMode.None)
            {
                SetStatus("請先按「確認」儲存或按「放棄」取消目前編輯，再查詢。");
                return;
            }
            txt_qPartNo.Text = partNo;
            txt_qMoNo.Text = "";
            txt_qTestProject.Text = "";
            txt_qTestUser.Text = "";
            txt_qBarCode.Text = "";
            txt_qInternalSr.Text = "";
            dp_from.SelectedDate = from.Date;
            dp_to.SelectedDate = to.Date;
            chk_uploadedOnly.IsChecked = false;
            if (IsLoaded)
            {
                DoQuery();
            }
            else
            {
                RoutedEventHandler onLoaded = null;
                onLoaded = (_, _) =>
                {
                    Loaded -= onLoaded;
                    if (_mode == EditMode.None)
                    {
                        DoQuery();
                    }
                };
                Loaded += onLoaded;
            }
        }

        private void DoQuery()
        {
            if (!EnsureLogin())
            {
                SetStatus("尚未登入 SAP和BAP，查詢取消。");
                return;
            }
            try
            {
                string d1 = dp_from.SelectedDate?.ToString("yyyyMMdd") ?? "";
                string d2 = dp_to.SelectedDate?.ToString("yyyyMMdd") ?? "";
                List<OrtReportRecord> list = _sap.QueryElabRecords(
                    txt_qPartNo.Text.Trim(), txt_qMoNo.Text.Trim(), txt_qTestProject.Text.Trim(),
                    txt_qTestUser.Text.Trim(), txt_qBarCode.Text.Trim(), txt_qInternalSr.Text.Trim(),
                    d1, d2, chk_uploadedOnly.IsChecked == true, 1000);

                _records = list;
                AddTestProjectSuggestions(list);
                _selectedRecord = null;
                grid_records.ItemsSource = list;
                if (list.Count > 0)
                {
                    grid_records.SelectedIndex = 0;
                }
                else
                {
                    ClearForm();
                }
                SetStatus($"查詢完成，共 {list.Count} 筆"
                          + (chk_uploadedOnly.IsChecked == true ? "（只列已上傳報告）" : "") + "。");
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "ORT e-Lab 主窗口查询失败");
                SetStatus("查詢失敗：" + ex.Message);
                _ = MessageBoxEx.Show(Window.GetWindow(this), "查詢 SIM621 失敗：\n" + ex.Message,
                    "錯誤", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void Grid_Records_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_mode != EditMode.None)
            {
                return;
            }
            if (grid_records.SelectedItem is OrtReportRecord record)
            {
                _selectedRecord = record;
                FillForm(record);
            }
        }

        private void Grid_Records_MouseDoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (_mode == EditMode.None && _selectedRecord != null)
            {
                Menu_Modify_Click(sender, e);
            }
        }

        /* ###############################  新增 / 修改 / 删除  ################################ */

        private void Menu_Add_Click(object sender, RoutedEventArgs e)
        {
            if (_mode != EditMode.None)
            {
                SetStatus("請先按「確認」儲存或按「放棄」取消目前編輯。");
                return;
            }
            if (!EnsureLogin())
            {
                SetStatus("尚未登入 SAP和BAP，無法新增。");
                return;
            }

            _selectedRecord = null;
            grid_records.SelectedItem = null;
            ClearForm();
            SetMode(EditMode.Add);

            SapSettings settings = SapService.ReadSettings();
            SetComboValue(cb_Product, "MP");
            SetComboValue(cb_TestType, string.IsNullOrWhiteSpace(settings.OrtTestType)
                ? "Reliability" : settings.OrtTestType);
            SetComboValue(cb_Dispose, OrtRecordRules.DisposeReturn);
            SetComboValue(cb_Division, string.IsNullOrWhiteSpace(settings.OrtDivisionCode)
                ? "H" : settings.OrtDivisionCode);
            DateTime today = DateTime.Today;
            txt_StartDate.Text = today.ToString("yyyyMMdd");
            txt_DateCode.Text = OrtRecordRules.WeekCodeOf(today);
            SetStatus("新增模式：輸入外控或內控條碼後會自動帶出資料，填好後按「確認」。");
            txt_BarCode.Focus();
        }

        private void Menu_Modify_Click(object sender, RoutedEventArgs e)
        {
            if (_mode != EditMode.None)
            {
                SetStatus("請先按「確認」儲存或按「放棄」取消目前編輯。");
                return;
            }
            if (_selectedRecord == null || string.IsNullOrWhiteSpace(_selectedRecord.RowId))
            {
                SetStatus("請先查詢並選取一筆記錄。");
                return;
            }
            if (!EnsureLogin())
            {
                SetStatus("尚未登入 SAP和BAP，無法修改。");
                return;
            }
            FillForm(_selectedRecord);
            SetMode(EditMode.Edit);
            SetStatus("修改模式：可改內控、外控、處置、數量、開始時間、周期、測試人員；改完按「確認」。");
            txt_InternalSr.Focus();
            txt_InternalSr.SelectAll();
        }

        private void Menu_Delete_Click(object sender, RoutedEventArgs e)
        {
            if (_mode != EditMode.None)
            {
                SetStatus("請先按「確認」儲存或按「放棄」取消目前編輯。");
                return;
            }
            if (_selectedRecord == null || string.IsNullOrWhiteSpace(_selectedRecord.RowId))
            {
                SetStatus("請先查詢並選取一筆記錄。");
                return;
            }
            if (!EnsureLogin())
            {
                SetStatus("尚未登入 SAP和BAP，無法刪除。");
                return;
            }
            string message = "確定要刪除這筆 SIM621 記錄嗎？此動作無法復原。\n\n"
                             + $"機種：{_selectedRecord.PartNo}\n工令：{_selectedRecord.MoNo}\n"
                             + $"外控：{_selectedRecord.BarCode}\n棧板：{_selectedRecord.PalletNo}\n"
                             + $"開始日期：{_selectedRecord.StartDate}";
            if (MessageBoxEx.Show(Window.GetWindow(this), message, "刪除記錄", MessageBoxButton.YesNo, MessageBoxImage.Warning)
                != MessageBoxResult.Yes)
            {
                return;
            }
            try
            {
                _ = _sap.DeleteElabRecord(_selectedRecord.RowId);
                SetMode(EditMode.None);
                _selectedRecord = null;
                ClearForm();
                DoQuery();
                SetStatus("刪除成功。");
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "ORT e-Lab 删除记录失败");
                SetStatus("刪除失敗：" + ex.Message);
                _ = MessageBoxEx.Show(Window.GetWindow(this), "刪除失敗：\n" + ex.Message,
                    "錯誤", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void Btn_Confirm_Click(object sender, RoutedEventArgs e)
        {
            if (_mode == EditMode.Add)
            {
                SaveNew();
            }
            else if (_mode == EditMode.Edit)
            {
                SaveEdit();
            }
        }

        private void Btn_CancelEdit_Click(object sender, RoutedEventArgs e)
        {
            if (_mode == EditMode.None)
            {
                return;
            }
            OrtReportRecord record = grid_records.SelectedItem as OrtReportRecord;
            SetMode(EditMode.None);
            if (record != null)
            {
                _selectedRecord = record;
                FillForm(record);
            }
            else
            {
                _selectedRecord = null;
                ClearForm();
            }
            SetStatus("已放棄編輯。");
        }

        private bool TryNormalizeStartDate(out DateTime start)
        {
            DateTime? parsed = OrtRecordRules.NormalizeDate(txt_StartDate.Text);
            if (parsed == null)
            {
                start = default;
                _ = MessageBoxEx.Show(Window.GetWindow(this), "開始時間格式不正確，請填 yyyyMMdd（例如 20261218）。",
                    "檢查欄位", MessageBoxButton.OK, MessageBoxImage.Warning);
                txt_StartDate.Focus();
                return false;
            }
            start = parsed.Value;
            txt_StartDate.Text = start.ToString("yyyyMMdd");
            if (string.IsNullOrWhiteSpace(txt_DateCode.Text))
            {
                txt_DateCode.Text = OrtRecordRules.WeekCodeOf(start);
            }
            return true;
        }

        private void SaveNew()
        {
            if (!EnsureLogin())
            {
                SetStatus("尚未登入 SAP和BAP，無法新增。");
                return;
            }
            if (!TryNormalizeStartDate(out DateTime start))
            {
                return;
            }
            string dateCode = txt_DateCode.Text.Trim();
            if (dateCode.Length == 0)
            {
                dateCode = OrtRecordRules.WeekCodeOf(start);
                txt_DateCode.Text = dateCode;
            }
            OrtRecordRequest request = BuildRequest(start, dateCode);
            string missing = OrtRecordRules.ValidateForRegister(request);
            if (!string.IsNullOrWhiteSpace(missing))
            {
                _ = MessageBoxEx.Show(Window.GetWindow(this), missing, "檢查欄位", MessageBoxButton.OK, MessageBoxImage.Warning);
                SetStatus(missing);
                return;
            }
            try
            {
                int affected = _sap.InsertOrtRecord(request, out int seqNo);
                if (affected <= 0)
                {
                    _ = MessageBoxEx.Show(Window.GetWindow(this), "SAP和BAP 沒有寫入任何資料，請核對欄位後再試。",
                        "新增失敗", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                if (seqNo > 0)
                {
                    request.SeqNo = seqNo.ToString();
                }
                SetMode(EditMode.None);
                _selectedRecord = null;
                DoQuery();
                SetStatus($"新增成功（序號 {request.SeqNo}）。");
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "ORT e-Lab 新增记录失败");
                SetStatus("新增失敗：" + ex.Message);
                _ = MessageBoxEx.Show(Window.GetWindow(this), "新增失敗：\n" + ex.Message,
                    "錯誤", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void SaveEdit()
        {
            if (_selectedRecord == null || string.IsNullOrWhiteSpace(_selectedRecord.RowId))
            {
                SetStatus("沒有可修改的記錄，請重新查詢。");
                return;
            }
            if (!EnsureLogin())
            {
                SetStatus("尚未登入 SAP和BAP，無法修改。");
                return;
            }
            if (!TryNormalizeStartDate(out DateTime start))
            {
                return;
            }
            string dateCode = txt_DateCode.Text.Trim();
            if (dateCode.Length == 0)
            {
                dateCode = OrtRecordRules.WeekCodeOf(start);
                txt_DateCode.Text = dateCode;
            }
            try
            {
                int affected = _sap.UpdateElabRecord(
                    _selectedRecord.RowId, txt_InternalSr.Text.Trim(), txt_BarCode.Text.Trim(),
                    _sap.IdentityUser, cb_Dispose.Text.Trim(), txt_Qty.Text.Trim(),
                    start.ToString("yyyyMMdd"), dateCode, txt_TestUser.Text.Trim());
                if (affected <= 0)
                {
                    _ = MessageBoxEx.Show(Window.GetWindow(this), "SAP和BAP 沒有更新任何資料（ROWID 可能已變化，請重新查詢）。",
                        "修改失敗", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                SetMode(EditMode.None);
                _selectedRecord = null;
                DoQuery();
                SetStatus("修改成功。");
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "ORT e-Lab 修改记录失败");
                SetStatus("修改失敗：" + ex.Message);
                _ = MessageBoxEx.Show(Window.GetWindow(this), "修改失敗：\n" + ex.Message,
                    "錯誤", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private OrtRecordRequest BuildRequest(DateTime start, string dateCode)
        {
            return new OrtRecordRequest
            {
                PartNo = txt_PartNo.Text.Trim(),
                MoNo = txt_MoNo.Text.Trim(),
                SeqNo = _seqNo,
                InternalSr = txt_InternalSr.Text.Trim(),
                BarCode = txt_BarCode.Text.Trim(),
                FacCode = _facCode,
                PalletNo = _palletNo,
                DivisionCode = cb_Division.Text.Trim(),
                PartVer = txt_PartVer.Text.Trim(),
                UpdUser = _sap.IdentityUser,
                Product = cb_Product.Text.Trim(),
                TestType = cb_TestType.Text.Trim(),
                TestProject = cb_TestProject.Text.Trim(),
                Dispose = cb_Dispose.Text.Trim(),
                Qty = txt_Qty.Text.Trim(),
                Status = "",
                StartDate = start.ToString("yyyyMMdd"),
                DateCode = dateCode,
                TestUser = txt_TestUser.Text.Trim(),
                PartName = txt_PartName.Text.Trim(),
                CustName = txt_CustName.Text.Trim(),
                ProdType = txt_ProdType.Text.Trim()
            };
        }

        /* ###############################  条码 / 机种 / 日期带出  ################################ */

        private void Txt_BarCode_LostFocus(object sender, RoutedEventArgs e) => LookupFromFields();

        private void Txt_InternalSr_LostFocus(object sender, RoutedEventArgs e) => LookupFromFields();

        private void Txt_PartNo_LostFocus(object sender, RoutedEventArgs e) => LookupFromFields();

        private void Txt_StartDate_LostFocus(object sender, RoutedEventArgs e)
        {
            if (_mode == EditMode.None)
            {
                return;
            }
            DateTime? parsed = OrtRecordRules.NormalizeDate(txt_StartDate.Text);
            if (parsed == null)
            {
                if (!string.IsNullOrWhiteSpace(txt_StartDate.Text))
                {
                    SetStatus("開始時間格式應為 yyyyMMdd。");
                }
                return;
            }
            txt_StartDate.Text = parsed.Value.ToString("yyyyMMdd");
            txt_DateCode.Text = OrtRecordRules.WeekCodeOf(parsed.Value);
        }

        private void LookupFromFields()
        {
            if (_mode != EditMode.Add || _lookupBusy)
            {
                return;
            }
            string barcode = txt_BarCode.Text.Trim();
            string internalSr = txt_InternalSr.Text.Trim();
            string partNo = txt_PartNo.Text.Trim();
            if (barcode.Length == 0 && internalSr.Length == 0 && partNo.Length == 0)
            {
                return;
            }
            _lookupBusy = true;
            try
            {
                if (!EnsureLogin())
                {
                    return;
                }
                OrtLookupResult lookup = _sap.LookupOrt(barcode, partNo, txt_TestUser.Text.Trim(), internalSr);
                ApplyLookup(lookup);
                if (lookup.Warnings.Count > 0)
                {
                    SetStatus("帶出完成，但部分欄位未取到：" + string.Join("；", lookup.Warnings));
                }
                else
                {
                    SetStatus("已從 SAP和BAP 帶出資料。");
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"ORT e-Lab 联动带出失败：{ex.Message}");
                SetStatus("帶出失敗：" + ex.Message);
            }
            finally
            {
                _lookupBusy = false;
            }
        }

        private void ApplyLookup(OrtLookupResult lookup)
        {
            if (lookup == null)
            {
                return;
            }
            _palletNo = lookup.PalletNo ?? "";
            if (lookup.SeqNo > 0)
            {
                _seqNo = lookup.SeqNo.ToString();
            }
            if (!string.IsNullOrWhiteSpace(lookup.InternalSr))
            {
                txt_InternalSr.Text = lookup.InternalSr;
            }
            if (!string.IsNullOrWhiteSpace(lookup.PartNo))
            {
                txt_PartNo.Text = lookup.PartNo;
            }
            if (!string.IsNullOrWhiteSpace(lookup.MoNo))
            {
                txt_MoNo.Text = lookup.MoNo;
            }
            if (!string.IsNullOrWhiteSpace(lookup.PartVer))
            {
                txt_PartVer.Text = lookup.PartVer;
            }
            if (!string.IsNullOrWhiteSpace(lookup.PartName))
            {
                txt_PartName.Text = lookup.PartName;
            }
            if (!string.IsNullOrWhiteSpace(lookup.CustName))
            {
                txt_CustName.Text = lookup.CustName;
            }
            if (!string.IsNullOrWhiteSpace(lookup.ProdType))
            {
                txt_ProdType.Text = lookup.ProdType;
            }
        }

        /* ###############################  报告上传 / 下载  ################################ */

        private void Menu_TestReport_Click(object sender, RoutedEventArgs e)
        {
            if (_mode != EditMode.None)
            {
                SetStatus("請先按「確認」儲存或按「放棄」取消目前編輯，再開啟 Test Report。");
                return;
            }
            try
            {
                OrtUploadService upload = App.ServiceProvider.GetRequiredService<OrtUploadService>();
                DatabaseService db = App.ServiceProvider.GetRequiredService<DatabaseService>();
                string initialPartNo = txt_qPartNo.Text.Trim();
                WindowOrtUpload window = new(upload, db, initialPartNo) { Owner = Window.GetWindow(this) };
                _ = window.ShowDialog();
                UpdateUserText();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "打开 Test Report 窗口失败");
                _ = MessageBoxEx.Show(Window.GetWindow(this), "開啟 Test Report 失敗：\n" + ex.Message,
                    "錯誤", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void Menu_Download_Click(object sender, RoutedEventArgs e)
        {
            DownloadSelectedReport();
        }

        private void Menu_AutoUpload_Click(object sender, RoutedEventArgs e)
        {
            if (_mode != EditMode.None)
            {
                SetStatus("請先按「確認」儲存或按「放棄」取消目前編輯，再自動上傳。");
                return;
            }
            WindowOrtAutoUpload window = new() { Owner = Window.GetWindow(this) };
            _ = window.ShowDialog();
        }

        private void Menu_UploadSettings_Click(object sender, RoutedEventArgs e)
        {
            WindowOrtUploadSettings window = new() { Owner = Window.GetWindow(this) };
            _ = window.ShowDialog();
        }

        private void Menu_ReportQueryDownload_Click(object sender, RoutedEventArgs e)
        {
            if (_mode != EditMode.None)
            {
                SetStatus("請先按「確認」儲存或按「放棄」取消目前編輯。");
                return;
            }
            if (_records.Count == 0)
            {
                DoQuery();
            }
            OrtReportRecord report = (_selectedRecord != null && _selectedRecord.HasReport)
                ? _selectedRecord
                : _records.FirstOrDefault(r => r.HasReport);
            if (report == null)
            {
                SetStatus("目前查詢結果沒有已上傳報告的記錄。");
                _ = MessageBoxEx.Show(Window.GetWindow(this), "目前查詢結果沒有可下載的報告。", "找不到報告",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            _selectedRecord = report;
            grid_records.SelectedItem = report;
            DownloadSelectedReport();
        }

        private void DownloadSelectedReport()
        {
            if (_selectedRecord == null || string.IsNullOrWhiteSpace(_selectedRecord.FilePath))
            {
                SetStatus("請先選取一筆有上傳報告的記錄。");
                _ = MessageBoxEx.Show(Window.GetWindow(this), "請先查詢並選取一筆有報告檔案（FILE_PATH）的記錄。",
                    "找不到報告", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            try
            {
                string source = _selectedRecord.FilePath.Trim();
                if (!Path.IsPathRooted(source))
                {
                    source = Path.Combine(OrtUploadService.ReportShareRoot, source);
                }
                if (!File.Exists(source))
                {
                    SetStatus("找不到該附件：" + source);
                    _ = MessageBoxEx.Show(Window.GetWindow(this), "找不到該附件，請確認檔案是否存在：\n" + source,
                        "找不到報告", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }
                string folder = Directory.Exists("E:\\")
                    ? @"E:\ORT"
                    : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "ORT下載");
                _ = Directory.CreateDirectory(folder);
                string target = Path.Combine(folder, Path.GetFileName(source));
                File.Copy(source, target, true);
                SetStatus("下載完成：" + target);
                _logger.Info($"ORT 报告下载：{source} → {target}");
                _ = Process.Start(new ProcessStartInfo("explorer.exe", "/select,\"" + target + "\"")
                {
                    UseShellExecute = true
                });
                _ = MessageBoxEx.Show(Window.GetWindow(this), "下載完成：\n" + target, "下載",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "ORT 报告下载失败");
                SetStatus("下載失敗：" + ex.Message);
                _ = MessageBoxEx.Show(Window.GetWindow(this), "下載失敗：\n" + ex.Message,
                    "錯誤", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void Menu_Close_Click(object sender, RoutedEventArgs e)
        {
            if (_mode != EditMode.None &&
                MessageBoxEx.Show(Window.GetWindow(this), "目前還在編輯中，確定要關閉嗎？", "關閉視窗",
                    MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            {
                return;
            }
            CloseRequested?.Invoke(this, EventArgs.Empty);
        }
    }
}
