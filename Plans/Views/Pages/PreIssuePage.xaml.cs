using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Data;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 成品領退料查詢：仿 C_IVR621_BL「成品領退料查詢作業」，資料來源是 APITECH.IVM530_MP
    /// （不是材料領退 C_IVM530_BL 的 IVM530）。老程式主畫面所有條件都在這裡，
    /// 查出的單據若 VCH_STATUS = 10（倉庫已扣賬），雙擊可打開 TFORM2「條碼」明細（IVM530_MP_MTL）。全部唯讀。
    /// </summary>
    public partial class PreIssuePage : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _service;
        private bool _busy;
        private DataTable _table;

        private const int QueryLimit = 5000;

        public PreIssuePage()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<SapService>();
            ResetCriteria();
            Loaded += async (_, _) =>
            {
                if (!_service.IsLoggedIn)
                {
                    await Task.Run(() => _service.TryAutoLogin(out _));
                }
                if (_service.IsLoggedIn && string.IsNullOrWhiteSpace(txt_p_user.Text))
                {
                    txt_p_user.Text = _service.IdentityUser ?? "";
                }
                UpdateLoginUi();
                if (_service.IsLoggedIn)
                {
                    SetHint(string.Format(LanguageService.Get("Oqc_Msg_ReadyFormat"), _service.CurrentUser));
                }
            };
        }

        /// <summary>恢復老程式主畫面的預設條件：申請日期本月首日~今天、申請人=目前工號、區間 0~Z、列印日期不限、單據=領料單、結案=全部</summary>
        private void ResetCriteria()
        {
            DateTime today = DateTime.Today;
            dp_p_from.SelectedDate = new DateTime(today.Year, today.Month, 1);
            dp_p_to.SelectedDate = today;
            txt_v_from.Text = "0";
            txt_v_to.Text = "Z";
            txt_dept_from.Text = "0";
            txt_dept_to.Text = "Z";
            txt_part_from.Text = "0";
            txt_part_to.Text = "Z";
            txt_act_vchno.Text = "";
            txt_post_batch_no.Text = "";
            txt_print_from.Text = "00000000";
            txt_print_to.Text = "99999999";
            txt_p_keeper.Text = "";
            txt_p_custodian.Text = "";
            txt_p_user.Text = _service.IsLoggedIn ? (_service.IdentityUser ?? "") : "";
            r_p_issue.IsChecked = true;
            r_p_return.IsChecked = false;
            r_p_doc_all.IsChecked = false;
            r_p_close_yes.IsChecked = false;
            r_p_close_no.IsChecked = false;
            r_p_close_all.IsChecked = true;
        }

        private void UpdateLoginUi()
        {
            bool loggedIn = _service.IsLoggedIn;
            txt_loginState.Text = loggedIn
                ? string.Format(LanguageService.Get("Sim44_Status_LoggedInFormat"), _service.CurrentUser)
                : LanguageService.Get("Sim44_Status_NotLoggedIn");
            txt_loginHint.Text = loggedIn
                ? (_service.LastLoginWarning ?? "")
                : LanguageService.Get("ProdQuery_Msg_NeedLogin");
            btn_login.Visibility = loggedIn ? Visibility.Collapsed : Visibility.Visible;
            btn_login.IsEnabled = !_busy;
            btn_p_query.IsEnabled = !_busy;
            btn_p_cancel.IsEnabled = !_busy;
        }

        private async Task<bool> EnsureLoginAsync()
        {
            if (_service.IsLoggedIn)
            {
                return true;
            }
            if (await Task.Run(() => _service.TryAutoLogin(out _)))
            {
                UpdateLoginUi();
                return true;
            }
            WindowSapLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            bool ok = dialog.ShowDialog() == true;
            UpdateLoginUi();
            return ok;
        }

        private async void Btn_Login_Click(object sender, RoutedEventArgs e)
        {
            WindowSapLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            if (dialog.ShowDialog() == true)
            {
                if (string.IsNullOrWhiteSpace(txt_p_user.Text))
                {
                    txt_p_user.Text = _service.IdentityUser ?? "";
                }
                UpdateLoginUi();
            }
            await Task.CompletedTask;
        }

        private void Btn_Settings_Click(object sender, RoutedEventArgs e)
        {
            WindowSapSettings settings = new() { Owner = Window.GetWindow(this) };
            settings.ShowDialog();
        }

        /// <summary>檢查並組出查詢條件；有格式問題時提示並返回 null</summary>
        private FinishedGoodsIssueFilter BuildFilter()
        {
            if (dp_p_from.SelectedDate != null && dp_p_to.SelectedDate != null && dp_p_from.SelectedDate > dp_p_to.SelectedDate)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "申請日期：起始日不能晚於結束日。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return null;
            }
            if (!CheckRange("申請單號", txt_v_from.Text, txt_v_to.Text)) return null;
            if (!CheckRange("部門區間", txt_dept_from.Text, txt_dept_to.Text)) return null;
            if (!CheckRange("料號", txt_part_from.Text, txt_part_to.Text)) return null;

            string printFromText = (txt_print_from.Text ?? "").Trim();
            string printToText = (txt_print_to.Text ?? "").Trim();
            if (!IsValidDateMask(printFromText) || !IsValidDateMask(printToText))
            {
                MessageBoxEx.Show(Window.GetWindow(this),
                    "列印日期請填 8 位 YYYYMMDD（可含 / 或 -），或填 00000000 / 99999999 表示不限。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return null;
            }
            string printFrom = NormalizeMaskOr(printFromText, "00000000");
            string printTo = NormalizeMaskOr(printToText, "99999999");
            if (string.CompareOrdinal(printFrom, printTo) > 0)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "列印日期：起始日不能晚於結束日（00000000 / 99999999 為不限）。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return null;
            }

            return new FinishedGoodsIssueFilter
            {
                DateFrom = FinishedGoodsIssueFilter.NormalizeDateFrom(dp_p_from.SelectedDate),
                DateTo = FinishedGoodsIssueFilter.NormalizeDateTo(dp_p_to.SelectedDate),
                Applicant = (txt_p_user.Text ?? "").Trim(),
                Keeper = (txt_p_keeper.Text ?? "").Trim(),
                VchnoFrom = RangeOr((txt_v_from.Text ?? "").Trim(), "0"),
                VchnoTo = RangeOr((txt_v_to.Text ?? "").Trim(), "Z"),
                DeptFrom = RangeOr((txt_dept_from.Text ?? "").Trim(), "0"),
                DeptTo = RangeOr((txt_dept_to.Text ?? "").Trim(), "Z"),
                PartFrom = RangeOr((txt_part_from.Text ?? "").Trim(), "0"),
                PartTo = RangeOr((txt_part_to.Text ?? "").Trim(), "Z"),
                ActVchno = (txt_act_vchno.Text ?? "").Trim(),
                PostBatchNo = (txt_post_batch_no.Text ?? "").Trim(),
                PrintDateFrom = printFrom,
                PrintDateTo = printTo,
                DocType = r_p_issue.IsChecked == true ? "I" : r_p_return.IsChecked == true ? "T" : "",
                CloseState = r_p_close_yes.IsChecked == true ? "C" : r_p_close_no.IsChecked == true ? "N" : "",
                Custodian = (txt_p_custodian.Text ?? "").Trim(),
                Limit = QueryLimit,
            };
        }

        private bool CheckRange(string label, string fromText, string toText)
        {
            string from = (fromText ?? "").Trim();
            string to = (toText ?? "").Trim();
            if (from.Length > 0 && to.Length > 0 && string.CompareOrdinal(from, to) > 0)
            {
                MessageBoxEx.Show(Window.GetWindow(this), label + "：起始值不能大於結束值。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return false;
            }
            return true;
        }

        private static string RangeOr(string value, string fallback) => string.IsNullOrWhiteSpace(value) ? fallback : value;

        private static bool IsValidDateMask(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return true;
            string digits = new string(text.ToCharArray()).Replace("/", "").Replace("-", "").Replace(".", "").Trim();
            if (digits.Length != 8) return false;
            foreach (char c in digits)
            {
                if (c < '0' || c > '9') return false;
            }
            return true;
        }

        private static string NormalizeMaskOr(string text, string fallback)
        {
            return FinishedGoodsIssueFilter.NormalizeDateMask(text, fallback);
        }

        private async void Btn_PreIssueQuery_Click(object sender, RoutedEventArgs e)
        {
            if (!await EnsureLoginAsync())
            {
                return;
            }
            FinishedGoodsIssueFilter filter = BuildFilter();
            if (filter == null || _busy)
            {
                return;
            }
            _busy = true;
            UpdateLoginUi();
            grid_preissue.IsEnabled = false;
            SetHint(LanguageService.Get("Oqc_Msg_Querying"));
            try
            {
                DataTable table = await Task.Run(() => _service.QueryFinishedGoodsIssue(filter));
                _table = table;
                grid_preissue.ItemsSource = table.DefaultView;
                if (table.Rows.Count > 0)
                {
                    grid_preissue.SelectedIndex = 0;
                }
                txt_p_state.Text = string.Format(LanguageService.Get("ProdQuery_Msg_CountFormat"), table.Rows.Count);
                if (table.Rows.Count == 0)
                {
                    SetHint("查無資料!（可放寬申請日期／單據／結案狀態等條件再查）");
                }
                else if (table.Rows.Count >= filter.Limit)
                {
                    SetHint($"查詢完成，共 {table.Rows.Count} 筆，已達上限 {filter.Limit} 筆；請縮小條件以查看完整資料。");
                }
                else
                {
                    SetHint($"查詢完成，共 {table.Rows.Count} 筆；雙擊「倉庫已扣賬」的單據可打開條碼明細。");
                }
            }
            catch (SapException ex)
            {
                _logger.Warn($"成品領退料查詢失敗（{ex.Code}）：{ex.Message}");
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "成品領退料查詢異常");
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                _busy = false;
                grid_preissue.IsEnabled = true;
                UpdateLoginUi();
            }
        }

        private void Btn_PreIssueCancel_Click(object sender, RoutedEventArgs e)
        {
            _table = null;
            grid_preissue.ItemsSource = null;
            txt_p_state.Text = "";
            ResetCriteria();
            SetHint("已取消查詢並恢復預設條件。");
        }

        private void Btn_NavFirst_Click(object sender, RoutedEventArgs e) => MoveSelection(-1, absolute: true);
        private void Btn_NavPrev_Click(object sender, RoutedEventArgs e) => MoveSelection(-1);
        private void Btn_NavNext_Click(object sender, RoutedEventArgs e) => MoveSelection(1);
        private void Btn_NavLast_Click(object sender, RoutedEventArgs e) => MoveSelection(1, absolute: true, last: true);

        private void MoveSelection(int delta, bool absolute = false, bool last = false)
        {
            int count = grid_preissue.Items.Count;
            if (count == 0)
            {
                return;
            }
            int index = grid_preissue.SelectedIndex;
            int target;
            if (absolute)
            {
                target = last ? count - 1 : 0;
            }
            else
            {
                target = index + delta;
                if (target < 0) target = 0;
                if (target >= count) target = count - 1;
            }
            grid_preissue.SelectedIndex = target;
            if (grid_preissue.Items[target] is object item)
            {
                grid_preissue.ScrollIntoView(item);
            }
        }

        private void Grid_PreIssue_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (_table == null || _table.Rows.Count == 0)
            {
                SetHint("請先查詢出資料!");
                return;
            }
            if (grid_preissue.SelectedItem is not DataRowView row)
            {
                return;
            }
            string vchno = Convert.ToString(row["VCHNO"])?.Trim() ?? "";
            string seq = Convert.ToString(row["VCH_SEQ"])?.Trim() ?? "";
            string status = row.Row.Table.Columns.Contains("VCH_STATUS")
                ? (Convert.ToString(row["VCH_STATUS"])?.Trim() ?? "")
                : "";
            if (string.IsNullOrEmpty(vchno))
            {
                return;
            }
            if (!FinishedGoodsIssueFilter.IsPosted(status))
            {
                SetHint($"單據 {vchno}（項次 {seq}）目前狀態是「{status}」，尚未扣賬；只有「倉庫已扣賬」的單據才能打開條碼明細。");
                return;
            }
            try
            {
                WindowFinishedGoodsIssueDetail detail = new(_service, vchno, seq) { Owner = Window.GetWindow(this) };
                detail.ShowDialog();
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "打開成品領退料條碼明細失敗");
                SetHint("打開條碼明細失敗：" + ex.Message);
            }
        }

        private void SetHint(string text) => txt_hint.Text = text ?? "";
    }
}
