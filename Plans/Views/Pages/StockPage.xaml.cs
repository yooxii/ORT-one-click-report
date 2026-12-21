using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 成品庫存查詢（還原自 C_IVI33）：
    /// 1) 「庫存查詢（即時／月結）」= 原 MasterFM（TIVI331FM）主畫面，條件有月結年月、RFQ銷售數量相關資訊、
    ///    物料編號、廠別／倉別／庫別／物管員／倉管員／儲位（勾選清單）；月結年月空或尚未月結月份查即時 IVM51，
    ///    已月結月份查月結 IVM61；只列 BAL_QTY &gt; 0 的可用庫存。
    /// 2) 「棧板明細」= 原 TFORM1「BY機種查詢庫存」，按料號 + 入庫日期區間 + 棧板號查在庫棧板（含逾期判定）。
    /// 主查詢與選項在 BAP 庫（BMRP2）執行，棧板明細在 SAP 庫（BSFC）執行；全部唯讀。
    /// </summary>
    public partial class StockPage : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _service;
        private StockQueryOptions _options;
        private bool _optionsLoaded;
        private bool _busy;

        public StockPage()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<SapService>();
            DateTime today = DateTime.Today;
            dp_st_from.SelectedDate = new DateTime(today.Year, today.Month, 1).AddMonths(-6);
            dp_st_to.SelectedDate = today;
            Loaded += async (_, _) =>
            {
                if (!_service.IsLoggedIn)
                {
                    await Task.Run(() => _service.TryAutoLogin(out _));
                }
                UpdateLoginUi();
                if (_service.IsLoggedIn)
                {
                    await LoadOptionsAsync();
                    SetHint(string.Format(LanguageService.Get("Oqc_Msg_ReadyFormat"), _service.CurrentUser));
                }
            };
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
            btn_st_query.IsEnabled = !_busy;
            btn_st_reset.IsEnabled = !_busy;
            btn_st_query_detail.IsEnabled = !_busy;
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
                await LoadOptionsAsync();
                return true;
            }
            WindowSapLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            bool ok = dialog.ShowDialog() == true;
            UpdateLoginUi();
            if (ok)
            {
                await LoadOptionsAsync();
            }
            return ok;
        }

        private async void Btn_Login_Click(object sender, RoutedEventArgs e)
        {
            WindowSapLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            if (dialog.ShowDialog() == true)
            {
                UpdateLoginUi();
                await LoadOptionsAsync();
            }
        }

        private void Btn_Settings_Click(object sender, RoutedEventArgs e)
        {
            WindowSapSettings settings = new() { Owner = Window.GetWindow(this) };
            settings.ShowDialog();
        }

        /// <summary>登入後載入原 C_IVI33 主畫面的勾選清單（廠別/倉別/庫別/物管員/倉管員/儲位）與月結年月預設</summary>
        private async Task LoadOptionsAsync()
        {
            if (_optionsLoaded || !_service.IsLoggedIn)
            {
                return;
            }
            try
            {
                StockQueryOptions opt = await Task.Run(() => _service.LoadStockOptions());
                _options = opt;
                _optionsLoaded = true;
                ic_st_fac.ItemsSource = opt.Facilities;
                ic_st_ware.ItemsSource = opt.Warehouses;
                ic_st_inv.ItemsSource = opt.Inventories;
                ic_st_ctrl.ItemsSource = opt.Controllers;
                ic_st_keeper.ItemsSource = opt.Keepers;
                ic_st_loc.ItemsSource = opt.Locations;
                if (string.IsNullOrWhiteSpace(txt_st_ym.Text))
                {
                    txt_st_ym.Text = opt.NextCloseYm ?? "";
                }
                if (opt.Warnings.Count > 0)
                {
                    _logger.Warn("庫存選項部分載入失敗：" + string.Join("；", opt.Warnings.Distinct()));
                }
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "載入成品庫存選項失敗");
                SetHint("載入庫存選項失敗：" + ex.Message);
            }
        }

        private async void Btn_StockQuery_Click(object sender, RoutedEventArgs e)
        {
            if (!await EnsureLoginAsync())
            {
                return;
            }
            if (!_optionsLoaded)
            {
                await LoadOptionsAsync();
            }
            if (_busy)
            {
                return;
            }

            // 目前停在哪一頁：0 = 庫存總表（IVM51/IVM61）；1 = 棧板明細（SIM92/96/94）
            if (tabs.SelectedIndex == 0)
            {
                await QueryBalancesAsync();
            }
            else
            {
                await QueryPalletDetailAsync();
            }
        }

        private async Task QueryBalancesAsync()
        {
            string ym = (txt_st_ym.Text ?? "").Trim().Replace("/", "").Replace("-", "");
            string nextClose = _options?.NextCloseYm ?? "";
            string queryYm = "";
            string modeNote = "即時庫存 IVM51";
            if (ym.Length > 0)
            {
                if (ym.Length != 6 || !int.TryParse(ym, out _))
                {
                    MessageBoxEx.Show(Window.GetWindow(this), "月結年月請填 6 位 YYYYMM（例如 202612），或留空查即時庫存。",
                        "查詢", MessageBoxButton.OK, MessageBoxImage.Information);
                    txt_st_ym.Focus();
                    return;
                }
                if (nextClose.Length == 6 && string.CompareOrdinal(ym, nextClose) > 0)
                {
                    // 原程式的提示：尚未月結的月份查不到月結快照
                    MessageBoxEx.Show(Window.GetWindow(this),
                        "您輸入的庫存月結年月尚未月結…\n目前月結年月為 " + nextClose
                        + "；可留空或填 " + nextClose + " 查即時庫存，填更早的月份查月結庫存。",
                        "查詢", MessageBoxButton.OK, MessageBoxImage.Information);
                    txt_st_ym.Focus();
                    return;
                }
                if (nextClose.Length == 6 && string.CompareOrdinal(ym, nextClose) == 0)
                {
                    queryYm = "";
                    modeNote = "即時庫存 IVM51（" + ym + " 尚未月結）";
                }
                else
                {
                    queryYm = ym;
                    modeNote = "月結庫存 IVM61（" + ym + "）";
                }
            }
            else if (nextClose.Length == 6)
            {
                modeNote = "即時庫存 IVM51（月結年月 " + nextClose + " 尚未月結）";
            }

            StockQueryOptions opt = _options ?? new StockQueryOptions();
            StockBalanceFilter filter = new()
            {
                PartNo = (txt_st_part.Text ?? "").Trim().ToUpperInvariant(),
                StockYm = queryYm,
                Rfq = chk_st_rfq.IsChecked == true,
                Limit = 2000,
            };
            filter.FacCodes.AddRange(opt.Facilities.Where(x => x.IsChecked).Select(x => x.Code));
            filter.WareCodes.AddRange(opt.Warehouses.Where(x => x.IsChecked).Select(x => x.Code));
            filter.InvCodes.AddRange(opt.Inventories.Where(x => x.IsChecked).Select(x => x.Code));
            filter.Ctrls.AddRange(opt.Controllers.Where(x => x.IsChecked).Select(x => x.Code));
            filter.Keepers.AddRange(opt.Keepers.Where(x => x.IsChecked).Select(x => x.Code));
            filter.Locations.AddRange(opt.Locations.Where(x => x.IsChecked).Select(x => x.Code));

            _busy = true;
            UpdateLoginUi();
            SetHint("查詢中（" + modeNote + "）…");
            try
            {
                DataTable table = await Task.Run(() => _service.QueryStockBalances(filter));
                grid_stock_balance.ItemsSource = table.DefaultView;
                txt_st_state.Text = table.Rows.Count + " 筆";
                SetHint(table.Rows.Count == 0
                    ? "查無資料（" + modeNote + "）；如查月結庫存，請確認該月結年月已月結。"
                    : "查詢完成（" + modeNote + "），共 " + table.Rows.Count + " 筆" + (filter.Rfq ? "（含 RFQ 資訊）" : "") + "。");
            }
            catch (SapException ex)
            {
                _logger.Warn($"成品庫存主查詢失敗（{ex.Code}）：{ex.Message}");
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "成品庫存主查詢異常");
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                _busy = false;
                UpdateLoginUi();
            }
        }

        private async Task QueryPalletDetailAsync()
        {
            string part = (txt_st_detail_part.Text ?? "").Trim();
            if (string.IsNullOrEmpty(part))
            {
                MessageBoxEx.Show(Window.GetWindow(this), LanguageService.Get("ProdQuery_Msg_PartRequired"),
                    LanguageService.Get("Cap_Info"));
                txt_st_detail_part.Focus();
                return;
            }
            if (dp_st_from.SelectedDate != null && dp_st_to.SelectedDate != null && dp_st_from.SelectedDate > dp_st_to.SelectedDate)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "起始日期不能晚於結束日期。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            string from = dp_st_from.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string to = dp_st_to.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string pallet = (txt_st_pallet.Text ?? "").Trim();
            _busy = true;
            UpdateLoginUi();
            SetHint(LanguageService.Get("Oqc_Msg_Querying"));
            try
            {
                DataTable table = await Task.Run(() => _service.QueryStock(part, from, to, pallet, 500));
                grid_stock.ItemsSource = table.DefaultView;
                txt_st_detail_state.Text = string.Format(LanguageService.Get("ProdQuery_Msg_CountFormat"), table.Rows.Count);
                SetHint(table.Rows.Count == 0
                    ? LanguageService.Get("ProdQuery_Msg_StockEmpty")
                    : string.Format(LanguageService.Get("ProdQuery_Msg_StockFormat"), table.Rows.Count, part));
            }
            catch (SapException ex)
            {
                _logger.Warn($"成品库存明细查询失败（{ex.Code}）：{ex.Message}");
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "成品库存明细查询异常");
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                _busy = false;
                UpdateLoginUi();
            }
        }

        private void Btn_StockReset_Click(object sender, RoutedEventArgs e)
        {
            if (_options != null)
            {
                foreach (StockFilterOption option in _options.Facilities.Concat(_options.Warehouses)
                             .Concat(_options.Inventories).Concat(_options.Controllers)
                             .Concat(_options.Keepers).Concat(_options.Locations))
                {
                    option.IsChecked = false;
                }
            }
            txt_st_part.Text = "";
            chk_st_rfq.IsChecked = false;
            txt_st_ym.Text = _options?.NextCloseYm ?? "";
            txt_st_state.Text = "";
            grid_stock_balance.ItemsSource = null;
            SetHint("已清空條件；按「查詢」可查即時庫存（IVM51）。");
        }

        private void Grid_StockBalance_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (grid_stock_balance.SelectedItem is not DataRowView row || !row.Row.Table.Columns.Contains("PART_NO"))
            {
                return;
            }
            string part = Convert.ToString(row["PART_NO"]) ?? "";
            if (string.IsNullOrWhiteSpace(part))
            {
                return;
            }
            txt_st_detail_part.Text = part.Trim();
            tabs.SelectedIndex = 1;
            SetHint("已把機種 " + part.Trim() + " 帶到「棧板明細」；確認入庫日期區間（或填棧板號）後按查詢。");
            txt_st_detail_part.Focus();
        }

        private void SetHint(string text) => txt_hint.Text = text ?? "";
    }
}
