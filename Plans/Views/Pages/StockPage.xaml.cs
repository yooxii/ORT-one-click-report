using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Data;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 成品庫存查詢（還原自 C_IVI33）：按料號 + 入庫日期區間 + 棧板號查在庫棧板。唯讀。
    /// </summary>
    public partial class StockPage : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _service;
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
                UpdateLoginUi();
            }
            await Task.CompletedTask;
        }

        private void Btn_Settings_Click(object sender, RoutedEventArgs e)
        {
            WindowSapSettings settings = new() { Owner = Window.GetWindow(this) };
            settings.ShowDialog();
        }

        private async void Btn_StockQuery_Click(object sender, RoutedEventArgs e)
        {
            if (!await EnsureLoginAsync())
            {
                return;
            }
            string part = txt_st_part.Text.Trim();
            if (string.IsNullOrEmpty(part))
            {
                MessageBoxEx.Show(Window.GetWindow(this), LanguageService.Get("ProdQuery_Msg_PartRequired"),
                    LanguageService.Get("Cap_Info"));
                txt_st_part.Focus();
                return;
            }
            if (dp_st_from.SelectedDate != null && dp_st_to.SelectedDate != null && dp_st_from.SelectedDate > dp_st_to.SelectedDate)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "起始日期不能晚於結束日期。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            if (_busy)
            {
                return;
            }
            string from = dp_st_from.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string to = dp_st_to.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string pallet = txt_st_pallet.Text.Trim();
            _busy = true;
            UpdateLoginUi();
            SetHint(LanguageService.Get("Oqc_Msg_Querying"));
            try
            {
                DataTable table = await Task.Run(() => _service.QueryStock(part, from, to, pallet, 500));
                grid_stock.ItemsSource = table.DefaultView;
                txt_st_state.Text = string.Format(LanguageService.Get("ProdQuery_Msg_CountFormat"), table.Rows.Count);
                SetHint(table.Rows.Count == 0
                    ? LanguageService.Get("ProdQuery_Msg_StockEmpty")
                    : string.Format(LanguageService.Get("ProdQuery_Msg_StockFormat"), table.Rows.Count, part));
            }
            catch (SapException ex)
            {
                _logger.Warn($"成品库存查询失败（{ex.Code}）：{ex.Message}");
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "成品库存查询异常");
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

        private void SetHint(string text) => txt_hint.Text = text ?? "";
    }
}
