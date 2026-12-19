using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Services;
using ORT一键报告.Services.Mes;
using System;
using System.Data;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 準備領用單查詢（IVM530_MP，還原自 C_IVR621_BL）：按單據日期區間 / 單據號區間 / 料號區間 / 制單人過濾。唯讀。
    /// </summary>
    public partial class PreIssuePage : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly MesService _service;
        private bool _busy;

        public PreIssuePage()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<MesService>();
            DateTime today = DateTime.Today;
            dp_p_from.SelectedDate = new DateTime(today.Year, today.Month, 1);
            dp_p_to.SelectedDate = today;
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
            btn_p_query.IsEnabled = !_busy;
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
            WindowMesLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            bool ok = dialog.ShowDialog() == true;
            UpdateLoginUi();
            return ok;
        }

        private async void Btn_Login_Click(object sender, RoutedEventArgs e)
        {
            WindowMesLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            if (dialog.ShowDialog() == true)
            {
                UpdateLoginUi();
            }
            await Task.CompletedTask;
        }

        private void Btn_Settings_Click(object sender, RoutedEventArgs e)
        {
            WindowMesSettings settings = new() { Owner = Window.GetWindow(this) };
            settings.ShowDialog();
        }

        private async void Btn_PreIssueQuery_Click(object sender, RoutedEventArgs e)
        {
            if (!await EnsureLoginAsync())
            {
                return;
            }
            if (dp_p_from.SelectedDate != null && dp_p_to.SelectedDate != null && dp_p_from.SelectedDate > dp_p_to.SelectedDate)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "起始日期不能晚於結束日期。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            string from = dp_p_from.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string to = dp_p_to.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string user = txt_p_user.Text.Trim();
            string v1 = txt_v_from.Text.Trim();
            string v2 = txt_v_to.Text.Trim();
            string p1 = txt_part_from.Text.Trim();
            string p2 = txt_part_to.Text.Trim();
            if (_busy)
            {
                return;
            }
            _busy = true;
            UpdateLoginUi();
            SetHint(LanguageService.Get("Oqc_Msg_Querying"));
            try
            {
                DataTable table = await Task.Run(() => _service.QueryPrepareIssue(from, to, user, v1, v2, p1, p2, 1000));
                grid_preissue.ItemsSource = table.DefaultView;
                txt_p_state.Text = string.Format(LanguageService.Get("ProdQuery_Msg_CountFormat"), table.Rows.Count);
                SetHint(table.Rows.Count == 0
                    ? LanguageService.Get("ProdQuery_Msg_PreIssueEmpty")
                    : string.Format(LanguageService.Get("ProdQuery_Msg_PreIssueFormat"), table.Rows.Count));
            }
            catch (MesException ex)
            {
                _logger.Warn($"准备领用查询失败（{ex.Code}）：{ex.Message}");
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "准备领用查询异常");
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
