using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Main.Views;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// SAP和BAP 读写共用账号的管理员配置窗口。只能在以管理员身份运行（已提升权限）的进程里使用；
    /// 普通用户从「连接设置」点按钮时由系统弹出 UAC，通过后以独立进程打开本窗口。
    /// 配置保存到程序的共享数据库，所有电脑共用。
    /// </summary>
    public partial class WindowSapAdminSettings : Window
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _service;

        public WindowSapAdminSettings()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<SapService>();
            Loaded += (_, _) => LoadSettings();
        }

        private void LoadSettings()
        {
            SapAdminCredential existing = SapAdminCredentialStore.Read();
            txt_businessUser.Text = existing?.BusinessUser ?? "";
            txt_businessPassword.Password = "";
            if (!SapAdminCredentialStore.IsElevatedAdministrator())
            {
                txt_status.Text = LanguageService.Get("Sap_Admin_NoAdmin");
                txt_businessUser.IsEnabled = false;
                txt_businessPassword.IsEnabled = false;
                btn_save.IsEnabled = false;
                return;
            }
            txt_status.Text = existing == null || string.IsNullOrWhiteSpace(existing.BusinessUser)
                ? LanguageService.Get("Sap_Admin_StatusUnconfigured")
                : string.Format(LanguageService.Get("Sap_Admin_StatusConfiguredFormat"),
                    existing.BusinessUser,
                    existing.SavedAt?.ToString("yyyy-MM-dd HH:mm") ?? "-",
                    string.IsNullOrWhiteSpace(existing.SavedBy) ? "-" : existing.SavedBy);
        }

        private void Btn_Save_Click(object sender, RoutedEventArgs e)
        {
            string businessUser = (txt_businessUser.Text ?? "").Trim();
            string businessPassword = txt_businessPassword.Password ?? "";
            if (string.IsNullOrEmpty(businessUser))
            {
                MessageBoxEx.Show(this, LanguageService.Get("Sap_Admin_UserRequired"),
                    LanguageService.Get("Cap_Info"));
                txt_businessUser.Focus();
                return;
            }
            SapAdminCredential existing = SapAdminCredentialStore.Read();
            bool changedAccount = existing == null
                                  || !string.Equals(existing.BusinessUser?.Trim(), businessUser,
                                      StringComparison.OrdinalIgnoreCase);
            if (string.IsNullOrEmpty(businessPassword) && changedAccount)
            {
                MessageBoxEx.Show(this, LanguageService.Get("Sap_Admin_PasswordRequired"),
                    LanguageService.Get("Cap_Info"));
                txt_businessPassword.Focus();
                return;
            }

            btn_save.IsEnabled = false;
            txt_status.Text = LanguageService.Get("Sim44_Status_Saving");
            try
            {
                _service.SaveBusinessCredential(businessUser,
                    string.IsNullOrEmpty(businessPassword) ? null : businessPassword);
                (bool ok, string message) = _service.TestBusinessCredential();
                if (!ok)
                {
                    txt_status.Text = string.Format(LanguageService.Get("Sap_Admin_SavedNotVerifiedFormat"), message);
                    MessageBoxEx.Show(this, txt_status.Text, LanguageService.Get("Cap_Info"),
                        MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                string verified = LanguageService.Get("Sap_Admin_SavedVerifiedFormat");
                verified = string.Format(verified, message);
                ToastService.Show(verified, ToastType.Info);
                Close();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "保存管理员共用账号失败");
                txt_status.Text = ex.Message;
                MessageBoxEx.Show(this, ex.Message, LanguageService.Get("Cap_SaveFailed"));
            }
            finally
            {
                btn_save.IsEnabled = true;
            }
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();
    }
}
