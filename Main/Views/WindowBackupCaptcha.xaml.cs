using ORT一键报告.Models;
using ORT一键报告.Services;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace ORT一键报告.Main.Views
{
    /// <summary>
    /// 备用验证网址的图形验证码弹窗：
    /// 展示服务端返回的验证码图片 + 输入框（站点有登录网域下拉时一并展示，默认按账号登记区域匹配，可改）；
    /// 点图片或「换一张」重新取图；验证码错误时在弹窗内换新图重试；
    /// 账号密码错误/服务异常时关闭弹窗，由登录窗口显示具体原因；验证通过则 DialogResult=true 且 Outcome 带成功结果。
    /// </summary>
    public partial class WindowBackupCaptcha : Window
    {
        private sealed class DomainItem
        {
            public string Value { get; set; }
            public string Display { get; set; }
            public override string ToString() => Display;
        }

        private readonly PortalAccountService _portal;
        private BackupLoginChallenge _challenge;
        private bool _busy;
        private bool _closed;
        private CancellationTokenSource _cts;

        /// <summary>弹窗结束后的结果：成功时是成功结果；账号密码错误/服务异常时是失败结果；用户取消时为 null</summary>
        public PortalLoginOutcome Outcome { get; private set; }

        public WindowBackupCaptcha(PortalAccountService portal, BackupLoginChallenge challenge)
        {
            InitializeComponent();
            _portal = portal ?? throw new ArgumentNullException(nameof(portal));
            _challenge = challenge ?? throw new ArgumentNullException(nameof(challenge));
            Closed += (s, e) =>
            {
                _closed = true;
                _cts?.Cancel();
            };
            Loaded += (s, e) =>
            {
                ApplyChallenge(_challenge, false);
                txt_captcha.Focus();
            };
        }

        private void ApplyChallenge(BackupLoginChallenge challenge, bool keepSelection)
        {
            _challenge = challenge;
            img_captcha.Source = LoadImage(challenge.CaptchaImage);

            string current = keepSelection ? (cb_domain.SelectedItem as DomainItem)?.Value : null;
            string defaultLabel = LanguageService.Get("WindowLogin_BackupDomainDefault");
            List<DomainItem> items = challenge.Domains
                .Select(d => new DomainItem
                {
                    Value = d.Value ?? "",
                    Display = string.IsNullOrWhiteSpace(d.Value)
                        ? (string.IsNullOrWhiteSpace(defaultLabel) ? "---" : defaultLabel)
                        : (string.IsNullOrWhiteSpace(d.Text) ? d.Value : d.Text)
                })
                .ToList();
            cb_domain.ItemsSource = items;
            row_domain.Visibility = items.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
            if (items.Count > 0)
            {
                string desired = current ?? challenge.DefaultDomain ?? "";
                int index = items.FindIndex(i => string.Equals(i.Value, desired, StringComparison.OrdinalIgnoreCase));
                cb_domain.SelectedIndex = index >= 0 ? index : 0;
            }
            else
            {
                cb_domain.SelectedIndex = -1;
            }
        }

        private static ImageSource LoadImage(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0)
            {
                return null;
            }
            using MemoryStream stream = new(bytes);
            BitmapImage image = new();
            image.BeginInit();
            image.CacheOption = BitmapCacheOption.OnLoad;
            image.StreamSource = stream;
            image.EndInit();
            image.Freeze();
            return image;
        }

        private void SetBusy(bool busy, string message)
        {
            _busy = busy;
            btn_confirm.IsEnabled = !busy;
            btn_refresh.IsEnabled = !busy;
            img_captcha.IsEnabled = !busy;
            txt_captcha.IsEnabled = !busy;
            cb_domain.IsEnabled = !busy;
            txt_busy.Text = message ?? "";
            txt_busy.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
        }

        private async void Btn_Confirm_Click(object sender, RoutedEventArgs e)
        {
            await ConfirmAsync();
        }

        private async Task ConfirmAsync()
        {
            if (_busy || _closed)
            {
                return;
            }
            string captcha = (txt_captcha.Text ?? "").Trim();
            if (captcha.Length == 0)
            {
                txt_error.Text = LanguageService.Get("WindowLogin_BackupCaptchaEmpty");
                txt_captcha.Focus();
                return;
            }
            string domain = (cb_domain.SelectedItem as DomainItem)?.Value ?? "";
            _cts?.Dispose();
            _cts = new CancellationTokenSource();
            txt_error.Text = "";
            SetBusy(true, LanguageService.Get("WindowLogin_BackupVerifying"));
            try
            {
                PortalLoginOutcome outcome = await _portal.ContinueBackupSignInAsync(_challenge.Id, captcha, domain, _cts.Token)
                    .ConfigureAwait(true);
                if (_closed)
                {
                    return;
                }
                if (outcome.Success)
                {
                    Outcome = outcome;
                    DialogResult = true;
                    return;
                }
                if (outcome.Status == PortalLoginStatus.BackupCaptchaRequired)
                {
                    if (outcome.Challenge != null)
                    {
                        ApplyChallenge(outcome.Challenge, true);
                    }
                    txt_error.Text = string.IsNullOrWhiteSpace(outcome.Message)
                        ? LanguageService.Get("WindowLogin_BackupCaptchaRetry")
                        : outcome.Message;
                    txt_captcha.Clear();
                    txt_captcha.Focus();
                    return;
                }
                // 账号密码错误、服务异常等：关闭弹窗，把结果交回登录窗口显示
                Outcome = outcome;
                DialogResult = false;
            }
            catch (Exception ex)
            {
                if (!_closed)
                {
                    txt_error.Text = "验证时出错：" + ex.Message;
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

        private async void Btn_Refresh_Click(object sender, RoutedEventArgs e)
        {
            await RefreshAsync();
        }

        private async void Img_Captcha_MouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            await RefreshAsync();
        }

        private async Task RefreshAsync()
        {
            if (_busy || _closed)
            {
                return;
            }
            _cts?.Dispose();
            _cts = new CancellationTokenSource();
            txt_error.Text = "";
            SetBusy(true, LanguageService.Get("WindowLogin_BackupRefreshing"));
            try
            {
                PortalLoginOutcome outcome = await _portal.RefreshBackupCaptchaAsync(_challenge.Id, _cts.Token)
                    .ConfigureAwait(true);
                if (_closed)
                {
                    return;
                }
                if (outcome.Status == PortalLoginStatus.BackupCaptchaRequired && outcome.Challenge != null)
                {
                    ApplyChallenge(outcome.Challenge, true);
                    txt_captcha.Clear();
                    txt_captcha.Focus();
                    if (!string.IsNullOrWhiteSpace(outcome.Message))
                    {
                        txt_error.Text = outcome.Message;
                    }
                }
                else
                {
                    txt_error.Text = string.IsNullOrWhiteSpace(outcome.Message)
                        ? LanguageService.Get("WindowLogin_BackupRefreshFailed")
                        : outcome.Message;
                }
            }
            catch (Exception ex)
            {
                if (!_closed)
                {
                    txt_error.Text = "刷新验证码失败：" + ex.Message;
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

        private void Btn_Cancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
        }
    }
}
