using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Main.Views;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Mes;
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// SAP和BAP 连接设置：数据源别名、工令表名、桥接程序路径。
    /// 之所以有这个窗口——登录成功却报「表不存在」时，需要能改表名（例如 SIM44 改 APITECH.SIM44），
    /// 以前只能手改 local_settings.json，用户根本找不到。
    /// 设置存本机（local_settings.json 的 sim44 段），保存后重新登录生效。
    /// </summary>
    public partial class WindowMesSettings : Window
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly MesService _service;

        public WindowMesSettings()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<MesService>();
            Loaded += (_, _) => LoadSettings();
        }

        private void LoadSettings()
        {
            MesSettings settings = MesService.ReadSettings();
            txt_dataSource.Text = settings.DataSource ?? "";
            txt_table.Text = settings.Table ?? "";
            txt_bridge.Text = settings.BridgePath ?? "";
            txt_scheduleSource.Text = settings.ScheduleDataSource ?? "";
            txt_productionDivision.Text = settings.ProductionDivisionCode ?? "";
            LoadSharedStatus();
            txt_probe.Text = string.IsNullOrEmpty(_service.CurrentUser)
                ? LanguageService.Get("Sim44_Settings_ProbeHint")
                : string.Format(LanguageService.Get("Sim44_Settings_ProbeUserFormat"),
                    string.IsNullOrEmpty(_service.IdentityUser) ? _service.CurrentUser : _service.IdentityUser);
        }

        private void LoadSharedStatus()
        {
            MesAdminCredential admin = MesAdminCredentialStore.Read();
            txt_sharedStatus.Text = admin == null || string.IsNullOrWhiteSpace(admin.BusinessUser)
                ? LanguageService.Get("Mes_Admin_StatusUnconfigured")
                : string.Format(LanguageService.Get("Mes_Admin_StatusConfiguredFormat"),
                    admin.BusinessUser,
                    admin.SavedAt?.ToString("yyyy-MM-dd HH:mm") ?? "-",
                    string.IsNullOrWhiteSpace(admin.SavedBy) ? "-" : admin.SavedBy);
        }

        private void Btn_Save_Click(object sender, RoutedEventArgs e)
        {
            string dataSource = (txt_dataSource.Text ?? "").Trim();
            string table = (txt_table.Text ?? "").Trim();
            string bridge = (txt_bridge.Text ?? "").Trim();
            string scheduleSource = (txt_scheduleSource.Text ?? "").Trim();
            string productionDivision = (txt_productionDivision.Text ?? "").Trim();
            if (string.IsNullOrEmpty(dataSource))
            {
                MessageBoxEx.Show(this, LanguageService.Get("Sim44_Settings_MsgDataSourceRequired"),
                    LanguageService.Get("Cap_Info"));
                txt_dataSource.Focus();
                return;
            }
            if (string.IsNullOrEmpty(table))
            {
                MessageBoxEx.Show(this, LanguageService.Get("Sim44_Settings_MsgTableRequired"), LanguageService.Get("Cap_Info"));
                txt_table.Focus();
                return;
            }
            try
            {
                MesService.SaveSettings(s =>
                {
                    s.DataSource = dataSource;
                    s.Table = table;
                    s.BridgePath = string.IsNullOrEmpty(bridge) ? null : bridge;
                    s.ScheduleDataSource = string.IsNullOrEmpty(scheduleSource) ? null : scheduleSource;
                    s.ProductionDivisionCode = string.IsNullOrEmpty(productionDivision) ? "H" : productionDivision;
                });
                _logger.Info($"SAP和BAP 连接设置已保存：数据源={dataSource}，表名={table}"
                             + (string.IsNullOrEmpty(bridge) ? "" : "，桥接=" + bridge));
                ToastService.Show(LanguageService.Get("Sim44_Settings_Saved"), ToastType.Info);
                Close();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "保存 SAP和BAP 连接设置失败");
                MessageBoxEx.Show(this, ex.Message, LanguageService.Get("Cap_SaveFailed"));
            }
        }

        /// <summary>
        /// 打开管理员配置窗口：通过 UAC 以管理员身份启动同一支程序（--mes-admin-settings），
        /// 配置写到 ProgramData；普通用户的连接设置窗口只看状态。
        /// </summary>
        private void Btn_AdminShared_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string exe = Process.GetCurrentProcess().MainModule?.FileName;
                if (string.IsNullOrEmpty(exe) || !File.Exists(exe))
                {
                    MessageBoxEx.Show(this, LanguageService.Get("Mes_Admin_ExeNotFound"),
                        LanguageService.Get("Cap_Error"));
                    return;
                }
                ProcessStartInfo info = new()
                {
                    FileName = exe,
                    Arguments = "--mes-admin-settings",
                    UseShellExecute = true,
                    Verb = "runas",
                };
                Process process = Process.Start(info);
                process?.WaitForExit();
                LoadSharedStatus();
            }
            catch (Win32Exception ex) when (ex.NativeErrorCode == 1223)
            {
                // 用户在 UAC 提示里取消：保持原状，不需要报错
            }
            catch (Exception ex)
            {
                _logger.Warn("打开管理员共用账号配置失败：" + ex.Message);
                MessageBoxEx.Show(this, ex.Message, LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>探测：用当前登录的账号查数据字典，看看三张表在哪、能不能看见</summary>
        private void Btn_Probe_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(_service.CurrentUser))
            {
                txt_probe.Text = LanguageService.Get("Sim44_Settings_ProbeHint");
                return;
            }
            btn_probe.IsEnabled = false;
            try
            {
                System.Collections.Generic.List<string> lines = _service.Probe();
                txt_probe.Text = lines.Count == 0
                    ? LanguageService.Get("Sim44_Settings_ProbeEmpty")
                    : string.Join(Environment.NewLine, lines);
                _logger.Info("SIM44 数据字典探测：" + txt_probe.Text.Replace(Environment.NewLine, "；"));
            }
            catch (Exception ex)
            {
                txt_probe.Text = ex.Message;
                _logger.Warn("SIM44 数据字典探测失败：" + ex.Message);
            }
            finally
            {
                btn_probe.IsEnabled = true;
            }
        }

        /// <summary>
        /// 探测数据源：用本机保存的账号密码，逐个 tnsnames 别名试登录并查一次 SIM621，
        /// 看是「账号没权限」还是「连错了库」（老程式的 BDE 别名可能指向别的库）。
        /// </summary>
        private void Btn_ProbeSources_Click(object sender, RoutedEventArgs e)
        {
            btn_probeSources.IsEnabled = false;
            txt_probe.Text = LanguageService.Get("Sim44_Settings_ProbeSourcesRunning");
            try
            {
                System.Collections.Generic.List<Services.Mes.MesSourceProbe> probes =
                    _service.ProbeDataSources();
                txt_probe.Text = probes.Count == 0
                    ? LanguageService.Get("Sim44_Settings_ProbeEmpty")
                    : string.Join(Environment.NewLine, probes.Select(probe => probe.Display));
                _logger.Info("数据源探测：" + txt_probe.Text.Replace(Environment.NewLine, "；"));
            }
            catch (Exception ex)
            {
                txt_probe.Text = ex.Message;
                _logger.Warn("数据源探测失败：" + ex.Message);
            }
            finally
            {
                btn_probeSources.IsEnabled = true;
            }
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();
    }
}
