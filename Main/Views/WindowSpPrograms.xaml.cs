using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Plans.Views;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace ORT一键报告.Main.Views
{
    /// <summary>
    /// SAP和BAP程序：統一介面。左側是樹狀程式選單（SAP 環境 / BAP 環境 兩個分組，
    /// 分組下的程式由 <see cref="SpProgramCatalog"/> 自動生成），右側直接顯示選中程式的介面（內嵌 UserControl 頁面）。
    /// 以後屬於 SAP / BAP 的程式只要在清單裡登記，就會自動出現在樹上。
    /// 視窗是**非模態**的：主視窗隨時可以點回來；已經開著的統一介面再點一次會聚焦，並可指定要選中的程式。
    /// 外部程式（還沒接進來的舊 exe）在右側顯示說明與「打開」按鈕，啟動後不關閉本視窗。
    /// </summary>
    public partial class WindowSpPrograms : Window
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();

        /// <summary>單例：主視窗反覆點「SAP和BAP程序」不會開出一堆視窗</summary>
        private static WindowSpPrograms _instance;

        /// <summary>已啟動的外部程式（條目 id → 進程）</summary>
        private static readonly Dictionary<string, Process> Running = new(StringComparer.OrdinalIgnoreCase);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private const int SwRestore = 9;

        /// <summary>樹上一個程式節點</summary>
        private sealed class ProgramRow
        {
            public SpProgramInfo Info { get; set; }
            public string Name { get; set; }
            public string Description { get; set; }
            public string Path { get; set; }
            public bool IsRunning { get; set; }
        }

        /// <summary>樹上一個環境分組節點（SAP / BAP）</summary>
        private sealed class ZoneRow
        {
            public SpProgramZone Zone { get; set; }
            public string Title { get; set; }
            public string Description { get; set; }
        }

        private readonly List<ProgramRow> _rows = [];

        /// <summary>已建立的內嵌頁面（條目 id → 頁面），切來切去保留查詢狀態</summary>
        private readonly Dictionary<string, UserControl> _pages = new(StringComparer.OrdinalIgnoreCase);

        private string _pendingSelectId;
        private (string Model, DateTime From, DateTime To)? _pendingElabSearch;
        private readonly DispatcherTimer _loginTimer = new() { Interval = TimeSpan.FromSeconds(1) };

        public WindowSpPrograms()
        {
            InitializeComponent();
            _loginTimer.Tick += (_, _) => UpdateLoginState();
            Loaded += (_, _) =>
            {
                if (tree_programs.Items.Count == 0)
                {
                    BuildTree();
                }
                UpdateLoginState();
                _loginTimer.Start();
                if (!string.IsNullOrEmpty(_pendingSelectId))
                {
                    string id = _pendingSelectId;
                    _pendingSelectId = null;
                    SelectProgram(id);
                }
                ApplyPendingElabSearch();
            };
            Activated += (_, _) => UpdateLoginState();
            Closed += (_, _) =>
            {
                _loginTimer.Stop();
                if (ReferenceEquals(_instance, this))
                {
                    _instance = null;
                }
            };
        }

        /// <summary>
        /// 打開（或聚焦）唯一的 SAP和BAP程序 統一介面：独立非模态窗口，不归主視窗/計劃表所有，
        /// 不阻塞主視窗且可與其它視窗同時操作；可同時指定要選中的程式 id。
        /// </summary>
        public static void ShowSingle(Window owner, string programId = null)
        {
            if (_instance != null)
            {
                if (_instance.WindowState == WindowState.Minimized)
                {
                    _instance.WindowState = WindowState.Normal;
                }
                _instance.Activate();
                SetForegroundWindow(new System.Windows.Interop.WindowInteropHelper(_instance).Handle);
            }
            else
            {
                // 不设置 Owner：成为独立顶层窗口，主窗口/计划表仍可操作，也不随它们关闭而被动关闭。
                _instance = new WindowSpPrograms();
                _instance.Show();
            }
            if (!string.IsNullOrWhiteSpace(programId))
            {
                _instance.SelectProgram(programId);
            }
        }

        /// <summary>
        /// 计划表右键「查找测试记录」：打开（或聚焦）SAP和BAP程序窗口并切到 ORT e-Lab，
        /// 用指定机种和近一年日期区间自动查询。若窗口还没建好，先记下请求，等 e-Lab 页面加载后再查。
        /// </summary>
        public static void ShowOrtElabSearch(Window owner, string model, DateTime from, DateTime to)
        {
            ShowSingle(owner, SpProgramCatalog.OrtElabId);
            if (_instance == null)
            {
                return;
            }
            _instance._pendingElabSearch = (model, from, to);
            _instance.ApplyPendingElabSearch();
        }

        private void ApplyPendingElabSearch()
        {
            if (!_pendingElabSearch.HasValue || tree_programs.Items.Count == 0)
            {
                return;
            }
            if (GetOrCreatePage(SpProgramCatalog.OrtElabId) is OrtElabPage page)
            {
                (string Model, DateTime From, DateTime To) request = _pendingElabSearch.Value;
                _pendingElabSearch = null;
                page.SearchModel(request.Model, request.From, request.To);
            }
        }

        /// <summary>在左樹選中指定 id 的程式（找不到就先記著，等樹建好再選）</summary>
        public void SelectProgram(string id)
        {
            if (tree_programs.Items.Count == 0)
            {
                _pendingSelectId = id;
                return;
            }
            foreach (object group in tree_programs.Items)
            {
                if (group is not TreeViewItem zoneItem)
                {
                    continue;
                }
                foreach (object child in zoneItem.Items)
                {
                    if (child is TreeViewItem item && item.Tag is ProgramRow row
                        && string.Equals(row.Info.Id, id, StringComparison.OrdinalIgnoreCase))
                    {
                        zoneItem.IsExpanded = true;
                        item.IsSelected = true;
                        item.BringIntoView();
                        return;
                    }
                }
            }
        }

        /* ###############################  左樹建構  ################################ */

        private void BuildTree()
        {
            tree_programs.Items.Clear();
            _rows.Clear();
            foreach (SpProgramZone zone in new[] { SpProgramZone.Sap, SpProgramZone.Bap })
            {
                bool isSap = zone == SpProgramZone.Sap;
                ZoneRow zoneRow = new()
                {
                    Zone = zone,
                    Title = LanguageService.Get(isSap ? "SpPrograms_Group_Sap" : "SpPrograms_Group_Bap"),
                    Description = LanguageService.Get(isSap ? "SpPrograms_Group_SapDesc" : "SpPrograms_Group_BapDesc"),
                };
                TreeViewItem zoneItem = new()
                {
                    Header = zoneRow.Title,
                    Tag = zoneRow,
                    IsExpanded = true,
                    FontWeight = FontWeights.SemiBold,
                };
                foreach (SpProgramInfo info in SpProgramCatalog.All)
                {
                    if (info.Zone != zone)
                    {
                        continue;
                    }
                    ProgramRow row = new()
                    {
                        Info = info,
                        Name = LanguageService.Get(info.NameKey),
                        Description = LanguageService.Get(info.DescriptionKey),
                        Path = ResolvePath(info),
                        IsRunning = info.Kind == SpProgramKind.External && IsRunning(info.Id),
                    };
                    _rows.Add(row);
                    TreeViewItem item = new()
                    {
                        Header = new TextBlock
                        {
                            Text = row.Name,
                            TextWrapping = TextWrapping.Wrap,
                        },
                        Tag = row,
                        ToolTip = row.Description,
                    };
                    zoneItem.Items.Add(item);
                }
                tree_programs.Items.Add(zoneItem);
            }
            // 預設選中第一個程式，右側直接打開它
            if (_rows.Count > 0)
            {
                SelectProgram(_rows[0].Info.Id);
            }
        }

        /// <summary>外部程式的進程如果已經退出，把記錄清掉</summary>
        private static bool IsRunning(string id)
        {
            if (!Running.TryGetValue(id, out Process process))
            {
                return false;
            }
            try
            {
                if (!process.HasExited)
                {
                    return true;
                }
            }
            catch
            {
                // 進程對象失效，按已退出處理
            }
            Running.Remove(id);
            return false;
        }

        /// <summary>取實際路徑：本機設置裡的覆蓋優先，否則用默認值</summary>
        private static string ResolvePath(SpProgramInfo info)
        {
            try
            {
                Dictionary<string, string> overrides = LocalSettingsStore.Read()?.SpPrograms;
                if (overrides != null && overrides.TryGetValue(info.Id, out string custom)
                    && !string.IsNullOrWhiteSpace(custom))
                {
                    return custom.Trim();
                }
            }
            catch
            {
                // 設置讀不到就用默認路徑
            }
            return info.DefaultPath ?? "";
        }

        /* ###############################  左樹選中 → 右側切換  ################################ */

        private void Tree_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
        {
            if (e.NewValue is not TreeViewItem item)
            {
                return;
            }
            if (item.Tag is ProgramRow row)
            {
                ShowProgram(row);
            }
            else if (item.Tag is ZoneRow zone)
            {
                ShowZone(zone);
            }
        }

        private void ShowZone(ZoneRow zone)
        {
            txt_programTitle.Text = zone.Title;
            txt_programDesc.Text = zone.Description;
            page_host.Content = null;
            launch_panel.Visibility = Visibility.Visible;
            txt_launch_title.Text = zone.Title;
            txt_launch_desc.Text = zone.Description + "\n" + LanguageService.Get("SpPrograms_PickHint");
            txt_launch_path.Text = "";
            btn_launch.Visibility = Visibility.Collapsed;
            btn_launch.Tag = null;
            txt_zone.Text = zone.Zone == SpProgramZone.Sap ? "SAP · BSFC" : "BAP · BMRP2";
            SetState("");
        }

        private void ShowProgram(ProgramRow row)
        {
            txt_programTitle.Text = row.Name;
            txt_programDesc.Text = row.Description;
            txt_zone.Text = row.Info.Zone == SpProgramZone.Sap ? "SAP · BSFC" : "BAP · BMRP2";

            if (row.Info.Kind == SpProgramKind.Internal)
            {
                UserControl page = GetOrCreatePage(row.Info.Id);
                if (page != null)
                {
                    page_host.Content = page;
                    page_host.Visibility = Visibility.Visible;
                    launch_panel.Visibility = Visibility.Collapsed;
                    SetState("");
                    return;
                }
            }

            page_host.Content = null;
            launch_panel.Visibility = Visibility.Visible;
            txt_launch_title.Text = row.Name;
            txt_launch_desc.Text = row.Description;
            if (row.Info.Kind == SpProgramKind.External)
            {
                txt_launch_path.Text = row.Path;
                btn_launch.Content = LanguageService.Get("SpPrograms_Open");
                btn_launch.Visibility = Visibility.Visible;
                btn_launch.Tag = row;
                SetState(row.Path);
            }
            else
            {
                txt_launch_path.Text = "";
                txt_launch_desc.Text = string.Format(LanguageService.Get("SpPrograms_Msg_TodoFormat"), row.Name);
                btn_launch.Visibility = Visibility.Collapsed;
                btn_launch.Tag = null;
                SetState(string.Format(LanguageService.Get("SpPrograms_Msg_TodoFormat"), row.Name));
            }
        }

        /// <summary>按條目 id 建立（或取回已建好的）內嵌頁面；沒有對應頁面返回 null</summary>
        private UserControl GetOrCreatePage(string id)
        {
            if (_pages.TryGetValue(id, out UserControl existing))
            {
                return existing;
            }
            SapService service = App.ServiceProvider.GetRequiredService<SapService>();
            UserControl page;
            switch (id)
            {
                case SpProgramCatalog.Sim44Id:
                    page = new Sim44ReturnPage(service) { ShowCloseButton = false };
                    break;
                case SpProgramCatalog.OqcId:
                    page = new OqcQueryPage { ShowCloseButton = false };
                    break;
                case SpProgramCatalog.InventoryId:
                    page = new StockPage();
                    break;
                case SpProgramCatalog.MoWorkOrderId:
                    page = new ProductionPlanPage { HideExitMenu = true };
                    break;
                case SpProgramCatalog.PreIssueId:
                    page = new PreIssuePage();
                    break;
                case SpProgramCatalog.OrtElabId:
                    page = new OrtElabPage(service) { IsEmbedded = true };
                    break;
                default:
                    return null;
            }
            _pages[id] = page;
            return page;
        }

        /* ###############################  外部程式 / 占位  ################################ */

        private void Btn_Open_Click(object sender, RoutedEventArgs e)
        {
            if (btn_launch.Tag is not ProgramRow row)
            {
                return;
            }
            if (row.Info.Kind == SpProgramKind.External)
            {
                OpenExternal(row);
            }
            else
            {
                MessageBoxEx.Show(this, string.Format(LanguageService.Get("SpPrograms_Msg_TodoFormat"), row.Name),
                    LanguageService.Get("Cap_Info"), MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        /// <summary>
        /// 啟動外部程式（它自己的視窗會彈出來）。已經開著的就調到最前面；
        /// 啟動後**不關閉本視窗**，方便繼續開別的或切回主視窗。
        /// </summary>
        private void OpenExternal(ProgramRow row)
        {
            if (IsRunning(row.Info.Id) && Running.TryGetValue(row.Info.Id, out Process running))
            {
                BringToFront(running);
                _logger.Info($"SAP和BAP程序：切換到已打開的 {row.Name}");
                return;
            }
            string path = row.Path;
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                MessageBoxEx.Show(this, string.Format(LanguageService.Get("SpPrograms_Msg_NotFoundFormat"), path),
                    LanguageService.Get("Cap_Error"), MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            try
            {
                ProcessStartInfo psi = new()
                {
                    FileName = path,
                    WorkingDirectory = Path.GetDirectoryName(path) ?? string.Empty,
                    UseShellExecute = true,
                };
                Process process = Process.Start(psi);
                if (process != null)
                {
                    Running[row.Info.Id] = process;
                }
                _logger.Info($"SAP和BAP程序：已啟動 {row.Name}（{path}）");
                SetState(path);
                if (process != null)
                {
                    _ = process.WaitForInputIdle(3000);
                    BringToFront(process);
                }
            }
            catch (Exception ex)
            {
                _logger.Error(ex, $"SAP和BAP程序：啟動 {path} 失敗");
                MessageBoxEx.Show(this, string.Format(LanguageService.Get("SpPrograms_Msg_LaunchFailedFormat"), ex.Message),
                    LanguageService.Get("Cap_Error"), MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        /// <summary>把某個已打開的舊程式視窗調到最前</summary>
        private static void BringToFront(Process process)
        {
            try
            {
                process.Refresh();
                IntPtr handle = process.MainWindowHandle;
                if (handle == IntPtr.Zero)
                {
                    return;
                }
                ShowWindow(handle, SwRestore);
                SetForegroundWindow(handle);
            }
            catch
            {
                // 舊程式視窗拿不到句柄時忽略（比如它還在啟動中）
            }
        }

        /* ###############################  SAP和BAP 登入入口（SAP / BAP）  ################################ */

        /// <summary>SAP 環境（actelap 那批：SIM44 / SIM621 / OQC / 庫存所在的 BSFC 庫）登入</summary>
        private void Menu_LoginSap_Click(object sender, RoutedEventArgs e) => LoginTo(SapSettings.DefaultSapSource);

        /// <summary>BAP 環境（acbelap 那批：小工令 / 月排程 / 成品領退料查詢所在的 BMRP2 庫）登入</summary>
        private void Menu_LoginBap_Click(object sender, RoutedEventArgs e) => LoginTo(SapSettings.DefaultBapSource);

        private void LoginTo(string dataSource)
        {
            SapService service = App.ServiceProvider.GetRequiredService<SapService>();
            if (service.IsLoggedIn)
            {
                // 已經登入就別重複彈框：提示當前身份/庫，需要換賬號請先「退出登錄」
                MessageBoxEx.Show(this, string.Format(LanguageService.Get("SpPrograms_Msg_AlreadyLogged"),
                        string.IsNullOrEmpty(service.IdentityUser) ? service.CurrentUser : service.IdentityUser,
                        service.CurrentSource),
                    LanguageService.Get("Cap_Info"));
                return;
            }
            WindowSapLogin dialog = new(service, dataSource) { Owner = this };
            if (dialog.ShowDialog() == true)
            {
                SetState(string.Format(LanguageService.Get("SpPrograms_Msg_LoggedFormat"),
                    service.IdentityUser, service.CurrentUser, service.CurrentSource));
                UpdateLoginState();
            }
        }

        /// <summary>退出 SAP和BAP 登入（換賬號/換環境前先點這個）</summary>
        private void Menu_Logout_Click(object sender, RoutedEventArgs e)
        {
            SapService service = App.ServiceProvider.GetRequiredService<SapService>();
            service.Logout();
            SetState(LanguageService.Get("SpPrograms_Msg_LoggedOut"));
            UpdateLoginState();
        }

        /// <summary>連接設定：數據源、表名、橋接路徑、管理員配置的讀寫共用賬號、月排程數據源、小工令事業部代碼</summary>
        private void Menu_Settings_Click(object sender, RoutedEventArgs e)
        {
            WindowSapSettings settings = new() { Owner = this };
            settings.ShowDialog();
            SetState(LanguageService.Get("Sim44_Settings_ReloginHint"));
        }

        private void UpdateLoginState()
        {
            SapService service = App.ServiceProvider.GetRequiredService<SapService>();
            if (service.IsLoggedIn)
            {
                string identity = string.IsNullOrEmpty(service.IdentityUser) ? service.CurrentUser : service.IdentityUser;
                txt_loginState.Text = service.CurrentSource + " · " + identity;
            }
            else
            {
                txt_loginState.Text = LanguageService.Get("Sim44_Status_NotLoggedIn");
            }
        }

        /// <summary>右下角狀態欄寫一句話（登入/切庫/啟動等操作後的反饋）</summary>
        private void SetState(string text) => txt_state.Text = text ?? "";
    }
}
