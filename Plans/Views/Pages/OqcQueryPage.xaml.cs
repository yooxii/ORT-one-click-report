using Microsoft.Extensions.DependencyInjection;
using Microsoft.Win32;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Threading;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// OQC 综合查询（原生实现，界面/SQL 仿原 C_SII51.EXE TFRMMASTER）：
    /// 上方条件：PART_NO、PALLET_NO、INSPECT_DATE 区间、檢驗結果(ALL/ACC/REJ/UAI)、送驗狀態(全部/CLOSE/OPEN)、S/R、MO_NO；
    /// 下方三層結果：主檔（托盤摘要）→ 條碼／單體明細（SIM94）→ 檢驗明細（SIM98+96+560）。
    /// 選中主檔一列就自動載入它的單體明細與檢驗明細；雙擊主檔列重新載入。
    /// 只讀查詢，不修改 SAP和BAP 資料。
    /// </summary>
    public partial class OqcQueryPage : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _service;
        private readonly DispatcherTimer _clockTimer;
        private bool _busy;
        private bool _initialized;
        private bool _showCloseButton = true;
        private bool _suppressMasterSelection;
        private int _detailSeq;

        private string _activeMo = "";
        private string _activeBarcode = "";
        private string _activeResult = "";
        private string _activeSDate = "";
        private string _activeEDate = "";

        private DataTable _masterTable;
        private DataTable _unitsTable;
        private DataTable _defectsTable;

        /// <summary>點「退出(X)」時通知外層（獨立視窗或統一介面外殼）</summary>
        public event EventHandler CloseRequested;

        /// <summary>是否顯示「退出(X)」按鈕（統一介面內嵌時隱藏，由左側樹選單負責切換）</summary>
        public bool ShowCloseButton
        {
            get => _showCloseButton;
            set
            {
                _showCloseButton = value;
                if (btn_exit != null)
                {
                    btn_exit.Visibility = value ? Visibility.Visible : Visibility.Collapsed;
                }
            }
        }

        public OqcQueryPage()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<SapService>();
            ConfigureGrid(grid_master, OqcQueryColumns.Master);
            ConfigureGrid(grid_units, OqcQueryColumns.Units);
            ConfigureGrid(grid_defects, OqcQueryColumns.Defects);

            _clockTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(1) };
            _clockTimer.Tick += (_, _) => UpdateClock();
            UpdateClock();

            Loaded += async (_, _) =>
            {
                _clockTimer.Start();
                if (!_initialized)
                {
                    _initialized = true;
                    await InitAsync();
                }
                else
                {
                    UpdateLoginUi();
                }
            };
            Unloaded += (_, _) => _clockTimer.Stop();
        }

        private void UpdateClock() => txt_clock.Text = DateTime.Now.ToString("yyyy/MM/dd  HH:mm:ss");

        private static void ConfigureGrid(DataGrid grid, IEnumerable<OqcDisplayColumn> columns)
        {
            grid.Columns.Clear();
            foreach (OqcDisplayColumn column in columns)
            {
                grid.Columns.Add(new DataGridTextColumn
                {
                    Header = column.Header,
                    Binding = new Binding("[" + column.Field + "]"),
                    Width = new DataGridLength(column.Width),
                    IsReadOnly = true,
                });
            }
        }

        private async Task InitAsync()
        {
            // 檢驗結果預設 ALL、送驗狀態預設全部；日期預設近 30 天（全部留空查全表在 BSFC 太慢會超時）
            dp_from.SelectedDate = DateTime.Today.AddDays(-30);
            dp_to.SelectedDate = DateTime.Today;
            rb_result_all.IsChecked = true;
            rb_status_all.IsChecked = true;
            if (!_service.IsLoggedIn)
            {
                bool ok = await Task.Run(() => _service.TryAutoLogin(out _));
                if (!ok)
                {
                    SetHint(LanguageService.Get("Oqc_Msg_NeedLogin"));
                }
            }
            if (_service.IsLoggedIn)
            {
                SetHint(string.IsNullOrWhiteSpace(_service.LastLoginWarning)
                    ? string.Format(LanguageService.Get("Oqc_Msg_ReadyFormat"), _service.CurrentUser)
                    : _service.LastLoginWarning);
            }
            UpdateLoginUi();
        }

        private void UpdateLoginUi()
        {
            bool loggedIn = _service.IsLoggedIn;
            txt_loginState.Text = loggedIn
                ? string.Format(LanguageService.Get("Sim44_Status_LoggedInFormat"), _service.CurrentUser)
                : LanguageService.Get("Sim44_Status_NotLoggedIn");
            txt_source.Text = LanguageService.Get("Oqc_SourceHint");
            btn_login.IsEnabled = !loggedIn && !_busy;
            btn_login.Visibility = loggedIn ? Visibility.Collapsed : Visibility.Visible;
            btn_query.IsEnabled = !_busy;
            btn_clear.IsEnabled = !_busy;
            btn_settings.IsEnabled = !_busy;
            menu_download.IsEnabled = !_busy;
            btn_exit.Visibility = _showCloseButton ? Visibility.Visible : Visibility.Collapsed;
        }

        /// <summary>确保已登录：没登录先试本机凭据，再不行弹 SAP和BAP 登录框</summary>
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
                await QueryAsync();
            }
        }

        private void Btn_Settings_Click(object sender, RoutedEventArgs e)
        {
            WindowSapSettings settings = new() { Owner = Window.GetWindow(this) };
            settings.ShowDialog();
        }

        private void Btn_Clear_Click(object sender, RoutedEventArgs e)
        {
            txt_part.Clear();
            txt_pallet.Clear();
            txt_barcode.Clear();
            txt_mo.Clear();
            dp_from.SelectedDate = DateTime.Today.AddDays(-30);
            dp_to.SelectedDate = DateTime.Today;
            rb_result_all.IsChecked = true;
            rb_status_all.IsChecked = true;
            _detailSeq++;
            _masterTable = null;
            _unitsTable = null;
            _defectsTable = null;
            _suppressMasterSelection = true;
            grid_master.ItemsSource = null;
            grid_units.ItemsSource = null;
            grid_defects.ItemsSource = null;
            _suppressMasterSelection = false;
            SetHint("");
        }

        private async void Btn_Query_Click(object sender, RoutedEventArgs e) => await QueryAsync();

        private static string SelectedTag(params RadioButton[] radios)
        {
            foreach (RadioButton radio in radios)
            {
                if (radio.IsChecked == true)
                {
                    return (radio.Tag as string ?? "").Trim();
                }
            }
            return "";
        }

        private async Task QueryAsync()
        {
            if (_busy)
            {
                return;
            }
            if (!await EnsureLoginAsync())
            {
                SetHint(LanguageService.Get("Oqc_Msg_NeedLogin"));
                return;
            }
            string part = txt_part.Text.Trim();
            string pallet = txt_pallet.Text.Trim();
            string mo = txt_mo.Text.Trim();
            string barcode = txt_barcode.Text.Trim();
            string result = SelectedTag(rb_result_all, rb_result_acc, rb_result_rej, rb_result_uai);
            string status = SelectedTag(rb_status_all, rb_status_close, rb_status_open);
            string sDate = dp_from.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string eDate = dp_to.SelectedDate?.ToString("yyyyMMdd") ?? "";
            if (string.IsNullOrEmpty(sDate) && string.IsNullOrEmpty(eDate)
                && part.Length == 0 && pallet.Length == 0 && mo.Length == 0 && barcode.Length == 0)
            {
                // 所有條件都空 = 等於掃全表（SIM92/SIM94 很大，Oracle 會超過 60 秒）；按畫面預設近 30 天查
                dp_from.SelectedDate = DateTime.Today.AddDays(-30);
                dp_to.SelectedDate = DateTime.Today;
                sDate = dp_from.SelectedDate?.ToString("yyyyMMdd") ?? "";
                eDate = dp_to.SelectedDate?.ToString("yyyyMMdd") ?? "";
            }
            if (dp_from.SelectedDate != null && dp_to.SelectedDate != null && dp_from.SelectedDate > dp_to.SelectedDate)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "起始日期不能晚于结束日期。", "OQC 綜合查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            await RunBusyAsync(LanguageService.Get("Oqc_Msg_Querying"), async () =>
            {
                DataTable table = await Task.Run(() => _service.QueryOqc(part, sDate, eDate, pallet, mo, barcode, result, status, 1000));
                _activeMo = mo;
                _activeBarcode = barcode;
                _activeResult = result;
                _activeSDate = sDate;
                _activeEDate = eDate;
                _masterTable = table;
                _unitsTable = null;
                _defectsTable = null;
                _detailSeq++;
                _suppressMasterSelection = true;
                try
                {
                    grid_master.ItemsSource = table.DefaultView;
                    grid_units.ItemsSource = null;
                    grid_defects.ItemsSource = null;
                }
                finally
                {
                    _suppressMasterSelection = false;
                }
                if (table.Rows.Count > 0)
                {
                    grid_master.SelectedIndex = 0;
                    grid_master.ScrollIntoView(table.DefaultView[0]);
                }
                else
                {
                    SetHint(LanguageService.Get("Oqc_Msg_NoResult"));
                }
            });
            // 查詢期間 _busy=true，主檔自動選中第一列時 SelectionChanged 會被略過；查詢結束後補載入它的明細
            if (_masterTable != null && _masterTable.Rows.Count > 0 && grid_master.SelectedItem is DataRowView)
            {
                await LoadDetailsForSelectionAsync();
            }
        }

        private async void Grid_Master_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_suppressMasterSelection || _busy)
            {
                return;
            }
            await LoadDetailsForSelectionAsync();
        }

        private async void Grid_Master_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (!_busy)
            {
                await LoadDetailsForSelectionAsync();
            }
        }

        private async Task LoadDetailsForSelectionAsync()
        {
            if (grid_master.SelectedItem is not DataRowView rowView)
            {
                return;
            }
            DataRow row = rowView.Row;
            string part = Value(row, "PART_NO");
            string pallet = Value(row, "PALLET_NO");
            if (string.IsNullOrWhiteSpace(pallet))
            {
                return;
            }
            int seq = ++_detailSeq;
            string mo = _activeMo;
            string barcode = _activeBarcode;
            string result = _activeResult;
            string sDate = _activeSDate;
            string eDate = _activeEDate;
            SetHint(LanguageService.Get("Oqc_Msg_QueryingDetail"));
            try
            {
                DataTable units = await Task.Run(() => _service.DetailOqc(part, pallet, mo, barcode, 1000));
                if (seq != _detailSeq)
                {
                    return;
                }
                _unitsTable = units;
                grid_units.ItemsSource = units.DefaultView;

                DataTable defects = await Task.Run(() => _service.DefectsOqc(part, sDate, eDate, pallet, barcode, result, 3000));
                if (seq != _detailSeq)
                {
                    return;
                }
                _defectsTable = defects;
                grid_defects.ItemsSource = defects.DefaultView;
                SetHint($"棧板 {pallet}：{units.Rows.Count} 筆條碼明細、{defects.Rows.Count} 筆檢驗明細（共 {(_masterTable?.Rows.Count ?? 0)} 筆托盤）");
            }
            catch (SapException ex)
            {
                if (seq != _detailSeq)
                {
                    return;
                }
                _logger.Warn($"OQC 明细查询失败（{ex.Code}）：{ex.Message}");
                SetHint(ex.Message);
            }
            catch (Exception ex)
            {
                if (seq != _detailSeq)
                {
                    return;
                }
                _logger.Warn(ex, "OQC 明细查询异常");
                SetHint(ex.Message);
            }
        }

        private static string Value(DataRow row, string column)
        {
            return row.Table.Columns.Contains(column) ? Convert.ToString(row[column]) ?? "" : "";
        }

        /* ###############################  下載（CSV，仿原程式三個下載項目）  ################################ */

        private void Menu_DownloadMaster_Click(object sender, RoutedEventArgs e)
            => ExportTable(_masterTable, OqcQueryColumns.Master, "OQC_主檔");

        private void Menu_DownloadUnits_Click(object sender, RoutedEventArgs e)
            => ExportTable(_unitsTable, OqcQueryColumns.Units, "OQC_條碼明細");

        private void Menu_DownloadDefects_Click(object sender, RoutedEventArgs e)
            => ExportTable(_defectsTable, OqcQueryColumns.Defects, "OQC_檢驗明細");

        private void ExportTable(DataTable table, IReadOnlyList<OqcDisplayColumn> columns, string defaultName)
        {
            if (table == null || table.Rows.Count == 0)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "没有可下载的数据，请先查询并选中对应的资料。",
                    "OQC 綜合查詢", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            SaveFileDialog dialog = new()
            {
                Title = "下载 " + defaultName,
                Filter = "CSV 文件|*.csv|所有文件|*.*",
                FileName = defaultName + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv",
                AddExtension = true,
                DefaultExt = ".csv",
                OverwritePrompt = true,
            };
            if (dialog.ShowDialog(Window.GetWindow(this)) != true)
            {
                return;
            }
            try
            {
                StringBuilder sb = new();
                sb.AppendLine(string.Join(",", columns.Select(c => CsvCell(c.Header))));
                foreach (DataRow row in table.Rows)
                {
                    sb.AppendLine(string.Join(",", columns.Select(c => CsvCell(Value(row, c.Field)))));
                }
                File.WriteAllText(dialog.FileName, sb.ToString(), new UTF8Encoding(true));
                SetHint("已下载：" + dialog.FileName);
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "下载 OQC CSV 失败");
                MessageBoxEx.Show(Window.GetWindow(this), "下载失败：" + ex.Message, "OQC 綜合查詢",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private static string CsvCell(string text)
        {
            string value = text ?? "";
            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }

        /// <summary>还想用原程式时，从这里打开 C_SII51（路径可在本机设置里覆盖）</summary>
        private void Btn_Legacy_Click(object sender, RoutedEventArgs e)
        {
            string path = ResolveLegacyPath();
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                MessageBoxEx.Show(Window.GetWindow(this), string.Format(LanguageService.Get("SpPrograms_Msg_NotFoundFormat"), path),
                    LanguageService.Get("Cap_Error"), MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            try
            {
                Process.Start(new ProcessStartInfo
                {
                    FileName = path,
                    WorkingDirectory = Path.GetDirectoryName(path) ?? "",
                    UseShellExecute = true,
                });
                _logger.Info("OQC：已打开原程式 " + path);
            }
            catch (Exception ex)
            {
                MessageBoxEx.Show(Window.GetWindow(this), string.Format(LanguageService.Get("SpPrograms_Msg_LaunchFailedFormat"), ex.Message),
                    LanguageService.Get("Cap_Error"), MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private static string ResolveLegacyPath()
        {
            string fromSettings = null;
            try
            {
                Dictionary<string, string> overrides = LocalSettingsStore.Read()?.SpPrograms;
                if (overrides != null && overrides.TryGetValue(SpProgramCatalog.OqcId, out string custom)
                    && !string.IsNullOrWhiteSpace(custom))
                {
                    fromSettings = custom.Trim();
                }
            }
            catch
            {
                // 读不到就用默认路径
            }
            return fromSettings ?? @"C:\actelap\C_SII51.EXE";
        }

        private void SetHint(string text) => txt_hint.Text = text ?? "";

        private async Task RunBusyAsync(string busyText, Func<Task> action)
        {
            if (_busy)
            {
                return;
            }
            _busy = true;
            UpdateLoginUi();
            SetHint(busyText);
            try
            {
                await action();
            }
            catch (SapException ex)
            {
                _logger.Warn($"OQC 查询失败（{ex.Code}）：{ex.Message}"
                             + (string.IsNullOrWhiteSpace(ex.Detail) ? "" : "｜SQL：" + ex.Detail));
                SetHint(ex.Message);
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "OQC 查询异常");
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

        private void Btn_Close_Click(object sender, RoutedEventArgs e)
            => CloseRequested?.Invoke(this, EventArgs.Empty);
    }
}
