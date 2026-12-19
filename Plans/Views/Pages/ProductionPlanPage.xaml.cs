using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Services;
using ORT一键报告.Services.Mes;
using ORT一键报告.Utils;
using System;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 小工令生產計劃查詢（還原自 C_IVI540_BL「小工令生產計劃查詢作業」主畫面 TForm1）：
    /// 條件：制程 / PROD_DATE 區間 / VERSION / 線別 / PART_NO / MO_NO / 工令換線否 / 版本模式（BY版本、備份庫、最新版本）。
    /// 選單：下載、工令生產狀況查詢、機種查詢、月排程（子查詢在同一個右側區域切換）、離開。
    /// 只讀查詢，不修改 SAP和BAP。
    /// </summary>
    public partial class ProductionPlanPage : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly MesService _service;
        private DataTable _table;
        private bool _busy;

        /// <summary>主畫面點「離開」時通知外層</summary>
        public event EventHandler CloseRequested;

        /// <summary>內嵌在統一介面時隱藏「離開」選單（由左側樹選單切換程式）</summary>
        public bool HideExitMenu
        {
            set { mi_exit.Visibility = value ? Visibility.Collapsed : Visibility.Visible; }
        }

        /// <summary>原程式 ePCB 下拉的制程選項（維持原順序）</summary>
        private static readonly string[] PcbItems =
        {
            "SMT", "小板", "主板", "重工", "自製", "新機種", "SHARP", "彩包", "ADP&OPEN",
            "變壓器", "電感器", "AMZ", "M", "SMT-P", "小板-P", "ALL",
        };

        public ProductionPlanPage()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<MesService>();
            cb_pcb.ItemsSource = PcbItems;
            cb_pcb.SelectedIndex = -1;   // 原程式未預設：不選就查會提示「制程不可為空!」
            DateTime today = DateTime.Today;
            dp_from.SelectedDate = today;
            dp_to.SelectedDate = today;
            Loaded += async (_, _) =>
            {
                if (!_service.IsLoggedIn)
                {
                    await Task.Run(() => _service.TryAutoLogin(out _));
                }
            };
        }

        private void Grid_Result_AutoGeneratingColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            e.Column.Header = e.PropertyName switch
            {
                "PART_NO" => "機種 PART_NO",
                "MO_NO" => "工令 MO_NO",
                "MO_QTY" => "工令套數",
                "BI_HRS" => "烘烤時數",
                "DATE_CODE" => "DC",
                "PCB" => "制程",
                "VERSION" => "版本",
                "LINE_NO" => "線別",
                "PROD_DATE" => "生產日期",
                "QTY1" => "QTY1",
                "QTY2" => "QTY2",
                "XQTY" => "工令余數",
                "REMARK" => "備註",
                "REASON" => "原因",
                "TIME" => "工時",
                "TIME1" => "工時(計算)",
                "SEND_YN" => "SEND",
                "PROC_SEQ" => "生產次序",
                "MO_MARK" => "換線註記",
                "PCS_PRINT_YN" => "列印註記",
                "STD_POINTS" => "點數",
                "POINTS_SUM" => "總點數",
                "WK_HR_CP1" => "零件加工",
                "PCB_LOCATION" => "並板否",
                "FURNACE_YN" => "過爐否",
                "LOCATION" => "LOCATION",
                "UPD_USER" => "更新人員",
                "UPD_DATE" => "更新日期",
                "UPD_TIME" => "更新時間",
                "WK_HR_HK" => "WK_HR_HK",
                "FLAG" => "FLAG",
                _ => e.PropertyName,
            };
            e.Column.MinWidth = 70;
            e.Column.Width = DataGridLength.Auto;
        }

        private async void Btn_Query_Click(object sender, RoutedEventArgs e) => await QueryAsync();

        private void Menu_Download_Click(object sender, RoutedEventArgs e)
        {
            string path = GridExport.Export(Window.GetWindow(this), _table, "小工令生產計劃查詢");
            if (path != null)
            {
                txt_hint.Text = "已下載：" + path;
            }
        }

        private async Task QueryAsync()
        {
            if (_busy)
            {
                return;
            }
            string pcb = cb_pcb.SelectedItem as string ?? "";
            if (string.IsNullOrEmpty(pcb))
            {
                MessageBoxEx.Show(Window.GetWindow(this), "制程不可為空!", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                cb_pcb.Focus();
                return;
            }
            if (dp_from.SelectedDate == null || dp_to.SelectedDate == null)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "請輸入 PROD_DATE 的起始與結束日期。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            if (dp_from.SelectedDate > dp_to.SelectedDate)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "PROD_DATE 的起始日期不能晚於結束日期。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            if (!await EnsureLoginAsync())
            {
                txt_hint.Text = "尚未登入 SAP和BAP，查詢取消。";
                return;
            }
            string mode = rb_latest.IsChecked == true ? "latest" : rb_backup.IsChecked == true ? "backup" : "version";
            string d1 = dp_from.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string d2 = dp_to.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string version = txt_version.Text.Trim();
            string line = txt_line.Text.Trim();
            string part = txt_part.Text.Trim();
            string mo = txt_mo.Text.Trim();
            bool changeLine = chk_changeLine.IsChecked == true;
            _busy = true;
            UpdateBusyUi();
            txt_hint.Text = "查詢中…";
            try
            {
                var result = await Task.Run(() =>
                {
                    string used;
                    DataTable dt = _service.QueryIvm540Plan(mode, pcb, d1, d2, version, line, part, mo, changeLine, out used);
                    return new { Table = dt, Version = used };
                });
                _table = result.Table;
                grid_result.ItemsSource = _table.DefaultView;
                ApplyColumnOrder();
                string modeText = mode == "latest" ? "最新版本" : mode == "backup" ? "備份庫" : "BY 版本";
                txt_count.Text = _table.Rows.Count + " 筆";
                if (_table.Rows.Count == 0)
                {
                    txt_hint.Text = mode == "latest" && string.IsNullOrEmpty(result.Version)
                        ? $"查無符合的工令資料（{modeText}：找不到該日期/制程/事業部的版本），請重新查詢。"
                        : $"查無符合的工令資料（{modeText}），請重新查詢。";
                }
                else
                {
                    txt_hint.Text = $"查詢完成（{modeText}），共 {_table.Rows.Count} 筆。"
                                  + (mode == "latest" && !string.IsNullOrEmpty(result.Version)
                                      ? " 實際版本：" + result.Version.TrimEnd('%') + "。" : "");
                }
            }
            catch (MesException ex)
            {
                _logger.Warn($"小工令查詢失敗（{ex.Code}）：{ex.Message}"
                             + (string.IsNullOrWhiteSpace(ex.Detail) ? "" : "｜SQL：" + ex.Detail));
                txt_hint.Text = ex.Message;
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "小工令查詢異常");
                txt_hint.Text = ex.Message;
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                _busy = false;
                UpdateBusyUi();
            }
        }

        private void UpdateBusyUi()
        {
            btn_query.IsEnabled = !_busy;
        }

        /// <summary>原程式的欄位順序：機種/工令/工令套數/烘烤時數在最前，後面是各生產資訊</summary>
        private static readonly string[] PreferredColumnOrder =
        {
            "PART_NO", "MO_NO", "MO_QTY", "BI_HRS", "PCB", "VERSION", "LINE_NO", "PROD_DATE",
            "DATE_CODE", "QTY1", "QTY2", "XQTY", "PROC_SEQ", "TIME1", "TIME", "STD_POINTS", "POINTS_SUM",
            "STD_HR_20", "STD_HR_30", "STD_HR_80", "STD_HR_150", "STD_HR_170", "WK_HR_CP1",
            "FURNACE_YN", "PCB_LOCATION", "PCS_PRINT_YN", "SEND_YN", "REASON", "REMARK", "MO_MARK",
            "LOCATION", "WK_HR_HK", "FLAG", "UPD_USER", "UPD_DATE", "UPD_TIME",
        };

        /// <summary>查詢結果的 DataTable 欄位順序是資料庫給的（a.* 之後才接 b.part_no），這裡把它排得像原程式</summary>
        private void ApplyColumnOrder()
        {
            int display = 0;
            foreach (string name in PreferredColumnOrder)
            {
                DataGridColumn column = grid_result.Columns.FirstOrDefault(c =>
                    string.Equals(c.SortMemberPath, name, StringComparison.OrdinalIgnoreCase));
                if (column != null && display < grid_result.Columns.Count)
                {
                    column.DisplayIndex = display++;
                }
            }
        }

        private async Task<bool> EnsureLoginAsync()
        {
            if (_service.IsLoggedIn)
            {
                return true;
            }
            if (await Task.Run(() => _service.TryAutoLogin(out _)))
            {
                return true;
            }
            WindowMesLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            return dialog.ShowDialog() == true;
        }

        /* ###############################  子查詢（同區域切換）  ################################ */

        private void Menu_WorkOrder_Click(object sender, RoutedEventArgs e)
            => ShowSub(new ProductionWorkOrderView(), "工令生產狀況查詢");

        private void Menu_Model_Click(object sender, RoutedEventArgs e)
            => ShowSub(new ProductionModelView(), "機種查詢");

        private void Menu_Schedule_Click(object sender, RoutedEventArgs e)
            => ShowSub(new ProductionScheduleView(), "月排程表查詢");

        private void ShowSub(UserControl view, string title)
        {
            switch (view)
            {
                case ProductionWorkOrderView workOrder:
                    workOrder.CloseRequested += (_, _) => ShowMain();
                    break;
                case ProductionModelView model:
                    // 機種查詢在原程式是獨立表單，沒有離開選單；統一用上方「返回」按鈕
                    _ = model;
                    break;
                case ProductionScheduleView schedule:
                    schedule.CloseRequested += (_, _) => ShowMain();
                    break;
            }
            txt_subTitle.Text = title;
            subContent.Content = view;
            mainMenu.Visibility = Visibility.Collapsed;
            mainView.Visibility = Visibility.Collapsed;
            subHost.Visibility = Visibility.Visible;
        }

        private void ShowMain()
        {
            subContent.Content = null;
            subHost.Visibility = Visibility.Collapsed;
            mainMenu.Visibility = Visibility.Visible;
            mainView.Visibility = Visibility.Visible;
        }

        private void Btn_Back_Click(object sender, RoutedEventArgs e) => ShowMain();

        private void Menu_Close_Click(object sender, RoutedEventArgs e)
        {
            if (subHost.Visibility == Visibility.Visible)
            {
                ShowMain();
                return;
            }
            CloseRequested?.Invoke(this, EventArgs.Empty);
        }
    }
}
