using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using ORT一键报告.Utils;
using System;
using System.Data;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 月排程表查詢（原 C_IVI540_BL 的 TForm4）：按日期區間/線別/機種，查各線別每天的 MP 類排程數量與合計。
    /// 唯讀：原程式還能直接改 IVT540 的格子，本程式只提供查詢與下載，不改寫 SAP和BAP。
    /// </summary>
    public partial class ProductionScheduleView : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _service;
        private DataTable _table;
        private bool _busy;

        public event EventHandler CloseRequested;

        public ProductionScheduleView()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<SapService>();
            DateTime today = DateTime.Today;
            dp_from.SelectedDate = new DateTime(today.Year, today.Month, 1);
            dp_to.SelectedDate = new DateTime(today.Year, today.Month, 1).AddMonths(1).AddDays(-1);
            Loaded += async (_, _) =>
            {
                if (!_service.IsLoggedIn)
                {
                    await Task.Run(() => _service.TryAutoLogin(out _));
                }
            };
        }

        private void Grid_AutoGeneratingColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            e.Column.Header = e.PropertyName switch
            {
                "YM" => "年月",
                "LINE_NO" => "線別",
                "DT" => "日期(日)",
                "PART_NO" => "機種",
                "QTY" => "數量",
                "BI_HRS" => "烘烤時數",
                _ => e.PropertyName,
            };
            e.Column.Width = new DataGridLength(1, DataGridLengthUnitType.Star);
            e.Column.MinWidth = 75;
        }

        private void Menu_Refresh_Click(object sender, RoutedEventArgs e) => _ = QueryAsync();

        private void Btn_Query_Click(object sender, RoutedEventArgs e) => _ = QueryAsync();

        private async Task QueryAsync()
        {
            if (_busy)
            {
                return;
            }
            if (!await EnsureLoginAsync())
            {
                txt_hint.Text = "尚未登入 SAP和BAP，查詢取消。";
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
            string d1 = dp_from.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string d2 = dp_to.SelectedDate?.ToString("yyyyMMdd") ?? "";
            string line = txt_line.Text.Trim();
            string part = txt_part.Text.Trim();
            _busy = true;
            txt_hint.Text = "查詢中…";
            try
            {
                _table = await Task.Run(() => _service.QueryIvm540Schedule(d1, d2, line, part));
                grid.ItemsSource = _table.DefaultView;
                double total = 0;
                if (_table.Columns.Contains("QTY"))
                {
                    foreach (DataRow row in _table.Rows)
                    {
                        if (double.TryParse(Convert.ToString(row["QTY"]), out double qty))
                        {
                            total += qty;
                        }
                    }
                }
                txt_total.Text = total.ToString("0.##");
                txt_hint.Text = _table.Rows.Count == 0
                    ? "查無符合的月排程資料，請調整條件後重新查詢。"
                    : $"查詢完成，共 {_table.Rows.Count} 筆，數量合計 {total:0.##}。";
            }
            catch (SapException ex)
            {
                _logger.Warn($"月排程查詢失敗（{ex.Code}）：{ex.Message}");
                txt_hint.Text = ex.Message;
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "月排程查詢異常");
                txt_hint.Text = ex.Message;
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                _busy = false;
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
            WindowSapLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            return dialog.ShowDialog() == true;
        }

        private void Menu_Download_Click(object sender, RoutedEventArgs e)
        {
            string path = GridExport.Export(Window.GetWindow(this), _table ?? GridExport.ToTable(grid.ItemsSource),
                "月排程查詢");
            if (path != null)
            {
                txt_hint.Text = "已下載：" + path;
            }
        }

        private void Menu_Close_Click(object sender, RoutedEventArgs e)
            => CloseRequested?.Invoke(this, EventArgs.Empty);
    }
}
