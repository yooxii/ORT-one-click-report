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
    /// 工令生產狀況查詢（原 C_IVI540_BL 的 TfrmQu_mo）：
    /// 按工令/機種/完成日期查已投數量、未投數量；勾「未投產工令」時改查尚未進入 IVM540 的工令。
    /// 唯讀查詢。
    /// </summary>
    public partial class ProductionWorkOrderView : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _service;
        private DataTable _table;
        private bool _busy;

        public event EventHandler CloseRequested;

        public ProductionWorkOrderView()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<SapService>();
            DateTime today = DateTime.Today;
            dp_from.SelectedDate = new DateTime(today.Year, today.Month, 1);
            dp_to.SelectedDate = today;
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
                "MO_NO" => "工令",
                "PART_NO" => "機種",
                "RLS_DATE" => "發放日期",
                "MO_QTY" => "工令套數",
                "QTY2" => "已投數量",
                "QTY1" => "未投數量",
                "PROD_DATE" => "完成日期",
                "LINE_NO" => "線別",
                "BI_HRS" => "烘烤時數",
                _ => e.PropertyName,
            };
            e.Column.Width = new DataGridLength(1, DataGridLengthUnitType.Star);
            e.Column.MinWidth = 80;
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
            bool notStarted = chk_not_started.IsChecked == true;
            DateTime? from = dp_from.SelectedDate;
            DateTime? to = dp_to.SelectedDate;
            if (!notStarted && from != null && to != null && from > to)
            {
                MessageBoxEx.Show(Window.GetWindow(this), "END_DATE 的起始日期不能晚於結束日期。", "查詢",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            string d1 = from?.ToString("yyyyMMdd") ?? "";
            string d2 = to?.ToString("yyyyMMdd") ?? "";
            string mo = txt_mo.Text.Trim();
            string part = txt_part.Text.Trim();
            _busy = true;
            txt_hint.Text = "查詢中…";
            try
            {
                _table = await Task.Run(() => _service.QueryIvm540Status(mo, part, d1, d2, notStarted));
                grid.ItemsSource = _table.DefaultView;
                txt_hint.Text = _table.Rows.Count == 0
                    ? "查無符合的工令資料，請調整條件後重新查詢。"
                    : $"查詢完成，共 {_table.Rows.Count} 筆"
                      + (notStarted ? "（未投產工令；此模式不看日期區間，依原程式邏輯）" : "") + "。";
            }
            catch (SapException ex)
            {
                _logger.Warn($"工令生產狀況查詢失敗（{ex.Code}）：{ex.Message}");
                txt_hint.Text = ex.Message;
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "工令生產狀況查詢異常");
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
                "工令生產狀況查詢");
            if (path != null)
            {
                txt_hint.Text = "已下載：" + path;
            }
        }

        private void Menu_Close_Click(object sender, RoutedEventArgs e)
            => CloseRequested?.Invoke(this, EventArgs.Empty);
    }
}
