using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Services;
using ORT一键报告.Services.Mes;
using ORT一键报告.Utils;
using System;
using System.Data;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 機種查詢（原 C_IVI540_BL 的 TForm3）：按日期區間與機種，查各制程當天最新版本的工令與數量。
    /// </summary>
    public partial class ProductionModelView : UserControl
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly MesService _service;
        private DataTable _table;
        private bool _busy;

        public ProductionModelView()
        {
            InitializeComponent();
            _service = App.ServiceProvider.GetRequiredService<MesService>();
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
                "PART_NO" => "機種",
                "MO_NO" => "工令",
                "PROD_DATE" => "生產日期",
                "QTY" => "數量",
                "LINE_NO" => "線別",
                "BI_HRS" => "烘烤時數",
                _ => e.PropertyName,
            };
            e.Column.Width = new DataGridLength(1, DataGridLengthUnitType.Star);
            e.Column.MinWidth = 80;
        }

        private async void Btn_Query_Click(object sender, RoutedEventArgs e)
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
            string part = txt_part.Text.Trim();
            _busy = true;
            txt_hint.Text = "查詢中…";
            try
            {
                _table = await Task.Run(() => _service.QueryIvm540Model(part, d1, d2));
                grid.ItemsSource = _table.DefaultView;
                txt_hint.Text = _table.Rows.Count == 0
                    ? "查無符合的機種資料，請調整條件後重新查詢。"
                    : $"查詢完成，共 {_table.Rows.Count} 筆。";
            }
            catch (MesException ex)
            {
                _logger.Warn($"機種查詢失敗（{ex.Code}）：{ex.Message}");
                txt_hint.Text = ex.Message;
                MessageBoxEx.Show(Window.GetWindow(this), ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "機種查詢異常");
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
            WindowMesLogin dialog = new(_service) { Owner = Window.GetWindow(this) };
            return dialog.ShowDialog() == true;
        }

        private void Btn_Download_Click(object sender, RoutedEventArgs e)
        {
            string path = GridExport.Export(Window.GetWindow(this), _table ?? GridExport.ToTable(grid.ItemsSource),
                "機種查詢");
            if (path != null)
            {
                txt_hint.Text = "已下載：" + path;
            }
        }
    }
}
