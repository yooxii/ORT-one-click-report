using Microsoft.Win32;
using NLog;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Data;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 原 C_IVR621_BL 的 TFORM2「條碼」：已扣賬單據（IVM530_MP）雙擊後，列出 IVM530_MP_MTL 的條碼明細。
    /// 查詢沿用舊程式 SQL（VCHNO + VCH_SEQ，依 SEQ_NO 排序）；唯讀，可下載 CSV。
    /// </summary>
    public partial class WindowFinishedGoodsIssueDetail : Window
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _service;
        private readonly string _vchno;
        private readonly string _vchSeq;
        private DataTable _table;
        private bool _loading;

        public WindowFinishedGoodsIssueDetail(SapService service, string vchno, string vchSeq)
        {
            InitializeComponent();
            _service = service;
            _vchno = (vchno ?? "").Trim();
            _vchSeq = (vchSeq ?? "").Trim();
            txt_title.Text = $"成品領退料條碼明細 — 單據 {_vchno}　項次 {_vchSeq}";
            Loaded += async (_, _) => await LoadAsync();
        }

        private async Task LoadAsync()
        {
            if (_loading)
            {
                return;
            }
            _loading = true;
            btn_export.IsEnabled = false;
            txt_hint.Text = "正在讀取條碼明細…";
            try
            {
                if (!_service.IsLoggedIn)
                {
                    bool ok = await Task.Run(() => _service.TryAutoLogin(out _));
                    if (!ok)
                    {
                        txt_hint.Text = "尚未登入 SAP和BAP，無法讀取條碼明細；請關閉後在主畫面登入再試。";
                        return;
                    }
                }
                DataTable table = await Task.Run(() => _service.QueryFinishedGoodsIssueDetail(_vchno, _vchSeq));
                _table = table;
                grid_detail.ItemsSource = table.DefaultView;
                txt_state.Text = string.Format(LanguageService.Get("ProdQuery_Msg_CountFormat"), table.Rows.Count);
                txt_hint.Text = table.Rows.Count == 0
                    ? $"單據 {_vchno} 項次 {_vchSeq} 沒有條碼明細資料（IVM530_MP_MTL）。"
                    : $"單據 {_vchno} 項次 {_vchSeq}：共 {table.Rows.Count} 筆條碼明細。可選取多列後按「下載 CSV」。";
                btn_export.IsEnabled = table.Rows.Count > 0;
            }
            catch (SapException ex)
            {
                _logger.Warn($"成品領退料條碼明細查詢失敗（{ex.Code}）：{ex.Message}");
                txt_hint.Text = ex.Message;
                MessageBoxEx.Show(this, ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "成品領退料條碼明細查詢異常");
                txt_hint.Text = ex.Message;
                MessageBoxEx.Show(this, ex.Message, LanguageService.Get("Cap_Error"),
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                _loading = false;
            }
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();

        private void Btn_Export_Click(object sender, RoutedEventArgs e)
        {
            if (_table == null || _table.Rows.Count == 0)
            {
                MessageBoxEx.Show(this, "沒有條碼明細可以下載。", "下載 CSV", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            SaveFileDialog dialog = new()
            {
                Title = "下載條碼明細",
                Filter = "CSV 檔案|*.csv",
                DefaultExt = ".csv",
                AddExtension = true,
                OverwritePrompt = true,
                FileName = "條碼_" + SafeFileName(_vchno) + "_" + SafeFileName(_vchSeq) + ".csv",
            };
            if (dialog.ShowDialog(this) != true)
            {
                return;
            }
            try
            {
                // 老程式 TFORM2 可多選列後「下載」；這裡也支援只匯出目前選取的列
                DataTable source = _table;
                if (grid_detail.SelectedItems.Count > 1)
                {
                    source = _table.Clone();
                    foreach (object item in grid_detail.SelectedItems)
                    {
                        if (item is DataRowView row)
                        {
                            source.ImportRow(row.Row);
                        }
                    }
                }
                StringBuilder sb = new();
                for (int c = 0; c < source.Columns.Count; c++)
                {
                    if (c > 0) sb.Append(',');
                    sb.Append(Csv(source.Columns[c].ColumnName));
                }
                sb.AppendLine();
                foreach (DataRow row in source.Rows)
                {
                    for (int c = 0; c < source.Columns.Count; c++)
                    {
                        if (c > 0) sb.Append(',');
                        sb.Append(Csv(Convert.ToString(row[c])));
                    }
                    sb.AppendLine();
                }
                File.WriteAllText(dialog.FileName, sb.ToString(), new UTF8Encoding(true));
                txt_hint.Text = $"已下載 {source.Rows.Count} 筆條碼明細到 {dialog.FileName}";
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "下載條碼明細 CSV 失敗");
                MessageBoxEx.Show(this, "下載失敗：" + ex.Message, "下載 CSV", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private static string SafeFileName(string text)
        {
            string s = string.IsNullOrWhiteSpace(text) ? "unknown" : text.Trim();
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                s = s.Replace(c, '_');
            }
            return s;
        }

        private static string Csv(string text)
        {
            string s = text ?? "";
            if (s.IndexOfAny(new[] { ',', '"', '\r', '\n' }) < 0)
            {
                return s;
            }
            return "\"" + s.Replace("\"", "\"\"") + "\"";
        }
    }
}
