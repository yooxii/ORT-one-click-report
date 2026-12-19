using Microsoft.Win32;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System;
using System.Data;
using System.IO;
using System.Text;
using System.Windows;

namespace ORT一键报告.Utils
{
    /// <summary>
    /// 把查詢結果（DataTable，或綁在 DataGrid 上的 DataView / DataTable）下載成 Excel 或 CSV。
    /// 對應舊程式的「下載」選單（TSwDBToFile / TSwdownload）。
    /// </summary>
    public static class GridExport
    {
        public static DataTable ToTable(object source)
        {
            if (source is DataTable table)
            {
                return table;
            }
            if (source is DataView view)
            {
                return view.Table;
            }
            if (source is DataRowView rowView)
            {
                return rowView.Row.Table;
            }
            return null;
        }

        /// <summary>
        /// 彈出另存對話框並匯出；回傳實際寫出的檔案路徑，取消或沒有資料回傳 null。
        /// </summary>
        public static string Export(Window owner, DataTable table, string defaultName)
        {
            if (table == null || table.Rows.Count == 0)
            {
                MessageBoxEx.Show(owner, "目前沒有可下載的資料，請先查詢。", "下載",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return null;
            }
            string safeName = string.IsNullOrWhiteSpace(defaultName) ? "查詢結果" : defaultName.Trim();
            foreach (char invalid in Path.GetInvalidFileNameChars())
            {
                safeName = safeName.Replace(invalid, '_');
            }
            SaveFileDialog dialog = new()
            {
                Title = "下載查詢結果",
                FileName = safeName + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xlsx",
                Filter = "Excel 活頁簿 (*.xlsx)|*.xlsx|CSV 文字檔 (*.csv)|*.csv",
                DefaultExt = ".xlsx",
                AddExtension = true,
                OverwritePrompt = true,
            };
            if (dialog.ShowDialog(owner) != true)
            {
                return null;
            }
            string path = dialog.FileName;
            try
            {
                if (string.Equals(Path.GetExtension(path), ".csv", StringComparison.OrdinalIgnoreCase))
                {
                    WriteCsv(path, table);
                }
                else
                {
                    WriteXlsx(path, table);
                }
                return path;
            }
            catch (Exception ex)
            {
                MessageBoxEx.Show(owner, "下載失敗：" + ex.Message, "下載",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return null;
            }
        }

        private static void WriteXlsx(string path, DataTable table)
        {
            IWorkbook workbook = new XSSFWorkbook();
            ISheet sheet = workbook.CreateSheet("查詢結果");
            ICellStyle headerStyle = workbook.CreateCellStyle();
            IFont headerFont = workbook.CreateFont();
            headerFont.IsBold = true;
            headerStyle.SetFont(headerFont);

            IRow header = sheet.CreateRow(0);
            for (int c = 0; c < table.Columns.Count; c++)
            {
                ICell cell = header.CreateCell(c);
                cell.SetCellValue(table.Columns[c].ColumnName);
                cell.CellStyle = headerStyle;
            }
            for (int r = 0; r < table.Rows.Count; r++)
            {
                IRow row = sheet.CreateRow(r + 1);
                for (int c = 0; c < table.Columns.Count; c++)
                {
                    object value = table.Rows[r][c];
                    row.CreateCell(c).SetCellValue(value == null || value == DBNull.Value
                        ? "" : Convert.ToString(value));
                }
            }
            // 依前 200 列粗估欄寬（中文當 2 個字元），避免整張表太擠
            int probe = Math.Min(table.Rows.Count + 1, 200);
            for (int c = 0; c < table.Columns.Count; c++)
            {
                int width = 8;
                for (int r = 0; r < probe; r++)
                {
                    object value = r == 0 ? table.Columns[c].ColumnName : table.Rows[r - 1][c];
                    string text = value == null || value == DBNull.Value ? "" : Convert.ToString(value);
                    int len = 0;
                    foreach (char ch in text)
                    {
                        len += ch > 255 ? 2 : 1;
                    }
                    if (len > width)
                    {
                        width = len;
                    }
                }
                sheet.SetColumnWidth(c, Math.Min(60, width + 2) * 256);
            }
            using FileStream stream = new(path, FileMode.Create, FileAccess.Write);
            workbook.Write(stream);
        }

        private static void WriteCsv(string path, DataTable table)
        {
            StringBuilder builder = new();
            for (int c = 0; c < table.Columns.Count; c++)
            {
                if (c > 0)
                {
                    builder.Append(',');
                }
                builder.Append(Escape(table.Columns[c].ColumnName));
            }
            builder.Append("\r\n");
            foreach (DataRow row in table.Rows)
            {
                for (int c = 0; c < table.Columns.Count; c++)
                {
                    if (c > 0)
                    {
                        builder.Append(',');
                    }
                    object value = row[c];
                    builder.Append(Escape(value == null || value == DBNull.Value ? "" : Convert.ToString(value)));
                }
                builder.Append("\r\n");
            }
            File.WriteAllText(path, builder.ToString(), new UTF8Encoding(true));
        }

        private static string Escape(string text)
        {
            text ??= "";
            if (text.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0)
            {
                return "\"" + text.Replace("\"", "\"\"") + "\"";
            }
            return text;
        }
    }
}
