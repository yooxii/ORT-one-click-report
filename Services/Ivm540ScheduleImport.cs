using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 把小工令生產計劃查詢（C_IVI540_BL / 圖一的月排程表查詢）的結果
    /// 轉成预领·月排程的明細（PreScheduleItem）。只做純轉換，方便單元測試。
    /// 圖一欄位：YM（yyyyMM）、LINE_NO（線別）、DT（日 01..31）、PART_NO（機種）、QTY（數量）、BI_HRS。
    /// </summary>
    public static class Ivm540ScheduleMapper
    {
        /// <summary>月排程查詢一次取數的上限；一個月正常只有幾百筆，達到上限時視為不完整、不匯入</summary>
        public const int QueryLimit = 3000;

        /// <summary>來源名稱（寫進月排程的 SourceFile 與變動記錄）</summary>
        public static string BuildSourceName(string month)
        {
            return "SAP和BAP月排程查询(" + PreIssueService.MonthText(month) + ")";
        }

        /// <summary>把查詢結果轉成月排程明細；非選定月份、缺機種/日期不合法的列會跳過並計入 skipped</summary>
        public static List<PreScheduleItem> FromQuery(DataTable table, string month, string operatorName,
            string sourceName, DateTime now, out int skipped)
        {
            skipped = 0;
            string normalized = PreIssueService.NormalizeMonth(month);
            if (normalized == null)
            {
                throw new ArgumentException("月份格式不正確：" + month, nameof(month));
            }
            List<PreScheduleItem> items = new();
            if (table == null)
            {
                return items;
            }
            HashSet<string> keys = new(StringComparer.Ordinal);
            foreach (DataRow row in table.Rows)
            {
                string ym = PreIssueService.NormalizeMonth(Cell(row, "YM"));
                string model = (Cell(row, "PART_NO") ?? "").Trim();
                string line = (Cell(row, "LINE_NO") ?? "").Trim();
                string dtText = (Cell(row, "DT") ?? "").Trim();
                if (ym == null || ym != normalized || model.Length == 0 || line.Length == 0
                    || !int.TryParse(dtText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int day)
                    || day < 1 || day > 31)
                {
                    skipped++;
                    continue;
                }
                string qtyText = (Cell(row, "QTY") ?? "").Trim();
                int qty = 0;
                if (decimal.TryParse(qtyText, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal q))
                {
                    qty = q > int.MaxValue ? int.MaxValue : q < int.MinValue ? int.MinValue : (int)decimal.Truncate(q);
                }
                // 同一 線別+機種+日 只留一筆（與月排程矩陣一格一個機種/數量一致）
                string key = line + "|" + model + "|" + day;
                if (!keys.Add(key))
                {
                    skipped++;
                    continue;
                }
                items.Add(new PreScheduleItem
                {
                    Month = normalized,
                    Line = line,
                    Model = model,
                    Day = day,
                    Qty = qty,
                    RawText = model + "/" + qty,
                    SourceFile = sourceName,
                    ImportedAt = now,
                    ImportedBy = operatorName ?? "",
                });
            }
            return items;
        }

        private static string Cell(DataRow row, string column)
        {
            if (row == null || !row.Table.Columns.Contains(column))
            {
                return "";
            }
            object value = row[column];
            return value == null || value == DBNull.Value ? "" : Convert.ToString(value, CultureInfo.InvariantCulture).Trim();
        }
    }
}
