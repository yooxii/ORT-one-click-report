using NLog;
using NPOI.SS.UserModel;
using ORT一键报告.Models;
using ORT一键报告.Utils;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 预领导出范围（月排程 / ORT看板 页签上的「导出」下拉菜单）：
    /// 1) All：本月全部记录，不管搜索与筛选；
    /// 2) Current：当前表格里显示的所有记录（搜索、勾选筛选、列头筛选，月排程还含当前显示的日期列）；
    /// 3) Usable：过滤掉黑名单里的机种，只留可领用的；
    /// 4) Unusable：只看黑名单里包括的机种（不领用）。
    /// </summary>
    public enum PreIssueExportScope
    {
        /// <summary>本月全部</summary>
        All,

        /// <summary>当前表格里显示的</summary>
        Current,

        /// <summary>可领用（机种不在黑名单里）</summary>
        Usable,

        /// <summary>不领用（机种命中黑名单）</summary>
        Unusable
    }

    /// <summary>
    /// 月排程的导出行：一个「線別 + 機種」一行，<see cref="Quantities"/> 下标 = 日（1..31）。
    /// 与界面上的 <c>PreScheduleRow</c> 分开，导出服务不依赖界面层。
    /// </summary>
    public class PreScheduleExportRow
    {
        public string Line { get; set; }

        public string Model { get; set; }

        /// <summary>每天的数量（下标 = 日，未排班为 0）</summary>
        public int[] Quantities { get; set; } = new int[32];
    }

    /// <summary>
    /// 预领导出：把月排程（線別 / 機種 一行，列是日期）与 ORT 看板（A~O 共 15 列）
    /// 按选定范围写成 xlsx。只负责「取哪一批记录」与「怎么写成表」，
    /// 存盘路径、权限与提示都在视图模型里。
    /// </summary>
    public class PreIssueExportService
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();

        /// <summary>看板的 15 列（A~O）：表头与取值，与界面上的列一致；P 列及之后本来就不导入</summary>
        private static readonly (string Header, Func<OrtBoardRow, string> Value)[] BoardColumns =
        [
            ("日期", r => r.ReportDate),
            ("類別", r => r.Category),
            ("機種", r => r.Model),
            ("生產線別", r => r.Line),
            ("生產日期", r => r.ProduceDate),
            ("工令", r => r.JobNo),
            ("生產數量", r => r.Qty),
            ("生產時數", r => r.Hours),
            ("65報工否", r => r.Reported65),
            ("SIM87入庫否", r => r.Stocked87),
            ("收料日期", r => r.ReceiveDate),
            ("料號", r => r.PartNo),
            ("材料剩餘庫存", r => r.MaterialStock),
            ("測試結果", r => r.TestResult),
            ("SIM94禁止出貨", r => r.Forbidden94)
        ];

        /* ###############################  范围解析  ################################ */

        /// <summary>
        /// 菜单标记 → 导出范围（all / current / usable / unusable）。
        /// 认不出来返回 false，<paramref name="scope"/> 取默认的「全部」。
        /// </summary>
        public static bool TryParseScope(string tag, out PreIssueExportScope scope)
        {
            switch ((tag ?? "").Trim().ToLowerInvariant())
            {
                case "all":
                    scope = PreIssueExportScope.All;
                    return true;
                case "current":
                    scope = PreIssueExportScope.Current;
                    return true;
                case "usable":
                    scope = PreIssueExportScope.Usable;
                    return true;
                case "unusable":
                    scope = PreIssueExportScope.Unusable;
                    return true;
                default:
                    scope = PreIssueExportScope.All;
                    return false;
            }
        }

        /// <summary>范围的中文说法（文件名与提示用）</summary>
        public static string ScopeText(PreIssueExportScope scope) => scope switch
        {
            PreIssueExportScope.Current => "当前视图",
            PreIssueExportScope.Usable => "可领用",
            PreIssueExportScope.Unusable => "不领用",
            _ => "全部"
        };

        /// <summary>
        /// 按范围挑出看板要导出的行：
        /// 全部 / 可领用 / 不领用都从本月全部记录里挑，只有「当前」用表格里显示的那批（含搜索、勾选、排序）。
        /// </summary>
        public static List<OrtBoardRow> SelectBoardRows(IEnumerable<OrtBoardRow> all,
            IEnumerable<OrtBoardRow> visible, PreIssueExportScope scope)
        {
            List<OrtBoardRow> total = all?.ToList() ?? [];
            switch (scope)
            {
                case PreIssueExportScope.Current:
                    return visible?.ToList() ?? [];
                case PreIssueExportScope.Usable:
                    return total.Where(r => !r.Blacklisted).ToList();
                case PreIssueExportScope.Unusable:
                    return total.Where(r => r.Blacklisted).ToList();
                default:
                    return total;
            }
        }

        /// <summary>
        /// 按范围挑出月排程要导出的行：可领用 / 不领用只看机种是否命中黑名单（精确机种或正则），
        /// 「当前」仍用表格里显示的那批（含搜索与线别 / 机种列头筛选）。
        /// </summary>
        public static List<PreScheduleExportRow> SelectScheduleRows(IEnumerable<PreScheduleExportRow> all,
            IEnumerable<PreScheduleExportRow> visible, PreIssueExportScope scope, OrtBlacklistMatcher blacklist)
        {
            List<PreScheduleExportRow> total = all?.ToList() ?? [];
            switch (scope)
            {
                case PreIssueExportScope.Current:
                    return visible?.ToList() ?? [];
                case PreIssueExportScope.Usable:
                    return total.Where(r => blacklist == null || !blacklist.Matches(r.Model)).ToList();
                case PreIssueExportScope.Unusable:
                    return blacklist == null ? [] : total.Where(r => blacklist.Matches(r.Model)).ToList();
                default:
                    return total;
            }
        }

        /* ###############################  月排程  ################################ */

        /// <summary>
        /// 把月排程写成 xlsx：年月 / 線別 / 機種 + 指定的日列 + 合计。
        /// <paramref name="days"/> 是这次要导出的日（当前视图就是当前显示的那几列），合计只算这几列的和。
        /// 返回写出的数据行数。
        /// </summary>
        public int ExportSchedule(string path, string month, IReadOnlyList<PreScheduleExportRow> rows, IReadOnlyList<int> days)
        {
            List<int> columns = (days ?? []).Where(d => d >= 1 && d <= 31).Distinct().OrderBy(d => d).ToList();
            IWorkbook workbook = ExcelNpoi.Create();
            ISheet sheet = workbook.CreateSheet("月排程");

            int col = 1;
            ExcelNpoi.SetCell(sheet, 1, col++, "年月");
            ExcelNpoi.SetCell(sheet, 1, col++, "線別");
            ExcelNpoi.SetCell(sheet, 1, col++, "機種");
            foreach (int day in columns)
            {
                ExcelNpoi.SetCell(sheet, 1, col++, day.ToString(CultureInfo.InvariantCulture) + "日");
            }
            ExcelNpoi.SetCell(sheet, 1, col, "合计");
            int lastColumn = col;

            int rowIndex = 2;
            foreach (PreScheduleExportRow row in rows ?? [])
            {
                ExcelNpoi.SetCell(sheet, rowIndex, 1, month ?? "");
                ExcelNpoi.SetCell(sheet, rowIndex, 2, row.Line ?? "");
                ExcelNpoi.SetCell(sheet, rowIndex, 3, row.Model ?? "");
                col = 4;
                long sum = 0;
                foreach (int day in columns)
                {
                    int qty = row.Quantities != null && day < row.Quantities.Length ? row.Quantities[day] : 0;
                    if (qty != 0)
                    {
                        ExcelNpoi.SetCell(sheet, rowIndex, col, qty);
                    }
                    sum += qty;
                    col++;
                }
                ExcelNpoi.SetCell(sheet, rowIndex, col, sum);
                rowIndex++;
            }
            int count = rowIndex - 2;

            ExcelNpoi.ApplyStyle(sheet, 1, 1, 1, lastColumn, new ExcelNpoi.CellStyleSpec
            {
                Bold = true,
                Horizontal = HorizontalAlignment.Center,
                Vertical = VerticalAlignment.Center,
                Border = BorderStyle.Thin,
                FillRgb = [0xD9, 0xE2, 0xF3]
            });
            if (count > 0)
            {
                ExcelNpoi.ApplyStyle(sheet, 2, 1, rowIndex - 1, lastColumn, new ExcelNpoi.CellStyleSpec
                {
                    Horizontal = HorizontalAlignment.Center,
                    Vertical = VerticalAlignment.Center,
                    Border = BorderStyle.Thin
                });
            }
            ExcelNpoi.SetColumnWidth(sheet, 1, 9);
            ExcelNpoi.SetColumnWidth(sheet, 2, 8);
            ExcelNpoi.SetColumnWidth(sheet, 3, 20);
            ExcelNpoi.SetColumnWidth(sheet, lastColumn, 9);
            sheet.CreateFreezePane(3, 1);
            if (count + 1 > 1)
            {
                sheet.SetAutoFilter(new NPOI.SS.Util.CellRangeAddress(0, rowIndex - 1, 0, lastColumn - 1));
            }
            ExcelNpoi.Save(workbook, path);
            _logger.Info($"导出月排程: {path}（月份 {month}，{count} 行，日列 {columns.Count} 个）");
            return count;
        }

        /* ###############################  ORT 看板  ################################ */

        /// <summary>
        /// 把 ORT 看板写成 xlsx：表头与界面一致的 15 列（A~O），一行一条记录。
        /// 返回写出的数据行数。
        /// </summary>
        public int ExportBoard(string path, IReadOnlyList<OrtBoardRow> rows)
        {
            IWorkbook workbook = ExcelNpoi.Create();
            ISheet sheet = workbook.CreateSheet("ORT看板");

            for (int c = 0; c < BoardColumns.Length; c++)
            {
                ExcelNpoi.SetCell(sheet, 1, c + 1, BoardColumns[c].Header);
            }

            int rowIndex = 2;
            foreach (OrtBoardRow row in rows ?? [])
            {
                for (int c = 0; c < BoardColumns.Length; c++)
                {
                    ExcelNpoi.SetCell(sheet, rowIndex, c + 1, BoardColumns[c].Value(row) ?? "");
                }
                rowIndex++;
            }
            int count = rowIndex - 2;

            ExcelNpoi.ApplyStyle(sheet, 1, 1, 1, BoardColumns.Length, new ExcelNpoi.CellStyleSpec
            {
                Bold = true,
                Horizontal = HorizontalAlignment.Center,
                Vertical = VerticalAlignment.Center,
                Border = BorderStyle.Thin,
                FillRgb = [0xD9, 0xE2, 0xF3]
            });
            if (count > 0)
            {
                ExcelNpoi.ApplyStyle(sheet, 2, 1, rowIndex - 1, BoardColumns.Length, new ExcelNpoi.CellStyleSpec
                {
                    Vertical = VerticalAlignment.Center,
                    Border = BorderStyle.Thin
                });
            }
            for (int c = 1; c <= BoardColumns.Length; c++)
            {
                ExcelNpoi.SetColumnWidth(sheet, c, c <= 9 ? 12 : 14);
            }
            sheet.CreateFreezePane(0, 1);
            if (count + 1 > 1)
            {
                sheet.SetAutoFilter(new NPOI.SS.Util.CellRangeAddress(0, rowIndex - 1, 0, BoardColumns.Length - 1));
            }
            ExcelNpoi.Save(workbook, path);
            _logger.Info($"导出 ORT 看板: {path}（{count} 行）");
            return count;
        }
    }
}
