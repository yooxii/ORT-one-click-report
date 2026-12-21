using FreeSql;
using Newtonsoft.Json;
using NLog;
using NPOI.SS.UserModel;
using ORT一键报告.Models;
using ORT一键报告.Utils;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 预领（月排程 / ORT看板 / 准备领用）的数据服务：
    /// 三份数据按月归档，导入时先与库里该月的旧数据比对，把变动逐条写进「变动记录」，再整体替换该月数据；
    /// 旧月份不会被删除，任何时候都可以切回查看，也可以再次导入更新（同样会记录变动）。
    /// </summary>
    public class PreIssueService
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly DatabaseService _db;
        private readonly IPermissionService _permission;
        private readonly AppSettingsService _settings;

        /// <summary>一次导入最多逐条记录的变条数（超出只记摘要，避免首次导入刷出几千条）</summary>
        private const int MaxLoggedChanges = 300;

        /// <summary>同系列客户优先级的设置键（存在 app_settings 表里，多台电脑共用）</summary>
        public const string CustomerPrioritySettingKey = "preissue.customerPriority";

        public PreIssueService(DatabaseService db, IPermissionService permission, AppSettingsService settings)
        {
            _db = db;
            _permission = permission;
            _settings = settings;
        }

        /* ###############################  月份与读取  ################################ */

        /// <summary>当前月份（yyyyMM）</summary>
        public static string CurrentMonth => DateTime.Now.ToString("yyyyMM", CultureInfo.InvariantCulture);

        /// <summary>
        /// 归一化月份：接受 202611 / 2026-11 / 2026/11 / 2026年11月 / DateTime / Excel 日期
        /// </summary>
        public static string NormalizeMonth(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
            {
                return null;
            }
            string text = raw.Trim();
            Match m = Regex.Match(text, @"^(20\d{2})\D{0,2}(\d{1,2})");
            if (m.Success && int.TryParse(m.Groups[2].Value, out int month) && month >= 1 && month <= 12)
            {
                return m.Groups[1].Value + month.ToString("D2", CultureInfo.InvariantCulture);
            }
            if (text.Length == 6 && int.TryParse(text, out int yyyymm))
            {
                int mm = yyyymm % 100;
                return mm >= 1 && mm <= 12 ? text : null;
            }
            return null;
        }

        /// <summary>yyyyMM → 该月第一天（解析不出来返回 null）</summary>
        public static DateTime? MonthStart(string month)
        {
            string normalized = NormalizeMonth(month);
            if (normalized == null || normalized.Length != 6)
            {
                return null;
            }
            return DateTime.TryParseExact(normalized + "01", "yyyyMMdd", CultureInfo.InvariantCulture,
                DateTimeStyles.None, out DateTime date) ? date : null;
        }

        /// <summary>月份的可读文本（202611 → 2026/11），解析不出来原样返回</summary>
        public static string MonthText(string month)
        {
            string normalized = NormalizeMonth(month);
            return normalized == null || normalized.Length != 6
                ? month
                : normalized.Substring(0, 4) + "/" + normalized.Substring(4, 2);
        }

        /// <summary>
        /// 有数据的月份（三张表取并集，最新在前）；至少包含当前月
        /// </summary>
        public List<string> GetMonths()
        {
            HashSet<string> months = new(StringComparer.Ordinal) { CurrentMonth };
            try
            {
                foreach (string m in _db.FreeSql.Select<PreScheduleItem>().ToList(a => a.Month))
                {
                    if (NormalizeMonth(m) != null)
                    {
                        months.Add(NormalizeMonth(m));
                    }
                }
                foreach (string m in _db.FreeSql.Select<OrtBoardRow>().ToList(a => a.Month))
                {
                    if (NormalizeMonth(m) != null)
                    {
                        months.Add(NormalizeMonth(m));
                    }
                }
                foreach (string m in _db.FreeSql.Select<PreIssueRequisition>().ToList(a => a.Month))
                {
                    if (NormalizeMonth(m) != null)
                    {
                        months.Add(NormalizeMonth(m));
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"读取预领月份失败: {ex.Message}");
            }
            return months.OrderByDescending(m => m, StringComparer.Ordinal).ToList();
        }

        /// <summary>某月的月排程明细</summary>
        public List<PreScheduleItem> LoadSchedule(string month) =>
            _db.FreeSql.Select<PreScheduleItem>()
                .Where(a => a.Month == month)
                .OrderBy(a => a.Line).OrderBy(a => a.Day).ToList();

        /// <summary>某月的 ORT 看板（顺手标记哪些机种命中黑名单，界面据此提示）</summary>
        public List<OrtBoardRow> LoadBoard(string month)
        {
            List<OrtBoardRow> rows = _db.FreeSql.Select<OrtBoardRow>()
                .Where(a => a.Month == month)
                .OrderBy(a => a.ReportDate).ToList();
            OrtBlacklistMatcher blacklist = BuildBlacklistMatcher();
            if (blacklist.Count > 0)
            {
                foreach (OrtBoardRow row in rows)
                {
                    row.Blacklisted = blacklist.Matches(row.Model);
                }
            }
            return rows;
        }

        /// <summary>某月的准备领用</summary>
        public List<PreIssueRequisition> LoadRequisition(string month) =>
            _db.FreeSql.Select<PreIssueRequisition>()
                .Where(a => a.Month == month)
                .OrderBy(a => a.State).OrderBy(a => a.PartNo).ToList();

        /// <summary>黑名单全部机种</summary>
        public List<OrtBlacklistItem> LoadBlacklist() =>
            _db.FreeSql.Select<OrtBlacklistItem>().OrderBy(a => a.Model).ToList();

        /// <summary>
        /// 黑名单匹配器（精确机种 + 正则模式，忽略大小写）；正则写错的那条会被跳过并记日志。
        /// </summary>
        public OrtBlacklistMatcher BuildBlacklistMatcher() => OrtBlacklistMatcher.Create(LoadBlacklist());

        /// <summary>变动记录（按月份/来源筛选，最新在前）</summary>
        public List<PreIssueChangeLog> LoadChanges(string month, string source, int limit = 800)
        {
            ISelect<PreIssueChangeLog> select = _db.FreeSql.Select<PreIssueChangeLog>();
            if (!string.IsNullOrWhiteSpace(month))
            {
                select = select.Where(a => a.Month == month);
            }
            if (!string.IsNullOrWhiteSpace(source))
            {
                select = select.Where(a => a.Source == source);
            }
            return select.OrderByDescending(a => a.Id).Limit(limit).ToList();
        }

        /// <summary>某表最近一次导入时间（界面提示「多久没更新」用）</summary>
        public DateTime? LastImportAt(string source, string month)
        {
            try
            {
                return source switch
                {
                    PreIssueCodes.SourceSchedule => _db.FreeSql.Select<PreScheduleItem>()
                        .Where(a => a.Month == month).Max(a => a.ImportedAt),
                    PreIssueCodes.SourceBoard => _db.FreeSql.Select<OrtBoardRow>()
                        .Where(a => a.Month == month).Max(a => a.ImportedAt),
                    _ => _db.FreeSql.Select<PreIssueRequisition>()
                        .Where(a => a.Month == month).Max(a => a.UpdatedAt)
                };
            }
            catch
            {
                return null;
            }
        }

        /* ###############################  月排程导入  ################################ */

        /// <summary>
        /// 导入月排程（平铺矩阵：年月 / 線別 / 1日…31日，单元格「機種/數量」）。
        /// 先按表头形状校验并给预览，确认后才真正写库；写库前把该月旧数据存快照（可撤销）。
        /// </summary>
        public PreIssueImportResult ImportSchedule(string filePath)
        {
            PreIssueImportResult result = new() { File = Path.GetFileName(filePath), Source = PreIssueCodes.SourceSchedule };
            List<PreScheduleItem> parsed = ParseScheduleFile(filePath, out string error);
            if (parsed == null || parsed.Count == 0)
            {
                result.Success = false;
                result.Message = error ?? "没有读到排程数据";
                return result;
            }
            // 按月份分组落库（一个文件一般只有一个月）
            foreach (IGrouping<string, PreScheduleItem> group in parsed.GroupBy(a => a.Month))
            {
                ImportScheduleMonth(group.Key, group.ToList(), result);
            }
            return result;
        }

        /// <summary>导入前预览（不写库）：文件对不对、哪个月、多少条、会覆盖多少旧数据</summary>
        public PreIssueImportPreview PreviewSchedule(string filePath)
        {
            PreIssueImportPreview preview = new()
            {
                Source = PreIssueCodes.SourceSchedule,
                File = Path.GetFileName(filePath)
            };
            try
            {
                List<PreScheduleItem> parsed = ParseScheduleFile(filePath, out string error);
                if (parsed == null || parsed.Count == 0)
                {
                    preview.Success = false;
                    preview.Message = error ?? "没有读到排程数据";
                    return preview;
                }
                preview.Month = parsed[0].Month;
                preview.Items = parsed.Count;
                preview.Models = parsed.Select(i => i.Model).Distinct(StringComparer.OrdinalIgnoreCase).Count();
                preview.Existing = (int)_db.FreeSql.Select<PreScheduleItem>().Where(a => a.Month == preview.Month).Count();
                preview.Sample = string.Join("\n", parsed
                    .OrderBy(i => i.Line, StringComparer.OrdinalIgnoreCase).ThenBy(i => i.Day)
                    .Take(3)
                    .Select(i => $"  {i.Line}  {i.Day}日  {i.Model}/{i.Qty}"));
                return preview;
            }
            catch (Exception ex)
            {
                preview.Success = false;
                preview.Message = $"打不开这个文件：{ex.Message}";
                return preview;
            }
        }

        /// <summary>
        /// 匯入前預覽（不寫庫）：來源是 SAP和BAP 小工令月排程查詢（圖一）解析好的明細。
        /// 和 Excel 匯入共用同一套預覽文字與後續比對／變動記錄／快照。
        /// </summary>
        public PreIssueImportPreview PreviewScheduleItems(IList<PreScheduleItem> items, string month, string sourceName)
        {
            var preview = new PreIssueImportPreview
            {
                Source = PreIssueCodes.SourceSchedule,
                File = sourceName ?? "",
                Month = NormalizeMonth(month) ?? month,
            };
            try
            {
                string normalized = NormalizeMonth(month);
                if (normalized == null)
                {
                    preview.Success = false;
                    preview.Message = "月份格式不正確：" + month;
                    return preview;
                }
                List<PreScheduleItem> valid = (items ?? new List<PreScheduleItem>())
                    .Where(i => i != null && !string.IsNullOrWhiteSpace(i.Model))
                    .ToList();
                if (valid.Count == 0)
                {
                    preview.Success = false;
                    preview.Message = "沒有讀到月排程資料";
                    return preview;
                }
                preview.Items = valid.Count;
                preview.Models = valid.Select(i => i.Model.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).Count();
                preview.Existing = (int)_db.FreeSql.Select<PreScheduleItem>().Where(a => a.Month == normalized).Count();
                preview.Sample = string.Join("\n", valid
                    .OrderBy(i => i.Line, StringComparer.OrdinalIgnoreCase).ThenBy(i => i.Day)
                    .Take(3)
                    .Select(i => $"  {i.Line}  {i.Day}日  {i.Model}/{i.Qty}"));
                return preview;
            }
            catch (Exception ex)
            {
                preview.Success = false;
                preview.Message = $"讀取月排程失敗：{ex.Message}";
                return preview;
            }
        }

        /// <summary>
        /// 直接匯入已經解析好的月排程明細（SAP和BAP 小工令月排程查詢用）：
        /// 與 Excel 匯入完全同一套邏輯——比對舊資料、記錄變動、存快照（可撤銷）、整體替換該月。
        /// </summary>
        public PreIssueImportResult ImportScheduleItems(IList<PreScheduleItem> items, string month, string sourceName)
        {
            var result = new PreIssueImportResult
            {
                File = sourceName ?? "",
                Source = PreIssueCodes.SourceSchedule,
                Month = NormalizeMonth(month) ?? month,
            };
            string normalized = NormalizeMonth(month);
            if (normalized == null)
            {
                result.Success = false;
                result.Message = "月份格式不正確：" + month;
                return result;
            }
            DateTime now = DateTime.Now;
            string operatorName = _permission?.CurrentUser ?? "";
            List<PreScheduleItem> fresh = (items ?? new List<PreScheduleItem>())
                .Where(i => i != null && !string.IsNullOrWhiteSpace(i.Model) && i.Day >= 1 && i.Day <= 31)
                .Select(i => new PreScheduleItem
                {
                    Month = normalized,
                    Line = (i.Line ?? "").Trim(),
                    Model = (i.Model ?? "").Trim(),
                    Day = i.Day,
                    Qty = i.Qty,
                    RawText = string.IsNullOrWhiteSpace(i.RawText) ? i.Model.Trim() + "/" + i.Qty : i.RawText.Trim(),
                    SourceFile = sourceName,
                    ImportedAt = now,
                    ImportedBy = operatorName,
                })
                .ToList();
            if (fresh.Count == 0)
            {
                result.Success = false;
                result.Message = "沒有讀到月排程資料";
                return result;
            }
            ImportScheduleMonth(normalized, fresh, result);
            return result;
        }

        /// <summary>
        /// 解析月排程文件（不落库）。校验很严格：
        /// 表头必须是「年月 / 線別 / 1日…」、第 1 列每行都得是年月、单元格必须是「機種/數量」；
        /// 认出是开单数据或看板数据时直接给出「该去哪儿导」的提示。
        /// </summary>
        private List<PreScheduleItem> ParseScheduleFile(string filePath, out string error)
        {
            error = null;
            List<PreScheduleItem> items = [];
            IWorkbook workbook = ExcelNpoi.OpenAny(filePath);
            ISheet sheet = ExcelNpoi.SheetByName(workbook, "月排程") ?? ExcelNpoi.SheetAt(workbook, 0);
            if (sheet == null)
            {
                error = "文件里没有可读的工作表";
                return items;
            }
            int lastRow = ExcelNpoi.LastRow(sheet);
            int lastCol = ExcelNpoi.LastColumn(sheet);
            if (lastRow < 2 || lastCol < 3)
            {
                error = "排程表看起来是空的（需要表头 + 至少一行数据）";
                return items;
            }

            // 先认文件类型：开单数据 / 看板数据经常会误选到这里
            List<string> headerCells = [];
            for (int col = 1; col <= lastCol; col++)
            {
                headerCells.Add(ExcelNpoi.CellText(sheet, 1, col));
            }
            if (PreIssueValidation.LooksLikeVoucherExport(headerCells))
            {
                error = "这个文件是开单/领用数据（表头有 VCHNO / PART_NO / VCH_STATUS…），不是月排程。"
                    + "\n\n请到「准备领用」页签里点「导入开单数据」。";
                return items;
            }
            if (PreIssueValidation.LooksLikeOrtBoard(headerCells))
            {
                error = "这个文件是 ORT 看板数据（表头有 SIM87入庫否 / 收料日期…），不是月排程。"
                    + "\n\n请到「ORT看板」页签里点「导入更新」。";
                return items;
            }

            // 表头必须像排程表：年月 / 線別 / 1日…31日
            if (!PreIssueValidation.LooksLikeSchedule(headerCells, out string why))
            {
                error = $"第 1 行不像月排程的表头：{why}。"
                    + "\n\n月排程的表头应为「年月 | 線別 | 1日 | 2日 …」，单元格写「機種/數量」。";
                return items;
            }

            Dictionary<int, int> dayColumns = [];
            for (int col = 3; col <= lastCol; col++)
            {
                if (PreIssueValidation.IsDayHeader(ExcelNpoi.CellText(sheet, 1, col), out int day))
                {
                    dayColumns[col] = day;
                }
            }

            string operatorName = _permission?.CurrentUser;
            DateTime now = DateTime.Now;
            int badMonthRows = 0;
            string firstBadMonth = null;
            int cellCount = 0;
            int shapedCells = 0;
            for (int row = 2; row <= lastRow; row++)
            {
                string monthCell = ExcelNpoi.CellText(sheet, row, 1);
                string lineCell = ExcelNpoi.CellText(sheet, row, 2);
                if (string.IsNullOrWhiteSpace(monthCell) && string.IsNullOrWhiteSpace(lineCell))
                {
                    continue;
                }
                string month = NormalizeMonth(monthCell);
                if (month == null)
                {
                    badMonthRows++;
                    firstBadMonth ??= $"第 {row} 行是「{monthCell}」";
                    continue;
                }
                string line = string.IsNullOrWhiteSpace(lineCell) ? "" : lineCell.Trim();
                foreach (KeyValuePair<int, int> pair in dayColumns)
                {
                    string text = ExcelNpoi.CellText(sheet, row, pair.Key);
                    if (string.IsNullOrWhiteSpace(text))
                    {
                        continue;
                    }
                    cellCount++;
                    if (PreIssueValidation.LooksLikeModelQty(text))
                    {
                        shapedCells++;
                    }
                    (string model, int qty) = ParseModelQty(text);
                    items.Add(new PreScheduleItem
                    {
                        Month = month,
                        Line = line,
                        Model = model,
                        Day = pair.Value,
                        Qty = qty,
                        RawText = text.Trim(),
                        SourceFile = Path.GetFileName(filePath),
                        ImportedAt = now,
                        ImportedBy = operatorName
                    });
                }
            }

            if (badMonthRows > 0)
            {
                error = $"第 1 列（年月）有 {badMonthRows} 行认不出月份（{firstBadMonth}），这不像是月排程表。"
                    + "\n\n第一列每行都应写年月，例如 202611；请确认选对文件、页签在第 1 张表。";
                return [];
            }
            if (items.Count == 0)
            {
                error = "这个月排程表格子里没有任何「機種/數量」（一整张都是空的），没有东西可以导入。";
                return items;
            }
            // 单元格形状：绝大多数应是「機種/數量」
            if (cellCount > 0 && shapedCells * 100 / cellCount < 80)
            {
                error = $"表格内容不像排程：{cellCount} 个非空格子里只有 {shapedCells} 个是「機種/數量」的形状。"
                    + "\n\n请确认选的是「202611 工令排程」这类月排程表，而不是开单数据或别的汇总表。";
                return [];
            }
            return items;
        }
        /// <summary>把「機種/數量」拆成机种与数量（数量认不出时按 0 处理，原文保留在 RawText）</summary>
        public static (string Model, int Qty) ParseModelQty(string text)
        {
            string raw = (text ?? "").Trim();
            if (raw.Length == 0)
            {
                return ("", 0);
            }
            // 数量在最后一个 / 之后（机种本身不含 /，但为稳妥仍按最后一个取）
            int slash = raw.LastIndexOf('/');
            string model = slash > 0 ? raw.Substring(0, slash).Trim() : raw;
            int qty = 0;
            if (slash > 0)
            {
                string qtyText = raw.Substring(slash + 1).Trim().Replace(",", "").Replace("　", "");
                _ = int.TryParse(qtyText, NumberStyles.Any, CultureInfo.InvariantCulture, out qty);
            }
            return (model, qty);
        }

        /// <summary>从文件名里推月份（「202611 工令排程.xlsx」→ 202611）</summary>
        private static string MonthFromFileName(string filePath)
        {
            string name = Path.GetFileNameWithoutExtension(filePath ?? "");
            Match m = Regex.Match(name, @"(20\d{2})\D{0,2}(\d{1,2})");
            if (m.Success && int.TryParse(m.Groups[2].Value, out int month) && month >= 1 && month <= 12)
            {
                return m.Groups[1].Value + month.ToString("D2", CultureInfo.InvariantCulture);
            }
            return null;
        }

        /// <summary>某月的排程导入：比对 → 记录变动 → 整体替换该月数据</summary>
        private void ImportScheduleMonth(string month, List<PreScheduleItem> newItems, PreIssueImportResult result)
        {
            List<PreScheduleItem> oldItems = _db.FreeSql.Select<PreScheduleItem>().Where(a => a.Month == month).ToList();
            Dictionary<string, PreScheduleItem> oldMap = new(StringComparer.Ordinal);
            foreach (PreScheduleItem item in oldItems)
            {
                oldMap[ScheduleKey(item)] = item;
            }
            Dictionary<string, PreScheduleItem> newMap = new(StringComparer.Ordinal);
            foreach (PreScheduleItem item in newItems)
            {
                newMap[ScheduleKey(item)] = item;
            }

            int added = 0, removed = 0, changed = 0;
            List<PreIssueChangeLog> logs = [];
            int logged = 0;
            foreach (PreScheduleItem item in newItems.Where(i => !oldMap.ContainsKey(ScheduleKey(i))))
            {
                added++;
                if (logged++ < MaxLoggedChanges)
                {
                    logs.Add(Change(month, PreIssueCodes.SourceSchedule, PreIssueCodes.KindAdded, item.Model,
                        null, null, $"{item.Line} {item.Day}日 {item.RawText}", $"来自 {item.SourceFile}"));
                }
            }
            foreach (PreScheduleItem item in oldItems.Where(i => !newMap.ContainsKey(ScheduleKey(i))))
            {
                removed++;
                if (logged++ < MaxLoggedChanges)
                {
                    logs.Add(Change(month, PreIssueCodes.SourceSchedule, PreIssueCodes.KindRemoved, item.Model,
                        null, $"{item.Line} {item.Day}日 {item.RawText}", null, "新排程里已没有这个单元格"));
                }
            }
            foreach (PreScheduleItem item in newItems)
            {
                if (!oldMap.TryGetValue(ScheduleKey(item), out PreScheduleItem old) || old.Qty == item.Qty)
                {
                    continue;
                }
                changed++;
                if (logged++ < MaxLoggedChanges)
                {
                    logs.Add(Change(month, PreIssueCodes.SourceSchedule, PreIssueCodes.KindModified, item.Model,
                        "數量", $"{old.Line} {old.Day}日 {old.Qty}", $"{item.Line} {item.Day}日 {item.Qty}",
                        $"来自 {item.SourceFile}"));
                }
            }
            if (logged >= MaxLoggedChanges)
            {
                logs.Add(Change(month, PreIssueCodes.SourceSchedule, PreIssueCodes.KindImported, "",
                    null, null, null, $"变动较多，只登记了前 {MaxLoggedChanges} 条"));
            }

            SaveSnapshot(PreIssueCodes.SourceSchedule, month, result.File, oldItems);
            _db.FreeSql.Delete<PreScheduleItem>().Where(a => a.Month == month).ExecuteAffrows();
            _db.FreeSql.Insert(newItems).ExecuteAffrows();
            result.Added += added;
            result.Removed += removed;
            result.Changed += changed;
            result.Month ??= month;
            WriteLogs(logs, month, PreIssueCodes.SourceSchedule, added, removed, changed, result);
        }

        private static string ScheduleKey(PreScheduleItem item) =>
            $"{item.Line?.Trim()}|{item.Model?.Trim()}|{item.Day}";

        /* ###############################  ORT 看板导入  ################################ */

        /// <summary>
        /// 导入 ORT 看板原始数据：第 1 行不要、**第 2 行当表头**、数据从第 3 行起；
        /// 只取 A~O 共 15 列（P 列及之后是人工加的列，不导入）。
        /// 更新时重点比对「SIM87入庫否」：N → Y 的行就是本次可以领用的机种，记录变动并推进到准备领用。
        /// </summary>
        public PreIssueImportResult ImportBoard(string filePath)
        {
            PreIssueImportResult result = new() { File = Path.GetFileName(filePath), Source = PreIssueCodes.SourceBoard };
            List<OrtBoardRow> parsed = ParseBoardFile(filePath, out string error);
            if (parsed == null || parsed.Count == 0)
            {
                result.Success = false;
                result.Message = error ?? "没有读到看板数据";
                return result;
            }
            foreach (IGrouping<string, OrtBoardRow> group in parsed.GroupBy(a => a.Month))
            {
                ImportBoardMonth(group.Key, group.ToList(), result);
            }
            return result;
        }

        /// <summary>
        /// 用已经解析好的看板行入库（「从平台获取」用）：
        /// 与 Excel 导入完全同一条入库/比对/变动记录逻辑，只是数据来源换成了平台接口。
        /// </summary>
        public PreIssueImportResult ImportBoardRows(IList<OrtBoardRow> rows, string sourceName)
        {
            PreIssueImportResult result = new()
            {
                File = string.IsNullOrWhiteSpace(sourceName) ? "平台取数" : sourceName,
                Source = PreIssueCodes.SourceBoard
            };
            if (rows == null || rows.Count == 0)
            {
                result.Success = false;
                result.Message = "没有读到看板数据";
                return result;
            }
            foreach (IGrouping<string, OrtBoardRow> group in rows.GroupBy(a => a.Month))
            {
                ImportBoardMonth(group.Key, group.ToList(), result);
            }
            return result;
        }

        /// <summary>导入前预览（不写库）：文件对不对、哪些月份、多少行、会覆盖多少旧数据</summary>
        public PreIssueImportPreview PreviewBoard(string filePath)
        {
            PreIssueImportPreview preview = new()
            {
                Source = PreIssueCodes.SourceBoard,
                File = Path.GetFileName(filePath)
            };
            try
            {
                List<OrtBoardRow> parsed = ParseBoardFile(filePath, out string error);
                if (parsed == null || parsed.Count == 0)
                {
                    preview.Success = false;
                    preview.Message = error ?? "没有读到看板数据";
                    return preview;
                }
                List<string> months = parsed.Select(r => r.Month).Distinct().OrderBy(m => m, StringComparer.Ordinal).ToList();
                preview.Month = months.FirstOrDefault();
                preview.Items = parsed.Count;
                preview.Models = parsed.Select(r => r.Model).Where(m => !string.IsNullOrWhiteSpace(m))
                    .Distinct(StringComparer.OrdinalIgnoreCase).Count();
                preview.Existing = months.Sum(m => (int)_db.FreeSql.Select<OrtBoardRow>().Where(a => a.Month == m).Count());
                int stocked = parsed.Count(r => PreIssueCodes.IsYes(r.Stocked87));
                string monthText = months.Count > 1
                    ? string.Join("、", months.Select(m => PreIssueService.MonthText(m)))
                    : PreIssueService.MonthText(preview.Month);
                preview.Sample = $"  {monthText}：{parsed.Count} 行，其中 SIM87入庫否 = Y 的 {stocked} 行"
                    + "\n" + string.Join("\n", parsed.Take(2).Select(r =>
                        $"  {r.ReportDate}  {r.Model}  {r.JobNo}  SIM87={r.Stocked87}"));
                return preview;
            }
            catch (Exception ex)
            {
                preview.Success = false;
                preview.Message = $"打不开这个文件：{ex.Message}";
                return preview;
            }
        }

        private List<OrtBoardRow> ParseBoardFile(string filePath, out string error)
        {
            error = null;
            List<OrtBoardRow> rows = [];
            IWorkbook workbook = ExcelNpoi.OpenAny(filePath);
            ISheet sheet = ExcelNpoi.SheetByName(workbook, "ORT看板") ?? ExcelNpoi.SheetAt(workbook, 0);
            if (sheet == null)
            {
                error = "文件里没有可读的工作表";
                return rows;
            }
            int lastRow = ExcelNpoi.LastRow(sheet);
            int lastCol = Math.Min(ExcelNpoi.LastColumn(sheet), 15);
            if (lastRow < 2)
            {
                error = "看板数据看起来是空的（原表第 2 行是表头，第 3 行起才是数据）";
                return rows;
            }

            // 先认文件类型：开单数据和月排程都可能被误选到这里
            List<string> firstCells = [];
            for (int col = 1; col <= lastCol; col++)
            {
                firstCells.Add(ExcelNpoi.CellText(sheet, 1, col));
            }
            if (PreIssueValidation.LooksLikeVoucherExport(firstCells))
            {
                error = "这个文件是开单/领用数据（表头有 VCHNO / PART_NO / VCH_STATUS…），不是 ORT 看板。"
                    + "\n\n请到「准备领用」页签里点「导入开单数据」。";
                return rows;
            }
            if (PreIssueValidation.LooksLikeSchedule(firstCells, out _))
            {
                error = "这个文件是月排程（表头是 年月 / 線別 / 1日…），不是 ORT 看板。"
                    + "\n\n请到「月排程」页签里点「导入更新」。";
                return rows;
            }

            // 表头在第 2 行（原始导出的第 1 行是不要的）；万一拿到的是已经剪掉第一行的表，第 1 行就是表头，也认
            int headerRow = FindBoardHeaderRow(sheet, lastRow, lastCol);
            if (headerRow == 0)
            {
                error = "没找到看板表头（應有 日期/類別/機種/生產線別/生產日期/工令…），请确认是看板的原始导出数据";
                return rows;
            }
            Dictionary<string, int> map = [];
            for (int col = 1; col <= lastCol; col++)
            {
                string header = (ExcelNpoi.CellText(sheet, headerRow, col) ?? "").Trim();
                if (header.Length > 0 && !map.ContainsKey(header))
                {
                    map[header] = col;
                }
            }

            string operatorName = _permission?.CurrentUser;
            DateTime now = DateTime.Now;
            for (int row = headerRow + 1; row <= lastRow; row++)
            {
                string reportDate = Text(sheet, row, map, "日期");
                string model = Text(sheet, row, map, "機種", "机种");
                string jobNo = Text(sheet, row, map, "工令");
                if (string.IsNullOrWhiteSpace(model) && string.IsNullOrWhiteSpace(jobNo))
                {
                    continue;
                }
                string month = MonthFromYmd(reportDate) ?? MonthFromYmd(Text(sheet, row, map, "生產日期", "生产日期"));
                if (month == null)
                {
                    continue;
                }
                rows.Add(new OrtBoardRow
                {
                    Month = month,
                    ReportDate = reportDate,
                    Category = Text(sheet, row, map, "類別", "类别"),
                    Model = model,
                    Line = Text(sheet, row, map, "生產線別", "生产线别"),
                    ProduceDate = Text(sheet, row, map, "生產日期", "生产日期"),
                    JobNo = jobNo,
                    Qty = Text(sheet, row, map, "生產數量", "生产数量"),
                    Hours = Text(sheet, row, map, "生產時數", "生产时数"),
                    Reported65 = Text(sheet, row, map, "65報工否", "65报工否"),
                    Stocked87 = Text(sheet, row, map, "SIM87入庫否", "SIM87入库否"),
                    ReceiveDate = Text(sheet, row, map, "收料日期"),
                    PartNo = Text(sheet, row, map, "料號", "料号"),
                    MaterialStock = Text(sheet, row, map, "材料剩餘庫存", "材料剩余库存"),
                    TestResult = Text(sheet, row, map, "測試結果", "测试结果"),
                    Forbidden94 = Text(sheet, row, map, "SIM94禁止出貨", "SIM94禁止出货"),
                    ImportedAt = now,
                    ImportedBy = operatorName
                });
            }
            return rows;
        }

        /// <summary>
        /// 找看板表头行：优先第 2 行（原始导出的写法），其次第 1 行（已经剪掉第一行的表）。
        /// 判定标准是这一行里能认出的看板列名够多（>=4 个），避免把标题行当表头。
        /// </summary>
        private static int FindBoardHeaderRow(ISheet sheet, int lastRow, int lastCol)
        {
            string[] known =
            [
                "日期", "類別", "类别", "機種", "机种", "生產線別", "生产线别", "生產日期", "生产日期",
                "工令", "生產數量", "生产数量", "生產時數", "生产时数", "65報工否", "65报工否",
                "SIM87入庫否", "SIM87入库否", "料號", "料号", "測試結果", "测试结果"
            ];
            int[] candidates = [2, 1, 3];
            foreach (int row in candidates)
            {
                if (row > lastRow)
                {
                    continue;
                }
                int hits = 0;
                bool hasModel = false;
                for (int col = 1; col <= lastCol; col++)
                {
                    string header = (ExcelNpoi.CellText(sheet, row, col) ?? "").Trim();
                    if (header.Length == 0)
                    {
                        continue;
                    }
                    if (header == "機種" || header == "机种")
                    {
                        hasModel = true;
                    }
                    if (Array.IndexOf(known, header) >= 0)
                    {
                        hits++;
                    }
                }
                if (hasModel && hits >= 4)
                {
                    return row;
                }
            }
            return 0;
        }

        private static string Text(ISheet sheet, int row, Dictionary<string, int> map, params string[] headers)
        {
            foreach (string header in headers)
            {
                if (map.TryGetValue(header, out int col))
                {
                    string text = ExcelNpoi.CellText(sheet, row, col);
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        return text.Trim();
                    }
                }
            }
            return null;
        }

        /// <summary>yyyymmdd（或 yyyy/m/d、Excel 日期）→ yyyyMM</summary>
        public static string MonthFromYmd(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return null;
            }
            Match m = Regex.Match(text.Trim(), @"^(20\d{2})(\d{2})(\d{2})");
            if (m.Success)
            {
                return m.Groups[1].Value + m.Groups[2].Value;
            }
            m = Regex.Match(text.Trim(), @"^(20\d{2})\D{1,2}(\d{1,2})\D{1,2}\d{1,2}");
            if (m.Success && int.TryParse(m.Groups[2].Value, out int month) && month >= 1 && month <= 12)
            {
                return m.Groups[1].Value + month.ToString("D2", CultureInfo.InvariantCulture);
            }
            return null;
        }

        private void ImportBoardMonth(string month, List<OrtBoardRow> newRows, PreIssueImportResult result)
        {
            List<OrtBoardRow> oldRows = _db.FreeSql.Select<OrtBoardRow>().Where(a => a.Month == month).ToList();
            Dictionary<string, OrtBoardRow> oldMap = new(StringComparer.OrdinalIgnoreCase);
            foreach (OrtBoardRow row in oldRows)
            {
                oldMap[row.MatchKey] = row;
            }

            int added = 0, removed = 0, changed = 0, stocked = 0;
            List<PreIssueChangeLog> logs = [];
            List<OrtBoardRow> addedRows = [];
            HashSet<string> stockedKeys = new(StringComparer.OrdinalIgnoreCase);
            int logged = 0;

            foreach (OrtBoardRow row in newRows)
            {
                if (!oldMap.TryGetValue(row.MatchKey, out OrtBoardRow old))
                {
                    added++;
                    addedRows.Add(row);
                    if (logged++ < MaxLoggedChanges)
                    {
                        logs.Add(Change(month, PreIssueCodes.SourceBoard, PreIssueCodes.KindAdded, row.Model,
                            null, null, $"{row.JobNo} {row.ReportDate} SIM87={row.Stocked87}", $"来自 {result.File}"));
                    }
                    if (PreIssueCodes.IsYes(row.Stocked87))
                    {
                        stockedKeys.Add(row.MatchKey);
                    }
                    continue;
                }
                row.HasRequisition = old.HasRequisition;
                foreach ((string Field, string OldValue, string NewValue) diff in DiffBoardRow(old, row))
                {
                    changed++;
                    if (logged++ < MaxLoggedChanges)
                    {
                        string kind = diff.Field == "SIM87入庫否" ? PreIssueCodes.KindStocked : PreIssueCodes.KindModified;
                        logs.Add(Change(month, PreIssueCodes.SourceBoard, kind, row.Model,
                            diff.Field, diff.OldValue, diff.NewValue, $"工令 {row.JobNo}"));
                    }
                    if (diff.Field == "SIM87入庫否" && PreIssueCodes.IsYes(diff.NewValue))
                    {
                        stockedKeys.Add(row.MatchKey);
                    }
                }
            }
            HashSet<string> newKeys = new(newRows.Select(r => r.MatchKey), StringComparer.OrdinalIgnoreCase);
            foreach (OrtBoardRow old in oldRows.Where(r => !newKeys.Contains(r.MatchKey)))
            {
                removed++;
                if (logged++ < MaxLoggedChanges)
                {
                    logs.Add(Change(month, PreIssueCodes.SourceBoard, PreIssueCodes.KindRemoved, old.Model,
                        null, $"{old.JobNo} {old.ReportDate}", null, "新看板里已没有这个工令"));
                }
            }
            if (logged >= MaxLoggedChanges)
            {
                logs.Add(Change(month, PreIssueCodes.SourceBoard, PreIssueCodes.KindImported, "",
                    null, null, null, $"变动较多，只登记了前 {MaxLoggedChanges} 条"));
            }

            // 入库（SIM87 = Y）的机种推进到准备领用：
            // 同一个系列（前 6 位相同）只需要开一张单，按客户优先级挑一个机种，其它同系列的不再生成；
            // 黑名单（含正则）里的不推；这个月已经有记录（待开单或已开单）的系列也不推。
            OrtBlacklistMatcher blacklist = BuildBlacklistMatcher();
            PreIssueSeriesPriority priority = BuildSeriesPriority();
            List<PreIssueRequisition> existingReqs = _db.FreeSql.Select<PreIssueRequisition>().Where(a => a.Month == month).ToList();
            HashSet<string> existingModels = new(
                existingReqs.Where(a => !string.IsNullOrWhiteSpace(a.PartNo)).Select(a => a.PartNo.Trim()),
                StringComparer.OrdinalIgnoreCase);
            HashSet<string> coveredSeries = new(
                existingReqs.Where(a => !string.IsNullOrWhiteSpace(a.PartNo)).Select(a => priority.SeriesKey(a.PartNo)),
                StringComparer.OrdinalIgnoreCase);

            // 第一遍：先把候选机种按系列归堆（同一机种多行只取第一条 = 工令取第一条）
            Dictionary<string, List<OrtBoardRow>> candidates = new(StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<string, OrtBoardRow> group in newRows
                .Where(r => PreIssueCodes.IsYes(r.Stocked87) && !string.IsNullOrWhiteSpace(r.Model))
                .GroupBy(r => r.Model.Trim(), StringComparer.OrdinalIgnoreCase))
            {
                string model = group.Key;
                if (stockedKeys.Contains(group.First().MatchKey))
                {
                    stocked++;
                }
                if (blacklist.Matches(model) || existingModels.Contains(model))
                {
                    continue;
                }
                string series = priority.SeriesKey(model);
                if (coveredSeries.Contains(series))
                {
                    continue;
                }
                if (!candidates.TryGetValue(series, out List<OrtBoardRow> list))
                {
                    candidates[series] = list = [];
                }
                list.Add(group.First());
            }

            // 第二遍：每个系列只留下优先级最高的那个机种
            Dictionary<string, OrtBoardRow> willCreate = new(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, List<OrtBoardRow>> pair in candidates)
            {
                string picked = priority.PickRepresentative(pair.Value.Select(r => r.Model));
                OrtBoardRow row = pair.Value.FirstOrDefault(r => string.Equals(r.Model.Trim(), picked, StringComparison.OrdinalIgnoreCase));
                if (row == null)
                {
                    continue;
                }
                willCreate[row.Model.Trim()] = row;
                coveredSeries.Add(pair.Key);
            }

            // 看板行打「已转待开单」标记（含以前就转过的、以及同系列已经转过的那几个）
            foreach (OrtBoardRow row in newRows)
            {
                if (!string.IsNullOrWhiteSpace(row.Model))
                {
                    row.HasRequisition = coveredSeries.Contains(priority.SeriesKey(row.Model.Trim()));
                }
            }

            // 整体替换该月看板（只存 A~O 共 15 列）
            SaveSnapshot(PreIssueCodes.SourceBoard, month, result.File, oldRows);
            _db.FreeSql.Delete<OrtBoardRow>().Where(a => a.Month == month).ExecuteAffrows();
            _db.FreeSql.Insert(newRows).ExecuteAffrows();

            // 第三遍：真正生成待开单
            DateTime now = DateTime.Now;
            foreach (KeyValuePair<string, OrtBoardRow> pair in willCreate)
            {
                OrtBoardRow row = pair.Value;
                _db.FreeSql.Insert(new PreIssueRequisition
                {
                    Month = month,
                    PartNo = pair.Key,
                    JobNo = row.JobNo,
                    State = PreIssueCodes.PendingState,
                    CreatedAt = now,
                    CreatedBy = _permission?.CurrentUser,
                    UpdatedAt = now
                }).ExecuteAffrows();
                existingModels.Add(pair.Key);
                result.PendingCreated++;
                logs.Add(Change(month, PreIssueCodes.SourceRequisition, PreIssueCodes.KindStocked, pair.Key,
                    "SIM87入庫否", "N", "Y", $"看板入库自动转待开单（工令 {row.JobNo}）"));
            }

            // 看板里「類別 = EMI」的新增行记进借用表
            result.BorrowCreated += RecordBorrowItems(month, addedRows, result.File, logs, ref logged);

            result.Stocked += stocked;
            result.Added += added;
            result.Removed += removed;
            result.Changed += changed;
            result.Month ??= month;
            WriteLogs(logs, month, PreIssueCodes.SourceBoard, added, removed, changed, result);
        }

        /// <summary>看板行的逐列比对（只比 A~O 这 15 列）</summary>
        private static IEnumerable<(string Field, string OldValue, string NewValue)> DiffBoardRow(OrtBoardRow old, OrtBoardRow now)
        {
            foreach ((string field, string a, string b) in new (string, string, string)[]
            {
                ("日期", old.ReportDate, now.ReportDate),
                ("類別", old.Category, now.Category),
                ("機種", old.Model, now.Model),
                ("生產線別", old.Line, now.Line),
                ("生產日期", old.ProduceDate, now.ProduceDate),
                ("工令", old.JobNo, now.JobNo),
                ("生產數量", old.Qty, now.Qty),
                ("生產時數", old.Hours, now.Hours),
                ("65報工否", old.Reported65, now.Reported65),
                ("SIM87入庫否", old.Stocked87, now.Stocked87),
                ("收料日期", old.ReceiveDate, now.ReceiveDate),
                ("料號", old.PartNo, now.PartNo),
                ("材料剩餘庫存", old.MaterialStock, now.MaterialStock),
                ("測試結果", old.TestResult, now.TestResult),
                ("SIM94禁止出貨", old.Forbidden94, now.Forbidden94)
            })
            {
                if (!string.Equals(Norm(a), Norm(b), StringComparison.Ordinal))
                {
                    yield return (field, a, b);
                }
            }
        }

        private static string Norm(string s) => string.IsNullOrWhiteSpace(s) ? "" : s.Trim();

        /* ###############################  导入快照 / 撤销 / 清除  ################################ */

        /// <summary>每个「月份 + 来源」保留的快照份数</summary>
        private const int SnapshotKeep = 5;

        /// <summary>
        /// 整体替换某月数据之前，把被替换掉的旧数据整份存一份快照（JSON），
        /// 导错了可以一键还原；每个「月份 + 来源」只留最近几份。
        /// </summary>
        private void SaveSnapshot<T>(string source, string month, string file, List<T> rows)
        {
            if (rows == null)
            {
                return;
            }
            try
            {
                _db.FreeSql.Insert(new PreIssueImportSnapshot
                {
                    Month = month,
                    Source = source,
                    File = file,
                    ItemCount = rows.Count,
                    RowsJson = JsonConvert.SerializeObject(rows),
                    Operator = _permission?.CurrentUser,
                    CreatedAt = DateTime.Now
                }).ExecuteAffrows();
                List<long> ids = _db.FreeSql.Select<PreIssueImportSnapshot>()
                    .Where(a => a.Source == source && a.Month == month)
                    .OrderByDescending(a => a.Id)
                    .ToList(a => a.Id);
                foreach (long oldId in ids.Skip(SnapshotKeep))
                {
                    _db.FreeSql.Delete<PreIssueImportSnapshot>().Where(a => a.Id == oldId).ExecuteAffrows();
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"保存导入快照失败（不影响本次导入）: {ex.Message}");
            }
        }

        /// <summary>当前「月份 + 来源」有没有可撤销的导入快照（界面提示用）</summary>
        public bool HasUndoableImport(string source, string month)
        {
            try
            {
                return _db.FreeSql.Select<PreIssueImportSnapshot>()
                    .Where(a => a.Source == source && a.Month == month).Count() > 0;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 撤销上次导入：把该月数据还原成上次导入之前的样子（取最近一份快照），并记一条变动。
        /// </summary>
        public PreIssueImportResult UndoImport(string source, string month)
        {
            PreIssueImportResult result = new() { Source = source, Month = month, File = "-" };
            try
            {
                PreIssueImportSnapshot snapshot = _db.FreeSql.Select<PreIssueImportSnapshot>()
                    .Where(a => a.Source == source && a.Month == month)
                    .OrderByDescending(a => a.Id)
                    .First();
                if (snapshot == null)
                {
                    result.Success = false;
                    result.Message = $"{PreIssueService.MonthText(month)} 的{source}没有可撤销的导入记录（只记录整体替换型导入的快照）";
                    return result;
                }
                int before = 0;
                if (source == PreIssueCodes.SourceSchedule)
                {
                    before = (int)_db.FreeSql.Select<PreScheduleItem>().Where(a => a.Month == month).Count();
                    List<PreScheduleItem> rows = JsonConvert.DeserializeObject<List<PreScheduleItem>>(snapshot.RowsJson ?? "[]") ?? [];
                    foreach (PreScheduleItem row in rows)
                    {
                        row.Id = 0;
                    }
                    _db.FreeSql.Delete<PreScheduleItem>().Where(a => a.Month == month).ExecuteAffrows();
                    if (rows.Count > 0)
                    {
                        _db.FreeSql.Insert(rows).ExecuteAffrows();
                    }
                    result.Added = rows.Count;
                }
                else if (source == PreIssueCodes.SourceBoard)
                {
                    before = (int)_db.FreeSql.Select<OrtBoardRow>().Where(a => a.Month == month).Count();
                    List<OrtBoardRow> rows = JsonConvert.DeserializeObject<List<OrtBoardRow>>(snapshot.RowsJson ?? "[]") ?? [];
                    foreach (OrtBoardRow row in rows)
                    {
                        row.Id = 0;
                    }
                    _db.FreeSql.Delete<OrtBoardRow>().Where(a => a.Month == month).ExecuteAffrows();
                    if (rows.Count > 0)
                    {
                        _db.FreeSql.Insert(rows).ExecuteAffrows();
                    }
                    result.Added = rows.Count;
                }
                else
                {
                    result.Success = false;
                    result.Message = $"「{source}」不支持撤销（只有月排程 / ORT看板整体替换型导入才留快照）";
                    return result;
                }
                result.Removed = before;
                _db.FreeSql.Delete<PreIssueImportSnapshot>().Where(a => a.Id == snapshot.Id).ExecuteAffrows();
                _db.FreeSql.Insert(new PreIssueChangeLog
                {
                    Month = month,
                    Source = source,
                    Kind = PreIssueCodes.KindUndo,
                    Target = snapshot.File,
                    OldValue = before.ToString(CultureInfo.InvariantCulture),
                    NewValue = result.Added.ToString(CultureInfo.InvariantCulture),
                    Note = $"撤销导入「{snapshot.File}」，还原为导入前的 {result.Added} 条",
                    Operator = _permission?.CurrentUser,
                    CreatedAt = DateTime.Now
                }).ExecuteAffrows();
                result.Message = $"已撤销导入「{snapshot.File}」：{PreIssueService.MonthText(month)} 的{source}还原成导入前的 {result.Added} 条（原来是 {before} 条）";
                _logger.Info(result.Message);
                return result;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, $"撤销导入失败（{source} {month}）");
                result.Success = false;
                result.Message = "撤销失败：" + ex.Message;
                return result;
            }
        }

        /// <summary>
        /// 清空某个月的整份数据（月排程 / ORT看板），用于导错了又没法撤销的情况；
        /// 清除动作本身记进变动记录。
        /// </summary>
        public PreIssueImportResult ClearMonth(string source, string month)
        {
            PreIssueImportResult result = new() { Source = source, Month = month, File = "-" };
            try
            {
                int before;
                if (source == PreIssueCodes.SourceSchedule)
                {
                    before = _db.FreeSql.Delete<PreScheduleItem>().Where(a => a.Month == month).ExecuteAffrows();
                }
                else if (source == PreIssueCodes.SourceBoard)
                {
                    before = _db.FreeSql.Delete<OrtBoardRow>().Where(a => a.Month == month).ExecuteAffrows();
                }
                else
                {
                    result.Success = false;
                    result.Message = $"「{source}」不支持整月清除";
                    return result;
                }
                result.Removed = before;
                _db.FreeSql.Insert(new PreIssueChangeLog
                {
                    Month = month,
                    Source = source,
                    Kind = PreIssueCodes.KindCleared,
                    Target = PreIssueService.MonthText(month),
                    OldValue = before.ToString(CultureInfo.InvariantCulture),
                    Note = $"清除 {PreIssueService.MonthText(month)} 的{source}全部数据（{before} 条）",
                    Operator = _permission?.CurrentUser,
                    CreatedAt = DateTime.Now
                }).ExecuteAffrows();
                result.Message = $"已清除 {PreIssueService.MonthText(month)} 的{source}：{before} 条";
                _logger.Warn(result.Message);
                return result;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, $"清除月份数据失败（{source} {month}）");
                result.Success = false;
                result.Message = "清除失败：" + ex.Message;
                return result;
            }
        }
        /* ###############################  准备领用导入  ################################ */

        /// <summary>
        /// 导入开单数据（如 11.XLS，实际是 xlsx 格式）：只要 ORT 领用表的 10 列
        /// （VCHNO / WARE_CODE / TR_CODE / PART_NO / REQ_QTY / IVER_ID / VCH_STATUS / ISSUE_DEPT / CLOSE_CODE / PC），
        /// 多余列全部丢弃。再次导入时同步变动，VCH_STATUS、CLOSE_CODE 两列的变化会重点记录。
        /// </summary>
        public PreIssueImportResult ImportRequisition(string filePath, string defaultMonth)
        {
            PreIssueImportResult result = new() { File = Path.GetFileName(filePath), Source = PreIssueCodes.SourceRequisition };
            List<Dictionary<string, string>> rows = ParseRequisitionFile(filePath, out string error);
            if (rows == null || rows.Count == 0)
            {
                result.Success = false;
                result.Message = error ?? "没有读到开单数据";
                return result;
            }
            string operatorName = _permission?.CurrentUser;
            DateTime now = DateTime.Now;
            List<PreIssueChangeLog> logs = [];
            int logged = 0;

            // 已有记录：按单号、再按「月份 + 机种」索引
            List<PreIssueRequisition> all = _db.FreeSql.Select<PreIssueRequisition>().ToList();
            Dictionary<string, PreIssueRequisition> byVchno = new(StringComparer.OrdinalIgnoreCase);
            foreach (PreIssueRequisition r in all.Where(r => !string.IsNullOrWhiteSpace(r.Vchno)))
            {
                byVchno[r.Vchno.Trim()] = r;
            }
            // 待开单按「月份 + 机种」索引：同一个机种在不同月份各有一条待开单，不能串
            Dictionary<string, PreIssueRequisition> byPendingPart = new(StringComparer.OrdinalIgnoreCase);
            foreach (PreIssueRequisition r in all.Where(r => PreIssueCodes.IsPendingState(r.State) && !string.IsNullOrWhiteSpace(r.PartNo)))
            {
                byPendingPart[(r.Month ?? "") + "|" + r.PartNo.Trim()] = r;
            }

            foreach (Dictionary<string, string> row in rows)
            {
                string vchno = Value(row, "VCHNO");
                string partNo = Value(row, "PART_NO");
                if (string.IsNullOrWhiteSpace(vchno) && string.IsNullOrWhiteSpace(partNo))
                {
                    continue;
                }
                string month = MonthFromVchno(vchno) ?? NormalizeMonth(defaultMonth) ?? CurrentMonth;

                PreIssueRequisition target = null;
                if (!string.IsNullOrWhiteSpace(vchno) && byVchno.TryGetValue(vchno, out PreIssueRequisition hit))
                {
                    target = hit;
                }
                else
                {
                    target = FindPending(byPendingPart, month, partNo);
                }

                if (target == null)
                {
                    target = new PreIssueRequisition
                    {
                        Month = month,
                        State = PreIssueCodes.OpenedState,
                        CreatedAt = now,
                        CreatedBy = operatorName
                    };
                    ApplyRequisitionFields(target, row);
                    target.UpdatedAt = now;
                    target.UpdatedBy = operatorName;
                    _db.FreeSql.Insert(target).ExecuteAffrows();
                    result.Added++;
                    if (logged++ < MaxLoggedChanges)
                    {
                        logs.Add(Change(month, PreIssueCodes.SourceRequisition, PreIssueCodes.KindAdded, partNo,
                            null, null, vchno, "开单数据新增"));
                    }
                    if (!string.IsNullOrWhiteSpace(vchno))
                    {
                        byVchno[vchno] = target;
                    }
                    if (!string.IsNullOrWhiteSpace(partNo))
                    {
                        byPendingPart.Remove(month + "|" + partNo.Trim());
                    }
                    continue;
                }

                bool wasPending = PreIssueCodes.IsPendingState(target.State);
                foreach ((string Field, string OldValue, string NewValue) diff in DiffRequisition(target, row))
                {
                    result.Changed++;
                    if (logged++ < MaxLoggedChanges)
                    {
                        logs.Add(Change(target.Month, PreIssueCodes.SourceRequisition, PreIssueCodes.KindModified, partNo,
                            diff.Field, diff.OldValue, diff.NewValue, $"单号 {vchno}（{month}）"));
                    }
                }
                ApplyRequisitionFields(target, row);
                if (wasPending)
                {
                    target.State = PreIssueCodes.OpenedState;
                    result.Opened++;
                    logs.Add(Change(target.Month, PreIssueCodes.SourceRequisition, PreIssueCodes.KindOpened, partNo,
                        null, PreIssueCodes.PendingState, target.Vchno, "待开单已开单"));
                }
                target.UpdatedAt = now;
                target.UpdatedBy = operatorName;
                _db.FreeSql.Update<PreIssueRequisition>()
                    .Set(a => a.Vchno, target.Vchno)
                    .Set(a => a.WareCode, target.WareCode)
                    .Set(a => a.TrCode, target.TrCode)
                    .Set(a => a.PartNo, target.PartNo)
                    .Set(a => a.ReqQty, target.ReqQty)
                    .Set(a => a.IverId, target.IverId)
                    .Set(a => a.VchStatus, target.VchStatus)
                    .Set(a => a.IssueDept, target.IssueDept)
                    .Set(a => a.CloseCode, target.CloseCode)
                    .Set(a => a.Pc, target.Pc)
                    .Set(a => a.State, target.State)
                    .Set(a => a.UpdatedAt, target.UpdatedAt)
                    .Set(a => a.UpdatedBy, target.UpdatedBy)
                    .Where(a => a.Id == target.Id)
                    .ExecuteAffrows();
                if (!string.IsNullOrWhiteSpace(target.Vchno))
                {
                    byVchno[target.Vchno.Trim()] = target;
                }
                if (!string.IsNullOrWhiteSpace(target.PartNo))
                {
                    byPendingPart.Remove((target.Month ?? "") + "|" + target.PartNo.Trim());
                }
            }

            if (logged >= MaxLoggedChanges)
            {
                logs.Add(Change(null, PreIssueCodes.SourceRequisition, PreIssueCodes.KindImported, "",
                    null, null, null, $"变动较多，只登记了前 {MaxLoggedChanges} 条"));
            }
            result.Month ??= NormalizeMonth(defaultMonth) ?? MonthFromVchno(rows.Select(r => Value(r, "VCHNO")).FirstOrDefault());
            WriteLogs(logs, result.Month, PreIssueCodes.SourceRequisition, result.Added, 0, result.Changed, result);
            result.Month = NormalizeMonth(defaultMonth) ?? MonthFromVchno(rows.Select(r => Value(r, "VCHNO")).FirstOrDefault());
            return result;
        }

        /// <summary>单号里带年月：T01**2611**00166 → 202611（前缀字母 + 2 位部门 + YY + MM + 5 位流水）</summary>
        public static string MonthFromVchno(string vchno)
        {
            if (string.IsNullOrWhiteSpace(vchno))
            {
                return null;
            }
            Match m = Regex.Match(vchno.Trim(), @"^[A-Za-z]{1,3}(\d{2})(\d{2})(\d{2})\d{3,}$");
            if (m.Success && int.TryParse(m.Groups[3].Value, out int month) && month >= 1 && month <= 12)
            {
                return "20" + m.Groups[2].Value + month.ToString("D2", CultureInfo.InvariantCulture);
            }
            return null;
        }

        /// <summary>导入前预览（不写库）：文件对不对、多少行、涉及几个机种</summary>
        public PreIssueImportPreview PreviewRequisition(string filePath, string defaultMonth)
        {
            PreIssueImportPreview preview = new()
            {
                Source = PreIssueCodes.SourceRequisition,
                File = Path.GetFileName(filePath)
            };
            try
            {
                List<Dictionary<string, string>> rows = ParseRequisitionFile(filePath, out string error);
                if (rows == null || rows.Count == 0)
                {
                    preview.Success = false;
                    preview.Message = error ?? "没有读到开单数据";
                    return preview;
                }
                preview.Month = MonthFromVchno(rows.Select(r => Value(r, "VCHNO")).FirstOrDefault())
                    ?? NormalizeMonth(defaultMonth) ?? CurrentMonth;
                preview.Items = rows.Count;
                preview.Models = rows.Select(r => Value(r, "PART_NO")).Where(p => !string.IsNullOrWhiteSpace(p))
                    .Distinct(StringComparer.OrdinalIgnoreCase).Count();
                preview.Existing = (int)_db.FreeSql.Select<PreIssueRequisition>().Where(a => a.Month == preview.Month).Count();
                preview.Sample = string.Join("\n", rows.Take(3).Select(r =>
                    $"  {Value(r, "VCHNO")}  {Value(r, "PART_NO")}  {Value(r, "VCH_STATUS")}  {Value(r, "CLOSE_CODE")}"));
                return preview;
            }
            catch (Exception ex)
            {
                preview.Success = false;
                preview.Message = $"打不开这个文件：{ex.Message}";
                return preview;
            }
        }

        private List<Dictionary<string, string>> ParseRequisitionFile(string filePath, out string error)
        {
            error = null;
            List<Dictionary<string, string>> rows = [];
            string[] wanted =
            [
                "VCHNO", "WARE_CODE", "TR_CODE", "PART_NO", "REQ_QTY",
                "IVER_ID", "VCH_STATUS", "ISSUE_DEPT", "CLOSE_CODE", "PC"
            ];
            IWorkbook workbook = ExcelNpoi.OpenAny(filePath);
            // 先认文件类型：月排程 / 看板选错了要给清楚的提示
            ISheet probe = ExcelNpoi.SheetByName(workbook, "ORT领用") ?? ExcelNpoi.SheetAt(workbook, 0);
            if (probe != null)
            {
                List<string> probeHeaders = [];
                int probeCols = Math.Min(ExcelNpoi.LastColumn(probe), 40);
                for (int col = 1; col <= probeCols; col++)
                {
                    probeHeaders.Add(ExcelNpoi.CellText(probe, 1, col));
                }
                if (!PreIssueValidation.LooksLikeVoucherExport(probeHeaders))
                {
                    if (PreIssueValidation.LooksLikeSchedule(probeHeaders, out _))
                    {
                        error = "这个文件是月排程（表头是 年月 / 線別 / 1日…），不是开单数据。"
                            + "\n\n请到「月排程」页签里点「导入更新」。";
                        return rows;
                    }
                    if (PreIssueValidation.LooksLikeOrtBoard(probeHeaders))
                    {
                        error = "这个文件是 ORT 看板数据（表头有 SIM87入庫否 / 收料日期…），不是开单数据。"
                            + "\n\n请到「ORT看板」页签里点「导入更新」。";
                        return rows;
                    }
                }
            }
            for (int index = 0; index < workbook.NumberOfSheets; index++)
            {
                ISheet sheet = ExcelNpoi.SheetAt(workbook, index);
                if (sheet == null)
                {
                    continue;
                }
                int headerRow = FindRequisitionHeader(sheet);
                if (headerRow <= 0)
                {
                    continue;
                }
                Dictionary<string, int> map = [];
                int lastCol = ExcelNpoi.LastColumn(sheet);
                for (int col = 1; col <= lastCol; col++)
                {
                    string header = (ExcelNpoi.CellText(sheet, headerRow, col) ?? "").Trim().ToUpperInvariant();
                    if (wanted.Contains(header) && !map.ContainsKey(header))
                    {
                        map[header] = col;
                    }
                }
                if (!map.ContainsKey("VCHNO"))
                {
                    continue;
                }
                int lastRow = ExcelNpoi.LastRow(sheet);
                for (int row = headerRow + 1; row <= lastRow; row++)
                {
                    Dictionary<string, string> item = [];
                    foreach (string key in wanted)
                    {
                        item[key] = map.TryGetValue(key, out int col) ? Clean(ExcelNpoi.CellText(sheet, row, col)) : null;
                    }
                    if (string.IsNullOrWhiteSpace(item["VCHNO"]) && string.IsNullOrWhiteSpace(item["PART_NO"]))
                    {
                        continue;
                    }
                    rows.Add(item);
                }
                break;
            }
            if (rows.Count == 0 && error == null)
            {
                error = "没找到开单数据的表头（需要 VCHNO / PART_NO / VCH_STATUS / CLOSE_CODE 等列），"
                    + "请确认是系统下载的开单数据（11.XLS 一类）。";
            }
            return rows;
        }

        private static int FindRequisitionHeader(ISheet sheet)
        {
            int lastRow = Math.Min(ExcelNpoi.LastRow(sheet), 10);
            for (int row = 1; row <= lastRow; row++)
            {
                int lastCol = Math.Min(ExcelNpoi.LastColumn(sheet), 40);
                for (int col = 1; col <= lastCol; col++)
                {
                    if (string.Equals((ExcelNpoi.CellText(sheet, row, col) ?? "").Trim(), "VCHNO", StringComparison.OrdinalIgnoreCase))
                    {
                        return row;
                    }
                }
            }
            return 0;
        }

        /// <summary>
        /// 在待开单里找同一个机种：先按「月份 + 机种」精确找，找不到再退一步按机种找（跨月的开单数据）。
        /// </summary>
        private static PreIssueRequisition FindPending(Dictionary<string, PreIssueRequisition> index, string month, string partNo)
        {
            if (index.Count == 0 || string.IsNullOrWhiteSpace(partNo))
            {
                return null;
            }
            string part = partNo.Trim();
            if (index.TryGetValue((month ?? "") + "|" + part, out PreIssueRequisition exact))
            {
                return exact;
            }
            foreach (KeyValuePair<string, PreIssueRequisition> pair in index)
            {
                if (pair.Key.EndsWith("|" + part, StringComparison.OrdinalIgnoreCase))
                {
                    return pair.Value;
                }
            }
            return null;
        }

        private static string Value(Dictionary<string, string> row, string key) =>
            row.TryGetValue(key, out string value) ? value : null;

        private static string Clean(string text) => string.IsNullOrWhiteSpace(text) ? null : text.Trim();

        private static IEnumerable<(string Field, string OldValue, string NewValue)> DiffRequisition(
            PreIssueRequisition old, Dictionary<string, string> row)
        {
            (string Field, string OldValue, string NewValue)[] pairs =
            [
                ("VCHNO", old.Vchno, Value(row, "VCHNO")),
                ("WARE_CODE", old.WareCode, Value(row, "WARE_CODE")),
                ("TR_CODE", old.TrCode, Value(row, "TR_CODE")),
                ("PART_NO", old.PartNo, Value(row, "PART_NO")),
                ("REQ_QTY", old.ReqQty, Value(row, "REQ_QTY")),
                ("IVER_ID", old.IverId, Value(row, "IVER_ID")),
                ("VCH_STATUS", old.VchStatus, Value(row, "VCH_STATUS")),
                ("ISSUE_DEPT", old.IssueDept, Value(row, "ISSUE_DEPT")),
                ("CLOSE_CODE", old.CloseCode, Value(row, "CLOSE_CODE")),
                ("PC", old.Pc, Value(row, "PC"))
            ];
            foreach ((string Field, string OldValue, string NewValue) pair in pairs)
            {
                if (!string.Equals(Norm(pair.OldValue), Norm(pair.NewValue), StringComparison.Ordinal))
                {
                    yield return pair;
                }
            }
        }

        private static void ApplyRequisitionFields(PreIssueRequisition target, Dictionary<string, string> row)
        {
            target.Vchno = Value(row, "VCHNO");
            target.WareCode = Value(row, "WARE_CODE");
            target.TrCode = Value(row, "TR_CODE");
            target.PartNo = Value(row, "PART_NO");
            target.ReqQty = Value(row, "REQ_QTY");
            target.IverId = Value(row, "IVER_ID");
            target.VchStatus = Value(row, "VCH_STATUS");
            target.IssueDept = Value(row, "ISSUE_DEPT");
            target.CloseCode = Value(row, "CLOSE_CODE");
            target.Pc = Value(row, "PC");
        }

        /* ###############################  准备领用的手工/看板补全  ################################ */

        /// <summary>
        /// 把看板里「SIM87入庫否 = Y 且不在黑名单、还没进准备领用」的机种补成待开单。
        /// 同一个系列（前 6 位相同）只补一个：按客户优先级挑最高的那个机种。
        /// 返回新建条数。
        /// </summary>
        public int SyncPendingFromBoard(string month, out List<string> created)
        {
            created = [];
            OrtBlacklistMatcher blacklist = BuildBlacklistMatcher();
            PreIssueSeriesPriority priority = BuildSeriesPriority();
            List<PreIssueRequisition> existingReqs = _db.FreeSql.Select<PreIssueRequisition>().Where(a => a.Month == month).ToList();
            HashSet<string> existing = new(
                existingReqs.Where(a => !string.IsNullOrWhiteSpace(a.PartNo)).Select(a => a.PartNo.Trim()),
                StringComparer.OrdinalIgnoreCase);
            HashSet<string> coveredSeries = new(
                existingReqs.Where(a => !string.IsNullOrWhiteSpace(a.PartNo)).Select(a => priority.SeriesKey(a.PartNo)),
                StringComparer.OrdinalIgnoreCase);
            List<OrtBoardRow> board = LoadBoard(month);

            // 先按系列归堆，再每个系列挑一个优先级最高的机种
            Dictionary<string, List<OrtBoardRow>> candidates = new(StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<string, OrtBoardRow> group in board
                .Where(b => PreIssueCodes.IsYes(b.Stocked87) && !string.IsNullOrWhiteSpace(b.Model))
                .GroupBy(b => b.Model.Trim(), StringComparer.OrdinalIgnoreCase))
            {
                string model = group.Key;
                if (blacklist.Matches(model) || existing.Contains(model))
                {
                    continue;
                }
                string series = priority.SeriesKey(model);
                if (coveredSeries.Contains(series))
                {
                    continue;
                }
                if (!candidates.TryGetValue(series, out List<OrtBoardRow> list))
                {
                    candidates[series] = list = [];
                }
                list.Add(group.First());
            }

            DateTime now = DateTime.Now;
            foreach (KeyValuePair<string, List<OrtBoardRow>> pair in candidates)
            {
                string picked = priority.PickRepresentative(pair.Value.Select(r => r.Model));
                OrtBoardRow first = pair.Value.FirstOrDefault(r => string.Equals(r.Model.Trim(), picked, StringComparison.OrdinalIgnoreCase));
                if (first == null)
                {
                    continue;
                }
                string model = first.Model.Trim();
                _db.FreeSql.Insert(new PreIssueRequisition
                {
                    Month = month,
                    PartNo = model,
                    JobNo = first.JobNo,
                    State = PreIssueCodes.PendingState,
                    CreatedAt = now,
                    CreatedBy = _permission?.CurrentUser,
                    UpdatedAt = now
                }).ExecuteAffrows();
                existing.Add(model);
                coveredSeries.Add(pair.Key);
                created.Add(model);
            }
            if (created.Count > 0)
            {
                _db.FreeSql.Insert(new PreIssueChangeLog
                {
                    Month = month,
                    Source = PreIssueCodes.SourceRequisition,
                    Kind = PreIssueCodes.KindStocked,
                    Target = string.Join("、", created.Take(20)),
                    Note = $"从看板补全待开单 {created.Count} 个机种（同系列按客户优先级只留一个）",
                    Operator = _permission?.CurrentUser,
                    CreatedAt = now
                }).ExecuteAffrows();
            }
            return created.Count;
        }

        /// <summary>本月某个机种的记录条数（待开单 / 已开单都算；重复添加时提示用）</summary>
        public int CountRequisitionsByModel(string month, string model)
        {
            if (string.IsNullOrWhiteSpace(month) || string.IsNullOrWhiteSpace(model))
            {
                return 0;
            }
            string m = model.Trim();
            return (int)_db.FreeSql.Select<PreIssueRequisition>()
                .Where(a => a.Month == month && a.PartNo == m).Count();
        }

        /// <summary>
        /// 手工加一条待开单（数量、备注可选）。
        /// 同一个机种在本月已经有记录时**也允许再加**（重复领用的情况），
        /// 原因写进备注（备注为空时自动记「同月同机种重复添加」），都进变动记录。
        /// </summary>
        public bool AddPending(string month, string model, string jobNo, string qty, string note, out string error)
        {
            error = null;
            if (string.IsNullOrWhiteSpace(model))
            {
                error = "机种不能为空";
                return false;
            }
            string m = model.Trim();
            OrtBlacklistRule rule = BuildBlacklistMatcher().Match(m);
            if (rule != null)
            {
                error = $"「{m}」在黑名单里（命中规则：{OrtBlacklistMatcher.Describe(rule)}，ORT 做不了、不需要领用）";
                return false;
            }
            int existing = CountRequisitionsByModel(month, m);
            DateTime now = DateTime.Now;
            _db.FreeSql.Insert(new PreIssueRequisition
            {
                Month = month,
                PartNo = m,
                JobNo = string.IsNullOrWhiteSpace(jobNo) ? null : jobNo.Trim(),
                ReqQty = string.IsNullOrWhiteSpace(qty) ? null : qty.Trim(),
                State = PreIssueCodes.PendingState,
                CreatedAt = now,
                CreatedBy = _permission?.CurrentUser,
                UpdatedAt = now
            }).ExecuteAffrows();
            string logNote = existing > 0
                ? $"手工添加待开单（同月同机种已有 {existing} 条——重复领用建议备注原因）"
                : "手工添加待开单";
            if (!string.IsNullOrWhiteSpace(note))
            {
                logNote += "：" + note.Trim();
            }
            _db.FreeSql.Insert(new PreIssueChangeLog
            {
                Month = month,
                Source = PreIssueCodes.SourceRequisition,
                Kind = PreIssueCodes.KindAdded,
                Target = m,
                Note = logNote,
                Operator = _permission?.CurrentUser,
                CreatedAt = now
            }).ExecuteAffrows();
            return true;
        }

        /// <summary>删除一条待开单（已开单的不让删，避免与开单数据对不上）</summary>
        public bool DeletePending(long id, out string error)
        {
            error = null;
            PreIssueRequisition row = _db.FreeSql.Select<PreIssueRequisition>().Where(a => a.Id == id).First();
            if (row == null)
            {
                error = "记录已不存在";
                return false;
            }
            if (!PreIssueCodes.IsPendingState(row.State) || !string.IsNullOrWhiteSpace(row.Vchno))
            {
                error = "只有待开单的记录可以删除";
                return false;
            }
            _db.FreeSql.Delete<PreIssueRequisition>().Where(a => a.Id == id).ExecuteAffrows();
            _db.FreeSql.Insert(new PreIssueChangeLog
            {
                Month = row.Month,
                Source = PreIssueCodes.SourceRequisition,
                Kind = PreIssueCodes.KindRemoved,
                Target = row.PartNo,
                Note = "删除待开单",
                Operator = _permission?.CurrentUser,
                CreatedAt = DateTime.Now
            }).ExecuteAffrows();
            return true;
        }

        /* ###############################  黑名单清理待开单  ################################ */

        /// <summary>
        /// 把某月「命中黑名单（含正则）」的待开单清掉：机种后来被加入黑名单的，刷新时不该再留在准备领用里。
        /// 只清「待开单」、且没有开单号的记录；已开单的已经在领用系统里开出去了，不能动。
        /// 清理结果记进变动记录。
        /// </summary>
        public int PurgeBlacklistedPending(string month, out List<string> removed)
        {
            removed = [];
            try
            {
                OrtBlacklistMatcher blacklist = BuildBlacklistMatcher();
                if (blacklist.Count == 0)
                {
                    return 0;
                }
                List<PreIssueRequisition> pending = _db.FreeSql.Select<PreIssueRequisition>()
                    .Where(a => a.Month == month).ToList()
                    .Where(a => PreIssueCodes.IsPendingState(a.State) && string.IsNullOrWhiteSpace(a.Vchno))
                    .Where(a => !string.IsNullOrWhiteSpace(a.PartNo))
                    .ToList();
                foreach (PreIssueRequisition row in pending)
                {
                    if (!blacklist.Matches(row.PartNo))
                    {
                        continue;
                    }
                    long id = row.Id;
                    _db.FreeSql.Delete<PreIssueRequisition>().Where(a => a.Id == id).ExecuteAffrows();
                    removed.Add($"{row.PartNo}（{OrtBlacklistMatcher.Describe(blacklist.Match(row.PartNo))}）");
                }
                if (removed.Count > 0)
                {
                    _db.FreeSql.Insert(new PreIssueChangeLog
                    {
                        Month = month,
                        Source = PreIssueCodes.SourceRequisition,
                        Kind = PreIssueCodes.KindRemoved,
                        Target = string.Join("、", removed.Take(20)),
                        Note = $"刷新时按黑名单清理 {removed.Count} 个待开单",
                        Operator = _permission?.CurrentUser,
                        CreatedAt = DateTime.Now
                    }).ExecuteAffrows();
                    _logger.Info($"按黑名单清理 {month} 的待开单 {removed.Count} 条：{string.Join("、", removed.Take(10))}");
                }
                return removed.Count;
            }
            catch (Exception ex)
            {
                _logger.Warn($"按黑名单清理待开单失败: {ex.Message}");
                return 0;
            }
        }

        /* ###############################  准备领用：手工编辑  ################################ */

        /// <summary>
        /// 保存准备领用里手工改过的一行（表格里双击编辑）：与库里旧值逐列比对，
        /// 有变化才写库并记变动记录；<paramref name="stateChanged"/> 说明阶段（待开单/已开单）是否变了。
        /// 开单号有值 = 已开单，没值 = 待开单。
        /// </summary>
        public bool SaveRequisition(PreIssueRequisition row, out string error, out int changedFields)
        {
            error = null;
            changedFields = 0;
            if (row == null)
            {
                error = "没有要保存的记录";
                return false;
            }
            if (string.IsNullOrWhiteSpace(row.PartNo))
            {
                error = "机种（PART_NO）不能为空";
                return false;
            }
            try
            {
                PreIssueRequisition old = _db.FreeSql.Select<PreIssueRequisition>().Where(a => a.Id == row.Id).First();
                if (old == null)
                {
                    error = "这条记录已经不在库里了，请刷新后再改";
                    return false;
                }
                List<PreIssueChangeLog> logs = [];
                foreach ((string Field, string OldValue, string NewValue) diff in DiffRequisitionEntity(old, row))
                {
                    logs.Add(Change(old.Month, PreIssueCodes.SourceRequisition, PreIssueCodes.KindModified,
                        row.PartNo, diff.Field, diff.OldValue, diff.NewValue, "表格里手工修改"));
                }
                changedFields = logs.Count;
                string state = string.IsNullOrWhiteSpace(row.Vchno)
                    ? PreIssueCodes.PendingState
                    : PreIssueCodes.OpenedState;
                if (!string.Equals(old.State, state, StringComparison.Ordinal))
                {
                    logs.Add(Change(old.Month, PreIssueCodes.SourceRequisition, PreIssueCodes.KindOpened, row.PartNo,
                        "階段", old.State ?? PreIssueCodes.PendingState, state, "表格里手工修改"));
                    changedFields++;
                }
                if (changedFields == 0)
                {
                    return true;
                }
                string user = _permission?.CurrentUser;
                _db.FreeSql.Update<PreIssueRequisition>()
                    .Set(a => a.Vchno, NullIfBlank(row.Vchno))
                    .Set(a => a.WareCode, NullIfBlank(row.WareCode))
                    .Set(a => a.TrCode, NullIfBlank(row.TrCode))
                    .Set(a => a.PartNo, row.PartNo.Trim())
                    .Set(a => a.ReqQty, NullIfBlank(row.ReqQty))
                    .Set(a => a.IverId, NullIfBlank(row.IverId))
                    .Set(a => a.VchStatus, NullIfBlank(row.VchStatus))
                    .Set(a => a.IssueDept, NullIfBlank(row.IssueDept))
                    .Set(a => a.CloseCode, NullIfBlank(row.CloseCode))
                    .Set(a => a.Pc, NullIfBlank(row.Pc))
                    .Set(a => a.State, state)
                    .Set(a => a.UpdatedAt, DateTime.Now)
                    .Set(a => a.UpdatedBy, user)
                    .Where(a => a.Id == old.Id)
                    .ExecuteAffrows();
                if (logs.Count > 0)
                {
                    _db.FreeSql.Insert(logs).ExecuteAffrows();
                }
                _logger.Info($"准备领用手工修改：{row.PartNo}，{changedFields} 个字段");
                return true;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "保存准备领用手工修改失败");
                error = ex.Message;
                return false;
            }
        }

        private static string NullIfBlank(string value) => string.IsNullOrWhiteSpace(value) ? null : value.Trim();

        private static IEnumerable<(string Field, string OldValue, string NewValue)> DiffRequisitionEntity(
            PreIssueRequisition old, PreIssueRequisition now)
        {
            (string Field, string OldValue, string NewValue)[] pairs =
            [
                ("VCHNO", old.Vchno, now.Vchno),
                ("WARE_CODE", old.WareCode, now.WareCode),
                ("TR_CODE", old.TrCode, now.TrCode),
                ("PART_NO", old.PartNo, now.PartNo),
                ("REQ_QTY", old.ReqQty, now.ReqQty),
                ("IVER_ID", old.IverId, now.IverId),
                ("VCH_STATUS", old.VchStatus, now.VchStatus),
                ("ISSUE_DEPT", old.IssueDept, now.IssueDept),
                ("CLOSE_CODE", old.CloseCode, now.CloseCode),
                ("PC", old.Pc, now.Pc)
            ];
            foreach ((string Field, string OldValue, string NewValue) pair in pairs)
            {
                if (!string.Equals(Norm(pair.OldValue), Norm(pair.NewValue), StringComparison.Ordinal))
                {
                    yield return pair;
                }
            }
        }

        /// <summary>
        /// 预览一条黑名单规则会命中本月的哪些机种（编辑窗口确认前给用户看一眼）：
        /// 取本月看板与准备领用里出现过的机种去匹配，返回命中的机种列表（去重、最多 20 个）。
        /// </summary>
        public List<string> PreviewBlacklistRule(string value, bool isPattern)
        {
            List<string> hits = [];
            if (string.IsNullOrWhiteSpace(value))
            {
                return hits;
            }
            OrtBlacklistMatcher matcher = new();
            if (!matcher.Add(value, isPattern))
            {
                return hits;
            }
            string month = CurrentMonth;
            List<string> models = [];
            try
            {
                models.AddRange(_db.FreeSql.Select<OrtBoardRow>().Where(a => a.Month == month).ToList(a => a.Model));
                models.AddRange(_db.FreeSql.Select<PreIssueRequisition>().Where(a => a.Month == month).ToList(a => a.PartNo));
            }
            catch (Exception ex)
            {
                _logger.Warn($"预览黑名单规则时读数据失败: {ex.Message}");
            }
            foreach (string model in models.Where(m => !string.IsNullOrWhiteSpace(m))
                .Select(m => m.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(m => m, StringComparer.OrdinalIgnoreCase))
            {
                if (matcher.Matches(model))
                {
                    hits.Add(model);
                }
            }
            return hits;
        }
        /* ###############################  黑名单  ################################ */

        /// <summary>
        /// 加入黑名单：<paramref name="isPattern"/> = true 时按正则模式（含匹配），否则按机种精确匹配。
        /// 正则写错会直接拦下来并给出错误说明。
        /// </summary>
        public bool AddToBlacklist(string model, string reason, bool isPattern, out string error)
        {
            error = null;
            if (string.IsNullOrWhiteSpace(model))
            {
                error = isPattern ? "正则不能为空" : "机种不能为空";
                return false;
            }
            string m = model.Trim();
            if (isPattern && !OrtBlacklistMatcher.TryCompile(m, out _, out string patternError))
            {
                error = $"正则写法有问题：{patternError}";
                return false;
            }
            if (_db.FreeSql.Select<OrtBlacklistItem>().Where(a => a.Model == m).Count() > 0)
            {
                error = $"「{m}」已经在黑名单里了";
                return false;
            }
            string kind = isPattern ? PreIssueCodes.BlacklistKindPattern : PreIssueCodes.BlacklistKindExact;
            _db.FreeSql.Insert(new OrtBlacklistItem
            {
                Model = m,
                IsPattern = isPattern,
                Reason = string.IsNullOrWhiteSpace(reason) ? null : reason.Trim(),
                CreatedBy = _permission?.CurrentUser,
                CreatedAt = DateTime.Now
            }).ExecuteAffrows();
            _db.FreeSql.Insert(new PreIssueChangeLog
            {
                Source = PreIssueCodes.SourceBlacklist,
                Kind = PreIssueCodes.KindBlacklist,
                Target = m,
                NewValue = $"加入黑名单（{kind}）",
                Note = reason,
                Operator = _permission?.CurrentUser,
                CreatedAt = DateTime.Now
            }).ExecuteAffrows();
            return true;
        }

        /// <summary>加入黑名单（默认精确机种），保留旧签名给已有调用方</summary>
        public bool AddToBlacklist(string model, string reason, out string error) =>
            AddToBlacklist(model, reason, false, out error);

        /// <summary>移出黑名单</summary>
        public bool RemoveFromBlacklist(string model, out string error)
        {
            error = null;
            if (string.IsNullOrWhiteSpace(model))
            {
                error = "机种不能为空";
                return false;
            }
            string m = model.Trim();
            OrtBlacklistItem existing = _db.FreeSql.Select<OrtBlacklistItem>().Where(a => a.Model == m).First();
            int deleted = _db.FreeSql.Delete<OrtBlacklistItem>().Where(a => a.Model == m).ExecuteAffrows();
            if (deleted == 0)
            {
                error = $"「{m}」不在黑名单里";
                return false;
            }
            _db.FreeSql.Insert(new PreIssueChangeLog
            {
                Source = PreIssueCodes.SourceBlacklist,
                Kind = PreIssueCodes.KindBlacklist,
                Target = m,
                OldValue = $"加入黑名单（{(existing?.IsPattern == true ? PreIssueCodes.BlacklistKindPattern : PreIssueCodes.BlacklistKindExact)}）",
                NewValue = "移出黑名单",
                Operator = _permission?.CurrentUser,
                CreatedAt = DateTime.Now
            }).ExecuteAffrows();
            return true;
        }

        /* ###############################  同系列客户优先级  ################################ */

        /// <summary>
        /// 当前生效的客户优先级（数字越小越优先，可并列；库里没配过时用默认 GA=1 / 4C=2 / 93=3 / 00=9）
        /// </summary>
        public List<CustomerPriorityEntry> LoadCustomerPriority()
        {
            try
            {
                List<CustomerPriorityEntry> entries = PreIssueSeriesPriority.ParseStored(_settings?.GetText(CustomerPrioritySettingKey));
                return entries.Count > 0 ? entries : PreIssueSeriesPriority.DefaultEntries();
            }
            catch (Exception ex)
            {
                _logger.Warn($"读取客户优先级失败，按默认优先级处理: {ex.Message}");
                return PreIssueSeriesPriority.DefaultEntries();
            }
        }

        /// <summary>保存客户优先级（代码 + 优先级数字，存在 app_settings 表里，多台电脑共用）</summary>
        public void SaveCustomerPriority(IEnumerable<CustomerPriorityEntry> entries) =>
            _settings?.SetText(CustomerPrioritySettingKey, PreIssueSeriesPriority.Format(entries));

        /// <summary>按当前配置构造同系列优先级规则</summary>
        public PreIssueSeriesPriority BuildSeriesPriority() => new(LoadCustomerPriority());

        /// <summary>
        /// 客户代码 → 客户名称（来自主数据库的客户代码表：code_mappings 的 C 类，取不到再看 customers 表的代码列）。
        /// 键忽略大小写。
        /// </summary>
        public Dictionary<string, string> LoadCustomerCodeNames()
        {
            Dictionary<string, string> names = new(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (CodeMapping mapping in _db.FreeSql.Select<CodeMapping>().Where(m => m.CodeType == "C").ToList())
                {
                    string code = (mapping.Code ?? "").Trim();
                    if (code.Length > 0 && !string.IsNullOrWhiteSpace(mapping.Name) && !names.ContainsKey(code))
                    {
                        names[code] = mapping.Name.Trim();
                    }
                }
                foreach (Customer customer in _db.FreeSql.Select<Customer>().ToList())
                {
                    string code = (customer.Code ?? "").Trim();
                    if (code.Length > 0 && !string.IsNullOrWhiteSpace(customer.Name) && !names.ContainsKey(code))
                    {
                        names[code] = customer.Name.Trim();
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"读取客户代码表失败: {ex.Message}");
            }
            return names;
        }

        /// <summary>
        /// 优先级编辑窗口的候选代码：客户代码表里的全部代码 + 当前配置里的代码 + 默认代码，按代码排序。
        /// </summary>
        public List<string> LoadCustomerCodeCandidates()
        {
            List<string> codes =
            [
                .. LoadCustomerCodeNames().Keys,
                .. LoadCustomerPriority().Select(e => e.Code),
                .. PreIssueSeriesPriority.DefaultEntries().Select(e => e.Code)
            ];
            return codes
                .Where(c => !string.IsNullOrWhiteSpace(c))
                .Select(c => c.Trim().ToUpperInvariant())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(c => c, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        /* ###############################  借用表  ################################ */

        /// <summary>借用记录（month 为空表示全部月份；最新在前）</summary>
        public List<PreIssueBorrowItem> LoadBorrowItems(string month = null)
        {
            ISelect<PreIssueBorrowItem> select = _db.FreeSql.Select<PreIssueBorrowItem>();
            string key = NormalizeMonth(month);
            if (key != null)
            {
                select = select.Where(a => a.Month == key);
            }
            return select.OrderByDescending(a => a.Id).ToList();
        }

        /// <summary>保存借用表里改过的一行（状态 / 机种 / 数量 / 日期都可改）</summary>
        public bool SaveBorrowItem(PreIssueBorrowItem row, out string error)
        {
            error = null;
            if (row == null)
            {
                error = "记录已不存在";
                return false;
            }
            try
            {
                PreIssueBorrowItem old = _db.FreeSql.Select<PreIssueBorrowItem>().Where(a => a.Id == row.Id).First();
                if (old == null)
                {
                    error = "记录已不存在";
                    return false;
                }
                string status = string.IsNullOrWhiteSpace(row.Status) ? PreIssueCodes.BorrowPending : row.Status.Trim();
                row.Status = status;
                row.Model = string.IsNullOrWhiteSpace(row.Model) ? null : row.Model.Trim();
                row.Qty = string.IsNullOrWhiteSpace(row.Qty) ? null : row.Qty.Trim();
                row.UpdatedAt = DateTime.Now;
                row.UpdatedBy = _permission?.CurrentUser;
                _db.FreeSql.Update<PreIssueBorrowItem>()
                    .Set(a => a.Status, row.Status)
                    .Set(a => a.Model, row.Model)
                    .Set(a => a.Qty, row.Qty)
                    .Set(a => a.BorrowDate, row.BorrowDate)
                    .Set(a => a.ReturnDate, row.ReturnDate)
                    .Set(a => a.UpdatedAt, row.UpdatedAt)
                    .Set(a => a.UpdatedBy, row.UpdatedBy)
                    .Where(a => a.Id == row.Id)
                    .ExecuteAffrows();
                List<PreIssueChangeLog> logs = [];
                foreach ((string field, string before, string after) in new[]
                {
                    ("状态", old.Status, row.Status),
                    ("机种名称", old.Model, row.Model),
                    ("数量", old.Qty, row.Qty),
                    ("借用日期", DateText(old.BorrowDate), DateText(row.BorrowDate)),
                    ("归还日期", DateText(old.ReturnDate), DateText(row.ReturnDate))
                })
                {
                    if (string.Equals(before ?? "", after ?? "", StringComparison.Ordinal))
                    {
                        continue;
                    }
                    logs.Add(Change(old.Month, PreIssueCodes.SourceBorrow, PreIssueCodes.KindModified,
                        row.Model ?? old.Model, field, before, after, "借用表手工修改"));
                }
                WriteBorrowLogs(logs);
                return true;
            }
            catch (Exception ex)
            {
                _logger.Warn($"保存借用记录失败: {ex.Message}");
                error = ex.Message;
                return false;
            }
        }

        /// <summary>登记借用：状态 → 借用中，借用日期填今天（已有日期时保留）</summary>
        public bool MarkBorrowed(long id, out string error) =>
            ChangeBorrowState(id, PreIssueCodes.Borrowing, true, out error);

        /// <summary>登记归还：状态 → 已归还，归还日期填今天（已有日期时保留）</summary>
        public bool MarkReturned(long id, out string error) =>
            ChangeBorrowState(id, PreIssueCodes.BorrowReturned, false, out error);

        private bool ChangeBorrowState(long id, string status, bool borrowing, out string error)
        {
            error = null;
            try
            {
                PreIssueBorrowItem row = _db.FreeSql.Select<PreIssueBorrowItem>().Where(a => a.Id == id).First();
                if (row == null)
                {
                    error = "记录已不存在";
                    return false;
                }
                string current = string.IsNullOrWhiteSpace(row.Status) ? PreIssueCodes.BorrowPending : row.Status.Trim();
                if (!borrowing && current == PreIssueCodes.BorrowPending)
                {
                    error = "这条记录还没登记借用，不能直接归还";
                    return false;
                }
                string before = row.Status;
                row.Status = status;
                if (borrowing)
                {
                    row.BorrowDate ??= DateTime.Today;
                }
                else
                {
                    row.ReturnDate ??= DateTime.Today;
                }
                row.UpdatedAt = DateTime.Now;
                row.UpdatedBy = _permission?.CurrentUser;
                _db.FreeSql.Update<PreIssueBorrowItem>()
                    .Set(a => a.Status, row.Status)
                    .Set(a => a.BorrowDate, row.BorrowDate)
                    .Set(a => a.ReturnDate, row.ReturnDate)
                    .Set(a => a.UpdatedAt, row.UpdatedAt)
                    .Set(a => a.UpdatedBy, row.UpdatedBy)
                    .Where(a => a.Id == id)
                    .ExecuteAffrows();
                WriteBorrowLogs([Change(row.Month, PreIssueCodes.SourceBorrow,
                    borrowing ? PreIssueCodes.KindBorrow : PreIssueCodes.KindReturn,
                    row.Model, "状态", before, row.Status,
                    borrowing ? $"登记借用（{DateText(row.BorrowDate)}）" : $"登记归还（{DateText(row.ReturnDate)}）")]);
                return true;
            }
            catch (Exception ex)
            {
                _logger.Warn($"借用表登记{status}失败: {ex.Message}");
                error = ex.Message;
                return false;
            }
        }

        private void WriteBorrowLogs(List<PreIssueChangeLog> logs)
        {
            if (logs == null || logs.Count == 0)
            {
                return;
            }
            try
            {
                _db.FreeSql.Insert(logs).ExecuteAffrows();
            }
            catch (Exception ex)
            {
                _logger.Warn($"写借用表变动记录失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 看板导入后把「類別 = EMI」的新增行记进借用表（同一月份 + 工令 + 机种只记一次），返回新增条数。
        /// </summary>
        private int RecordBorrowItems(string month, List<OrtBoardRow> addedRows, string file,
            List<PreIssueChangeLog> logs, ref int logged)
        {
            List<OrtBoardRow> emi = (addedRows ?? [])
                .Where(r => PreIssueCodes.IsEmiCategory(r.Category) && !string.IsNullOrWhiteSpace(r.Model))
                .ToList();
            if (emi.Count == 0)
            {
                return 0;
            }
            try
            {
                HashSet<string> existing = new(
                    _db.FreeSql.Select<PreIssueBorrowItem>().Where(a => a.Month == month).ToList()
                        .Select(a => a.MatchKey),
                    StringComparer.OrdinalIgnoreCase);
                DateTime now = DateTime.Now;
                int created = 0;
                foreach (OrtBoardRow row in emi)
                {
                    string key = PreIssueCodes.BorrowMatchKey(month, row.JobNo, row.Model, row.ReportDate);
                    if (!existing.Add(key))
                    {
                        continue;
                    }
                    _db.FreeSql.Insert(new PreIssueBorrowItem
                    {
                        Month = month,
                        Status = PreIssueCodes.BorrowPending,
                        Model = row.Model.Trim(),
                        Qty = string.IsNullOrWhiteSpace(row.Qty) ? null : row.Qty.Trim(),
                        JobNo = string.IsNullOrWhiteSpace(row.JobNo) ? null : row.JobNo.Trim(),
                        ReportDate = row.ReportDate,
                        SourceCategory = row.Category,
                        Note = $"看板 EMI 变更（{file}）",
                        CreatedAt = now,
                        CreatedBy = _permission?.CurrentUser
                    }).ExecuteAffrows();
                    created++;
                    if (logged++ < MaxLoggedChanges)
                    {
                        logs.Add(Change(month, PreIssueCodes.SourceBorrow, PreIssueCodes.KindAdded, row.Model,
                            null, null, row.Qty, $"看板 EMI 变更自动记入借用表（工令 {row.JobNo}）"));
                    }
                }
                return created;
            }
            catch (Exception ex)
            {
                // 借用表记不进去不该把整次看板导入判成失败：记日志后照常完成导入
                _logger.Warn($"看板 EMI 变更写入借用表失败: {ex.Message}");
                return 0;
            }
        }

        private static string DateText(DateTime? date) =>
            date?.ToString("yyyy/M/d", CultureInfo.InvariantCulture) ?? "";

        /* ###############################  变动记录  ################################ */

        private PreIssueChangeLog Change(string month, string source, string kind, string target,
            string field, string oldValue, string newValue, string note) => new()
        {
            Month = month,
            Source = source,
            Kind = kind,
            Target = string.IsNullOrWhiteSpace(target) ? null : target.Trim(),
            Field = field,
            OldValue = Truncate(oldValue),
            NewValue = Truncate(newValue),
            Note = Truncate(note),
            Operator = _permission?.CurrentUser,
            CreatedAt = DateTime.Now
        };

        private static string Truncate(string text) =>
            text == null ? null : (text.Length > 500 ? text.Substring(0, 500) + "…" : text);

        /// <summary>写变动记录并补齐导入摘要（每次导入都至少留一条）</summary>
        private void WriteLogs(List<PreIssueChangeLog> logs, string month, string source,
            int added, int removed, int changed, PreIssueImportResult result)
        {
            try
            {
                if (logs.Count > 0)
                {
                    _db.FreeSql.Insert(logs).ExecuteAffrows();
                }
                string summary = $"导入 {result.File}：新增 {added}、删除 {removed}、修改 {changed}"
                    + (result.PendingCreated > 0 ? $"、转待开单 {result.PendingCreated}" : "");
                _db.FreeSql.Insert(new PreIssueChangeLog
                {
                    Month = month,
                    Source = source,
                    Kind = PreIssueCodes.KindImported,
                    Target = result.File,
                    Note = summary,
                    Operator = _permission?.CurrentUser,
                    CreatedAt = DateTime.Now
                }).ExecuteAffrows();
                _logger.Info($"预领导入 {source} {summary}");
            }
            catch (Exception ex)
            {
                _logger.Warn($"写预领变动记录失败: {ex.Message}");
            }
        }
    }

    /// <summary>
    /// 一次预领导入的结果（界面提示与变动记录用）
    /// </summary>
    public class PreIssueImportResult
    {
        /// <summary>来源表（月排程 / ORT看板 / 准备领用）</summary>
        public string Source { get; set; }

        /// <summary>导入的文件名</summary>
        public string File { get; set; }

        /// <summary>涉及月份</summary>
        public string Month { get; set; }

        /// <summary>是否成功</summary>
        public bool Success { get; set; } = true;

        /// <summary>提示信息（失败原因 / 额外说明）</summary>
        public string Message { get; set; }

        /// <summary>新增条数</summary>
        public int Added { get; set; }

        /// <summary>删除条数</summary>
        public int Removed { get; set; }

        /// <summary>修改的列数</summary>
        public int Changed { get; set; }

        /// <summary>本次发现入库（SIM87 = Y）的行数</summary>
        public int Stocked { get; set; }

        /// <summary>自动转到准备领用的待开单条数</summary>
        public int PendingCreated { get; set; }

        /// <summary>准备领用：本次由待开单补全成已开单的条数</summary>
        public int Opened { get; set; }

        /// <summary>看板导入时自动记入借用表（EMI 变更）的条数</summary>
        public int BorrowCreated { get; set; }

        /// <summary>界面提示文本</summary>
        public string Summary()
        {
            if (!Success)
            {
                return string.IsNullOrWhiteSpace(Message) ? "导入失败" : Message;
            }
            List<string> parts = [];
            if (Added > 0) parts.Add($"新增 {Added}");
            if (Removed > 0) parts.Add($"删除 {Removed}");
            if (Changed > 0) parts.Add($"修改 {Changed}");
            if (Opened > 0) parts.Add($"补全开单 {Opened}");
            if (PendingCreated > 0) parts.Add($"转待开单 {PendingCreated}");
            if (BorrowCreated > 0) parts.Add($"EMI 借用 {BorrowCreated}");
            string detail = parts.Count == 0 ? "没有变动" : string.Join("、", parts);
            return string.IsNullOrWhiteSpace(Message) ? detail : detail + "（" + Message + "）";
        }
    }
}
