using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using NLog;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using ORT一键报告.Models;

// -----------------------------------------------------------------------------------------------
// ORT 报告 Excel 解析服务
//
// 移植自 Python 工具 UploadTools/check.py 的「报告解析」部分：定位报告文件夹里的
// "* ORT Test Report*.xlsx" 主表，读 Cover 的测试日期/结束日期，读 TestStatus 做第一层
// 数量校验（TOTAL / UNITS UNDER TEST / FAIL），读 Waterfall 的日期栏与 S/N 列，再逐个测试项目
// 到 Report 子文件夹匹配报告文件、读 F6（TEST PERIOD 起始日）做第二层「开始日不得早于 Waterfall」校验。
//
// 与原工具的差异只有读文件的方式：原工具的新格式走 openpyxl、老 .xls 走 Excel COM；
// 这里统一用 NPOI（HSSF 读 .xls，XSSF 读 .xlsx/.xlsm），公式单元格取缓存结果（等价 data_only=True），
// 文件被 Excel 占用时用 FileShare.ReadWrite 打开，读表失败只记日志不抛异常。
// -----------------------------------------------------------------------------------------------

namespace ORT一键报告.Services
{
    /// <summary>
    /// ORT 报告文件夹的 Excel 解析与两层校验服务（移植自 Python 工具 check.py 的核心解析逻辑）。
    /// 所有读表操作都容错：打不开文件、单元格异常都只降级处理，不向调用方抛异常。
    /// </summary>
    public static class OrtReportExcelService
    {
        /// <summary>Excel 打开文件时产生的锁文件前缀（~$xxx.xlsx）</summary>
        private const string LockPrefix = "~$";

        /// <summary>Excel 1900 日期系统里可当作日期的序列号范围（与 Python 版一致）</summary>
        private const double MinExcelSerial = 1;

        private const double MaxExcelSerial = 80000;

        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        /// <summary>2026/1/30、2026-1-30、2026.1.30、2026年1月30日</summary>
        private static readonly Regex DateYearFirst =
            new Regex(@"^(\d{4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})", RegexOptions.CultureInvariant);

        /// <summary>1/30/2026、1-30-2026、1月30日/2026</summary>
        private static readonly Regex DateYearLast =
            new Regex(@"^(\d{1,2})\s*[/\-.月]\s*(\d{1,2})\s*[/\-.月]\s*(\d{4})", RegexOptions.CultureInvariant);

        /// <summary>20260130</summary>
        private static readonly Regex DateCompact =
            new Regex(@"^(\d{4})(\d{2})(\d{2})$", RegexOptions.CultureInvariant);

        /// <summary>文本里夹着的 4 位年日期（标签兜底用）</summary>
        private static readonly Regex DateInText =
            new Regex(@"(\d{4}\s*[/\-.年]\s*\d{1,2}\s*[/\-.月]\s*\d{1,2})", RegexOptions.CultureInvariant);

        /// <summary>主表文件名里的「ORT Test Report」标志</summary>
        private static readonly Regex OrtReportName =
            new Regex(@"ORT\s*Test\s*Report", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>从主表文件名里切出机种前缀</summary>
        private static readonly Regex ModelPrefix =
            new Regex(@"^(.*?)\s*ORT\s*(?:Test\s*)?Report", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>文件名少了 ORT/Test 等单词时的兜底机种前缀（如「FSH092 ORT Report」「FSH092 Report」）</summary>
        private static readonly Regex GenericReportPrefix =
            new Regex(@"^(.*?)\s*(?:ORT\s*)?(?:Test\s*)?Report\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>顶层概览文档结构检查缓存：路径 → (最后修改 ticks, 长度, 是否含 TestStatus + Waterfall 概览表)</summary>
        private static readonly ConcurrentDictionary<string, (long Ticks, long Length, bool Ok)> OverviewWorkbookCache =
            new ConcurrentDictionary<string, (long, long, bool)>(StringComparer.OrdinalIgnoreCase);

        /// <summary>项目名归一化时要去掉的非字母数字字符</summary>
        private static readonly Regex NonKeyChar = new Regex(@"[^a-z0-9]+", RegexOptions.CultureInvariant);

        /// <summary>测试项目名拆关键词</summary>
        private static readonly Regex WordSplit = new Regex(@"[^A-Za-z0-9]+", RegexOptions.CultureInvariant);

        /// <summary>老模板里标测试期间的标签（大小写不敏感）</summary>
        private static readonly string[] PeriodLabels = { "TEST PERIOD", "檢驗日期", "检验日期", "INSP", "TEST DATE", "DATE:" };

        /* ##################################  公开 API  ################################## */

        /// <summary>
        /// 找出报告文件夹根目录下的顶层概览文档（排除 ~$ 锁文件与 Report 子文件夹里的单份报告）。
        /// 不再要求文件名必须含「ORT Test Report」：只要文件就在这一层、内容含全部报告的概览数据
        /// （TestStatus + Waterfall 两张表）就算，名字少了个 Test 或缩写成「ORT Report」也能认出来。
        /// 多个候选时优先完全匹配 ORT Test Report 的，其余按原规则（文件名长度、再按文件名）。
        /// </summary>
        /// <param name="folder">报告文件夹</param>
        /// <returns>主表完整路径；找不到返回 null</returns>
        public static string LocateOrtWorkbook(string folder)
        {
            List<string> overviews = FindOverviewWorkbooks(folder);
            return overviews.Count > 0 ? overviews[0] : null;
        }

        /// <summary>
        /// 找出报告文件夹根目录下所有「顶层概览文档」：顶层 Excel（.xlsx/.xlsm/.xls，排除 ~$ 锁文件）
        /// 且内容同时含 TestStatus（所有测试项判定）和 Waterfall（所有报告日期/序列号概览）两张工作表。
        /// 返回按主表优先顺序（完全匹配 ORT Test Report → 文件名长度 → 文件名）排好；无候选返回空列表。
        /// </summary>
        public static List<string> FindOverviewWorkbooks(string folder)
        {
            var result = new List<string>();
            if (string.IsNullOrWhiteSpace(folder))
            {
                return result;
            }
            string[] files;
            try
            {
                files = Directory.GetFiles(folder);
            }
            catch (Exception ex)
            {
                Logger.Warn($"列举报告文件夹失败（{folder}）: {ex.Message}");
                return result;
            }
            foreach (string path in files)
            {
                string name = Path.GetFileName(path) ?? string.Empty;
                if (name.Length == 0 || name.StartsWith(LockPrefix, StringComparison.Ordinal))
                {
                    continue;
                }
                string ext = Path.GetExtension(name);
                if (!string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
                if (IsOverviewWorkbook(path))
                {
                    result.Add(path);
                }
            }
            result.Sort((left, right) =>
            {
                string a = Path.GetFileName(left);
                string b = Path.GetFileName(right);
                int strong = (OrtReportName.IsMatch(a) ? 0 : 1).CompareTo(OrtReportName.IsMatch(b) ? 0 : 1);
                if (strong != 0) return strong;
                int byLength = a.Length.CompareTo(b.Length);
                return byLength != 0 ? byLength : string.CompareOrdinal(a, b);
            });
            return result;
        }

        /// <summary>顶层概览文档的结构判定：同时有名称以 TestStatus / Waterfall 开头的概览表。</summary>
        private static bool IsOverviewWorkbook(string path)
        {
            try
            {
                var info = new FileInfo(path);
                if (!info.Exists)
                {
                    return false;
                }
                if (OverviewWorkbookCache.TryGetValue(path, out var cached)
                    && cached.Ticks == info.LastWriteTimeUtc.Ticks && cached.Length == info.Length)
                {
                    return cached.Ok;
                }
                bool ok = false;
                IWorkbook workbook = null;
                try
                {
                    workbook = OpenWorkbook(path);
                    ok = SheetByName(workbook, "TestStatus", true) != null
                         && SheetByName(workbook, "Waterfall", true) != null;
                }
                catch (Exception ex)
                {
                    Logger.Debug($"检查顶层报告文档结构失败（{path}）: {ex.Message}");
                }
                finally
                {
                    CloseQuietly(workbook);
                }
                OverviewWorkbookCache[path] = (info.LastWriteTimeUtc.Ticks, info.Length, ok);
                return ok;
            }
            catch (Exception ex)
            {
                Logger.Debug($"读取顶层报告文档信息失败（{path}）: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 从主表文件名推机种：「DQA ORT Test Report 2026.xlsx」→ DQA。
        /// 文件名里没有「ORT Test Report」标志时退回去掉扩展名的文件名。
        /// </summary>
        /// <param name="workbookPath">主表路径或文件名</param>
        /// <returns>机种名；无法判断时返回空字符串</returns>
        public static string ModelOf(string workbookPath)
        {
            if (string.IsNullOrWhiteSpace(workbookPath))
            {
                return string.Empty;
            }

            string baseName = Path.GetFileName(workbookPath);
            if (string.IsNullOrEmpty(baseName))
            {
                baseName = workbookPath.Trim();
            }

            Match match = ModelPrefix.Match(baseName);
            if (match.Success)
            {
                string model = match.Groups[1].Value.Trim();
                if (model.Length > 0)
                {
                    return model;
                }
            }

            Match generic = GenericReportPrefix.Match(baseName);
            if (generic.Success)
            {
                string model = generic.Groups[1].Value.Trim();
                if (model.Length > 0)
                {
                    return model;
                }
            }

            string stripped = Path.GetFileNameWithoutExtension(baseName);
            return (stripped ?? string.Empty).Trim();
        }

        /// <summary>
        /// 检查单个报告文件夹（两层校验），流程与 Python 的 analyze() 一致：
        /// 定位主表 → 机种 → 锁文件提示 → 打开工作簿 → Cover 的测试日期/结束日期
        /// → TestStatus 第一层 → Waterfall 日期 → Report 子文件夹第二层。
        /// 打不开主表、读表异常都只写进 Issues/Warnings，绝不向调用方抛异常。
        /// </summary>
        /// <param name="folder">报告文件夹（如 Data\2026-01\DQA ORT ...）</param>
        /// <param name="options">校验参数；为 null 时用默认值（两层都校验、容差 0 天）</param>
        /// <returns>检查结果；Issues 为空即通过（Ok = true）</returns>
        public static OrtReportCheckResult Analyze(string folder, OrtReportCheckOptions options)
        {
            OrtReportCheckOptions opts = options ?? new OrtReportCheckOptions();
            var result = new OrtReportCheckResult { RuleVersion = OrtReportCheckResult.CurrentRuleVersion };
            if (string.IsNullOrWhiteSpace(folder))
            {
                result.Issues.Add("报告文件夹路径为空");
                return result;
            }

            result.Folder = folder;
            result.Name = FolderName(folder);
            try
            {
                AnalyzeCore(folder, opts, result);
            }
            catch (Exception ex)
            {
                Logger.Warn($"检查报告文件夹失败（{folder}）: {ex.Message}");
                result.Issues.Add($"检查失败: {ex.Message}");
            }

            result.Ok = result.Issues.Count == 0;
            result.TestResult = ReportVerdictRules.TestResultOf(result.Items);
            // 人工判定 PASS：自动检查未通过但该报告文件夹在记录里有当前内容对应的人工通过记录时放行
            OrtReportManualPassStore.ApplyTo(result, opts.ManualPassStorePath);
            return result;
        }

        /// <summary>
        /// 只读 Cover / Waterfall 的关键信息（不跑两层校验、不打 zip）。
        /// </summary>
        /// <param name="folder">报告文件夹</param>
        /// <returns>机种 / 第一个 S/N / 开始日(yyyyMMdd) / 结束日 / 测试日期；找不到主表返回 null</returns>
        public static OrtReportFolderMeta ReadBasics(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder))
            {
                return null;
            }

            string workbookPath = LocateOrtWorkbook(folder);
            if (workbookPath == null)
            {
                return null;
            }

            OrtReportFolderMeta meta = new OrtReportFolderMeta { Model = ModelOf(workbookPath) };

            IWorkbook workbook;
            try
            {
                workbook = OpenWorkbook(workbookPath);
            }
            catch (Exception ex)
            {
                Logger.Warn($"打开报告主表失败（{workbookPath}）: {ex.Message}");
                return null;
            }

            try
            {
                FillBasics(workbook, CreateEvaluator(workbook), meta);
            }
            catch (Exception ex)
            {
                Logger.Warn($"读取报告主表基本信息失败（{workbookPath}）: {ex.Message}");
            }
            finally
            {
                CloseQuietly(workbook);
            }

            return meta;
        }

        /// <summary>
        /// 读上传要用的附加信息：测试人员英文名（Report 第一份的 F4）、真实 UUT 数量、工令，
        /// 并顺手把 Model / Sn / StartDate / EndDate / TestDate 一起补上，方便调用方一次拿全。
        /// 读不到的字段留空，任何情况下都不抛异常。
        /// </summary>
        /// <param name="folder">报告文件夹</param>
        /// <returns>附加信息；文件夹不可读时返回只含默认值的实例</returns>
        public static OrtReportFolderMeta ReadReportMeta(string folder)
        {
            var meta = new OrtReportFolderMeta();
            if (string.IsNullOrWhiteSpace(folder))
            {
                return meta;
            }

            try
            {
                ReadTesterName(folder, meta);
            }
            catch (Exception ex)
            {
                Logger.Warn($"读取报告文件 F4（测试人员）失败（{folder}）: {ex.Message}");
            }

            try
            {
                FillSnColumns(folder, meta);
            }
            catch (Exception ex)
            {
                Logger.Warn($"读取 Waterfall 的 S/N 列失败（{folder}）: {ex.Message}");
            }

            return meta;
        }

        /* ##################################  检查主流程  ################################## */

        /// <summary>
        /// Analyze 的主体：顺序、文本与 Python 的 analyze() 一致。
        /// </summary>
        private static void AnalyzeCore(string folder, OrtReportCheckOptions opts, OrtReportCheckResult result)
        {
            // 顶层报告文档按「就在报告文件夹这一层 + 内容含全部报告概览数据」识别，不再要求文件名完整；
            // 若同时有两份以上都符合条件，发出问题让用户处理（避免检查/上传拿错概览文档）。
            List<string> overviewWorkbooks = FindOverviewWorkbooks(folder);
            if (overviewWorkbooks.Count == 0)
            {
                result.Issues.Add("缺少顶层报告文档：报告文件夹根目录下需要包含全部报告概览数据的 Excel（至少含 TestStatus 与 Waterfall 工作表）");
                return;
            }
            if (overviewWorkbooks.Count > 1)
            {
                result.Issues.Add("发现多个顶层报告文档："
                    + string.Join("；", overviewWorkbooks.Select(p => Path.GetFileName(p)))
                    + "。请只保留一份包含全部报告概览数据的顶层文档，再点「刷新」重新检查");
            }
            string workbookPath = overviewWorkbooks[0];

            result.Model = ModelOf(workbookPath);

            // Excel 正在编辑（存在 ~$ 锁文件）时，读到的是最后一次保存的版本
            List<string> locks = FindLockFiles(folder);
            if (locks.Count > 0)
            {
                result.Warnings.Add(string.Format(CultureInfo.InvariantCulture,
                    "检测到 {0} 个 Excel 锁文件({1}), 该文件夹可能正被打开, 打包内容为最后一次保存的版本",
                    locks.Count, string.Join(", ", locks.Take(3))));
            }

            IWorkbook workbook;
            try
            {
                workbook = OpenWorkbook(workbookPath);
            }
            catch (Exception ex)
            {
                result.Issues.Add($"打开 {Path.GetFileName(workbookPath)} 失败: {ex.Message}");
                return;
            }

            try
            {
                IFormulaEvaluator evaluator = CreateEvaluator(workbook);

                // ---------- Cover：测试日期 / 结束时间 ----------
                ISheet coverSheet = SheetByName(workbook, "Cover") ?? FirstSheet(workbook);
                if (coverSheet != null)
                {
                    ReadCoverDates(new SheetView(coverSheet, evaluator), out string testDate, out string endDate);
                    result.TestDate = testDate;
                    result.EndDate = endDate;
                }

                // ---------- 第一层：TestStatus ----------
                List<RawTestItem> rawItems = new List<RawTestItem>();
                ISheet statusSheet = SheetByName(workbook, "TestStatus", true);
                if (statusSheet == null)
                {
                    if (opts.CheckLayer1)
                    {
                        result.Issues.Add("缺少 TestStatus 工作表");
                    }
                }
                else
                {
                    List<string> problems = new List<string>();
                    rawItems = ReadTestStatus(new SheetView(statusSheet, evaluator), problems);
                    if (opts.CheckLayer1)
                    {
                        result.Issues.AddRange(problems);
                    }
                }

                foreach (RawTestItem raw in rawItems)
                {
                    OrtReportTestItem item = JudgeTestItem(raw, opts);
                    if (string.Equals(item.Status, "NG", StringComparison.Ordinal))
                    {
                        result.Issues.Add($"第一层 TestStatus {ItemLabel(item)}: {item.Reason}");
                    }

                    result.Items.Add(item);
                }

                // ---------- Waterfall：项目日期 / S/N ----------
                WaterfallInfo waterfall = new WaterfallInfo();
                ISheet waterfallSheet = SheetByName(workbook, "Waterfall", true);
                if (waterfallSheet == null)
                {
                    result.Issues.Add("缺少 Waterfall 工作表");
                }
                else
                {
                    waterfall = ReadWaterfall(new SheetView(waterfallSheet, evaluator));
                    if (waterfall.DatesByItem.Count == 0)
                    {
                        result.Issues.Add("Waterfall 表里解析不到测试项目/日期");
                    }
                }

                result.Sn = waterfall.Sns.Count > 0 ? waterfall.Sns[0] : string.Empty;

                // 开始日期 = Waterfall 日期栏的第一天；取不到时退回各项测试的最早日期
                DateTime? firstDate = waterfall.FirstDate;
                if (!firstDate.HasValue && waterfall.DatesByItem.Count > 0)
                {
                    firstDate = EarliestItemDate(waterfall.DatesByItem);
                }

                result.StartDate = FmtNum(firstDate);

                // 报告开始日期（Waterfall 第一天）与计划开始日期：可以晚一点（允许范围内），
                // 但绝不允许早于计划开始日期。只有调用方提供了 PlanStartDate（检查完成情况/自动上传）才校验。
                if (!string.IsNullOrWhiteSpace(opts.PlanStartDate) && !string.IsNullOrWhiteSpace(result.StartDate))
                {
                    if (!OrtStartDateRules.IsReportStartAllowed(opts.PlanStartDate, result.StartDate,
                            opts.PlanStartGraceDays, out string startReason))
                    {
                        result.Issues.Add("报告开始日期与计划开始日期校验：" + startReason);
                    }
                    else if (startReason.Length > 0)
                    {
                        result.Warnings.Add(startReason);
                    }
                }

                // ---------- 第二层：Report 子文件夹 ----------
                string reportDir = FindReportDir(folder);
                if (reportDir == null)
                {
                    if (opts.CheckLayer2)
                    {
                        result.Issues.Add("缺少 Report 子文件夹");
                    }
                }
                else if (opts.CheckLayer2)
                {
                    var reportLinksByRow = new Dictionary<int, string>();
                    foreach (RawTestItem raw in rawItems)
                    {
                        if (!string.IsNullOrWhiteSpace(raw.ReportLink))
                        {
                            reportLinksByRow[raw.Row] = raw.ReportLink;
                        }
                    }
                    CheckReports(reportDir, waterfall, opts, result, reportLinksByRow);
                }
            }
            finally
            {
                CloseQuietly(workbook);
            }
        }

        /// <summary>
        /// 第二层：每个测试项目到 Report 里找报告文件，读 F6 与 Waterfall 日期比对。
        /// </summary>
        private static void CheckReports(string reportDir, WaterfallInfo waterfall,
            OrtReportCheckOptions opts, OrtReportCheckResult result,
            IReadOnlyDictionary<int, string> reportLinksByRow = null)
        {
            foreach (OrtReportTestItem item in result.Items)
            {
                string label = $"{item.Sub} {item.Name}";
                string hyperlink = null;
                reportLinksByRow?.TryGetValue(item.Row, out hyperlink);
                string fileName = MatchReportFile(reportDir, item.Sub, item.Name, hyperlink);
                if (fileName == null)
                {
                    item.ReportFile = string.Empty;
                    item.Status = "NG";
                    item.Reason = AppendReason(item.Reason, "Report 里缺少该项目文件");
                    result.Issues.Add($"第二层 缺少报告文件: {label}");
                    continue;
                }

                item.ReportFile = fileName;
                string fullPath = Path.Combine(reportDir, fileName);

                // Burn-In 报告现场有两种格式：Excel 和 PDF。只有 PDF 时无法读 Excel 的 F6，
                // 但 PDF 本身是有效报告文件，按通过处理（不比对 F6 开始日），并保留一条提示。
                if (string.Equals(Path.GetExtension(fileName), ".pdf", StringComparison.OrdinalIgnoreCase))
                {
                    long pdfLength;
                    try
                    {
                        pdfLength = new FileInfo(fullPath).Length;
                    }
                    catch (Exception ex)
                    {
                        pdfLength = 0;
                        Logger.Warn($"读取 PDF 报告文件信息失败（{fullPath}）: {ex.Message}");
                    }
                    if (pdfLength <= 0)
                    {
                        item.Status = "NG";
                        item.Reason = AppendReason(item.Reason, "PDF 报告文件为空或读不到");
                        result.Issues.Add($"第二层 {label} 的 PDF 报告文件为空或读不到: {fileName}");
                        continue;
                    }

                    List<DateTime> pdfWaterfallDates = WaterfallDatesFor(waterfall, item.Name);
                    item.WaterfallDate = pdfWaterfallDates != null && pdfWaterfallDates.Count > 0
                        ? FmtDate(pdfWaterfallDates[0])
                        : string.Empty;
                    if (pdfWaterfallDates == null || pdfWaterfallDates.Count == 0)
                    {
                        item.Status = "NG";
                        item.Reason = AppendReason(item.Reason, "Waterfall 找不到该项目日期");
                        result.Issues.Add($"第二层 {label} 在 Waterfall 中找不到对应项目");
                        continue;
                    }

                    string notice = $"第二层 {label} 的报告为 PDF（{fileName}），按有效报告文件接受，未比对 F6 开始日";
                    if (!result.Warnings.Contains(notice))
                    {
                        result.Warnings.Add(notice);
                    }
                    continue;
                }

                DateTime? start;
                object rawStart;
                try
                {
                    Tuple<DateTime?, object> period = ReadPeriodStart(fullPath);
                    start = period.Item1;
                    rawStart = period.Item2;
                }
                catch (Exception ex)
                {
                    item.Status = "NG";
                    item.Reason = AppendReason(item.Reason, "读取 F6 失败: " + ex.Message);
                    result.Issues.Add($"第二层 {label} 读取 F6 失败: {ex.Message}");
                    continue;
                }

                item.ReportStart = FmtDate(start);
                if (!start.HasValue)
                {
                    item.Status = "NG";
                    item.Reason = AppendReason(item.Reason, "F6 不是有效日期(" + PyRepr(rawStart) + ")");
                    result.Issues.Add($"第二层 {label} 的 F6 不是有效日期: {PyRepr(rawStart)}");
                    continue;
                }

                List<DateTime> waterfallDates = WaterfallDatesFor(waterfall, item.Name);
                item.WaterfallDate = waterfallDates != null && waterfallDates.Count > 0
                    ? FmtDate(waterfallDates[0])
                    : string.Empty;

                if (waterfallDates == null || waterfallDates.Count == 0)
                {
                    item.Status = "NG";
                    item.Reason = AppendReason(item.Reason, "Waterfall 找不到该项目日期");
                    result.Issues.Add($"第二层 {label} 在 Waterfall 中找不到对应项目");
                    continue;
                }

                DateTime earliest = waterfallDates[0];
                int delta = (earliest - start.Value).Days;
                if (delta > opts.StartToleranceDays)
                {
                    item.Status = "NG";
                    item.Reason = AppendReason(item.Reason,
                        $"报告开始日 {FmtDate(start)} 早于 Waterfall {FmtDate(earliest)} ({delta} 天)");
                    result.Issues.Add(
                        $"第二层 {label} 开始日 {FmtDate(start)} 早于 Waterfall {FmtDate(earliest)} ({delta} 天)");
                }
            }
        }

        /// <summary>
        /// 第一层判定：TOTAL 非空、UNITS 非空、TOTAL 与 UNITS/FAIL 对得上，严格模式还要求 FAIL = 0。
        /// </summary>
        private static OrtReportTestItem JudgeTestItem(RawTestItem raw, OrtReportCheckOptions opts)
        {
            var item = new OrtReportTestItem
            {
                Row = raw.Row,
                Sub = SubLabel(raw.Sub),
                Name = raw.Name,
                UnitsText = DisplayText(raw.Units),
                TotalText = DisplayText(raw.Total),
                FailText = DisplayText(raw.Fail),
            };

            double? units = ToNumber(raw.Units);
            double? total = ToNumber(raw.Total);
            double fail = ToNumber(raw.Fail) ?? 0.0;

            item.Status = "OK";
            item.Reason = string.Empty;

            if (!opts.CheckLayer1)
            {
                return item;
            }

            if (!total.HasValue)
            {
                item.Status = "NG";
                item.Reason = "TOTAL 为空";
            }
            else if (!units.HasValue)
            {
                item.Status = "NG";
                item.Reason = "UNITS UNDER TEST 为空";
            }
            else if (total.Value != units.Value && (total.Value + fail) != units.Value)
            {
                item.Status = "NG";
                item.Reason = string.Format(CultureInfo.InvariantCulture,
                    "TOTAL({0}) != UNITS({1}) 且 TOTAL+FAIL({2}+{3}={4}) != UNITS",
                    G(total.Value), G(units.Value), G(total.Value), G(fail), G(total.Value + fail));
            }
            else if (opts.StrictTotal && total.Value == units.Value && fail > 0)
            {
                item.Status = "NG";
                item.Reason = string.Format(CultureInfo.InvariantCulture,
                    "TOTAL({0}) == UNITS({1}) 但 FAIL({2}) > 0", G(total.Value), G(units.Value), G(fail));
            }

            return item;
        }

        /* ##################################  报告解析（移植段）  ################################## */

        /// <summary>TestStatus 里的一行原始值（Sub/Units/Total/Fail 保留原始对象，便于数值判定）</summary>
        private sealed class RawTestItem
        {
            public int Row { get; set; }

            public object Sub { get; set; }

            public string Name { get; set; }

            /// <summary>TestStatus 对应测试项目单元格的 Excel 超链接地址（原样，未解码）</summary>
            public string ReportLink { get; set; } = string.Empty;

            public object Units { get; set; }

            public object Total { get; set; }

            public object Fail { get; set; }
        }

        /// <summary>Waterfall 解析结果</summary>
        private sealed class WaterfallInfo
        {
            /// <summary>项目归属键 → 该项目出现过的日期（升序）</summary>
            public Dictionary<string, List<DateTime>> DatesByItem { get; } =
                new Dictionary<string, List<DateTime>>(StringComparer.Ordinal);

            /// <summary>项目归属键 → 项目名原文（第一次出现的那份）</summary>
            public Dictionary<string, string> NamesByKey { get; } =
                new Dictionary<string, string>(StringComparer.Ordinal);

            /// <summary>Waterfall 里 S/N 列的文字，按行顺序</summary>
            public List<string> Sns { get; } = new List<string>();

            /// <summary>日期行最左边那一格（Waterfall 的起始日）</summary>
            public DateTime? FirstDate { get; set; }
        }

        /// <summary>
        /// 读 TestStatus 的数据行：表头用文本定位，任一定位不到就整条 NG。
        /// </summary>
        private static List<RawTestItem> ReadTestStatus(SheetView view, List<string> problems)
        {
            var items = new List<RawTestItem>();

            int unitRow, unitCol, subRow, subCol, itemRow, itemCol, totalRow, totalCol, failRow, failCol;
            bool hasUnits = TryFindCell(view, new[] { "UNITS", "UNDER" }, out unitRow, out unitCol);
            bool hasSub = TryFindCell(view, new[] { "SUB" }, out subRow, out subCol);
            bool hasItem = TryFindCell(view, new[] { "TEST", "ITEM" }, out itemRow, out itemCol);
            // 不能用 Contains 找 TOTAL / FAIL：模板的列标题区里，
            // 「UNITS UNTESTED (FAILED IN PRIOR TESTS)」「% OF FAIL」都出现在真正的「FAIL」列左边，
            // 子串匹配会选中 H 列（先前失败未测数）或 J 列（失败率），把测试结果读成空或误判。
            bool hasTotal = TryFindStatusHeader(view, "TOTAL", out totalRow, out totalCol);
            bool hasFail = TryFindStatusHeader(view, "FAIL", out failRow, out failCol);

            var missing = new List<string>();
            if (!hasUnits)
            {
                missing.Add("UNITS UNDER TEST");
            }

            if (!hasSub)
            {
                missing.Add("SUB NO.");
            }

            if (!hasItem)
            {
                missing.Add("TEST ITEMS");
            }

            if (!hasTotal)
            {
                missing.Add("TOTAL");
            }

            if (!hasFail)
            {
                missing.Add("FAIL");
            }

            if (missing.Count > 0)
            {
                problems.Add("TestStatus 表头定位失败: 缺少 " + string.Join("/", missing));
                return items;
            }

            int firstRow = Math.Max(unitRow, Math.Max(totalRow, failRow)) + 1;
            for (int row = firstRow; row <= view.MaxRow; row++)
            {
                object sub = view.Value(row, subCol);
                object nameValue = view.Value(row, itemCol);
                if (IsBlank(sub) || IsBlank(nameValue))
                {
                    continue;
                }

                string name = DisplayText(nameValue).Trim();
                if (name.Length == 0)
                {
                    continue;
                }

                if (string.Equals(name, "total", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                string reportLink = view.HyperlinkAddress(row, itemCol);
                if (string.IsNullOrWhiteSpace(reportLink))
                {
                    // 极少数报告把超链接放在同一行的其它单元格；只接受指向报告文件的链接
                    for (int col = 1; col <= Math.Min(view.MaxColumn, 30); col++)
                    {
                        if (col == itemCol)
                        {
                            continue;
                        }
                        string other = view.HyperlinkAddress(row, col);
                        if (LooksLikeReportFileLink(other))
                        {
                            reportLink = other;
                            break;
                        }
                    }
                }

                items.Add(new RawTestItem
                {
                    Row = row,
                    Sub = sub,
                    Name = name,
                    ReportLink = reportLink ?? string.Empty,
                    Units = view.Value(row, unitCol),
                    Total = view.Value(row, totalCol),
                    Fail = view.Value(row, failCol),
                });
            }

            if (items.Count == 0)
            {
                problems.Add("TestStatus 表里没有解析到任何测试项目");
            }

            return items;
        }

        /// <summary>
        /// 子编号文本化：1.2000000000000002 → "1.2"（最多 4 位小数，去掉末尾 0）。
        /// </summary>
        private static string SubLabel(object sub)
        {
            if (sub == null)
            {
                return string.Empty;
            }

            if (sub is double number)
            {
                string text = number.ToString("F4", CultureInfo.InvariantCulture).TrimEnd('0').TrimEnd('.');
                return text.Length > 0 ? text : "0";
            }

            if (sub is int intValue)
            {
                return intValue.ToString(CultureInfo.InvariantCulture);
            }

            return DisplayText(sub).Trim();
        }

        /// <summary>
        /// 读 Waterfall：先找 S/N 表头，再找日期行与日期列，数据从日期行下一行开始扫描。
        /// </summary>
        private static WaterfallInfo ReadWaterfall(SheetView view)
        {
            var info = new WaterfallInfo();
            if (view == null || view.MaxRow <= 0)
            {
                return info;
            }

            // 1) 优先精确匹配 "S/N" 表头
            int snRow = 0;
            int snCol = 0;
            for (int row = 1; row <= Math.Min(view.MaxRow, 40); row++)
            {
                for (int col = 1; col <= Math.Min(view.MaxColumn, 30); col++)
                {
                    if (view.Value(row, col) is string text)
                    {
                        string upper = text.Trim().ToUpperInvariant();
                        if (upper == "S/N" || upper == "SN" || upper == "S / N")
                        {
                            snRow = row;
                            snCol = col;
                            break;
                        }
                    }
                }

                if (snCol > 0)
                {
                    break;
                }
            }

            // 2) 放宽成「文本里含 S/N」
            bool hasSnHeader = snCol > 0;
            if (!hasSnHeader && TryFindCell(view, new[] { "S/N" }, out int foundRow, out int foundCol))
            {
                snRow = foundRow;
                snCol = foundCol;
                hasSnHeader = true;
            }

            // 3) 日期行：S/N 表头所在行里有日期就优先它
            int dateRow = 0;
            if (hasSnHeader)
            {
                for (int col = 1; col <= view.MaxColumn; col++)
                {
                    if (ParseDate(view.Value(snRow, col)).HasValue)
                    {
                        dateRow = snRow;
                        break;
                    }
                }
            }

            // 4) 否则找前 30 行里「至少 2 个日期格」的那一行
            if (dateRow == 0)
            {
                for (int row = 1; row <= Math.Min(view.MaxRow, 30); row++)
                {
                    int hits = 0;
                    for (int col = 1; col <= view.MaxColumn; col++)
                    {
                        if (ParseDate(view.Value(row, col)).HasValue)
                        {
                            hits++;
                        }
                    }

                    if (hits >= 2)
                    {
                        dateRow = row;
                        break;
                    }
                }
            }

            if (dateRow == 0)
            {
                return info;
            }

            // 5) 日期列 = 日期行里所有能解析成日期的列
            SortedDictionary<int, DateTime> dateCols = new SortedDictionary<int, DateTime>();
            for (int col = 1; col <= view.MaxColumn; col++)
            {
                DateTime? date = ParseDate(view.Value(dateRow, col));
                if (date.HasValue)
                {
                    dateCols[col] = date.Value;
                }
            }

            if (dateCols.Count == 0)
            {
                return info;
            }

            info.FirstDate = dateCols.Values.First();
            int snColumn = hasSnHeader ? snCol : 4;

            // 6) 数据行：S/N 列收 SN，日期列里的文字按 norm_key 归组登记日期
            for (int row = dateRow + 1; row <= view.MaxRow; row++)
            {
                for (int col = 1; col <= view.MaxColumn; col++)
                {
                    if (!(view.Value(row, col) is string rawText))
                    {
                        continue;
                    }

                    string text = rawText.Trim();
                    if (text.Length == 0 || ParseDate(text).HasValue)
                    {
                        continue;
                    }

                    string lower = text.ToLowerInvariant();
                    if (lower == "config" || lower == "s/n" || lower == "sn"
                        || lower == "no." || lower == "uut s/n")
                    {
                        continue;
                    }

                    if (col == snColumn)
                    {
                        info.Sns.Add(text);
                        continue;
                    }

                    if (!dateCols.TryGetValue(col, out DateTime date))
                    {
                        continue;
                    }

                    string key = ItemKey(text);
                    if (key.Length == 0)
                    {
                        continue;
                    }

                    if (!info.NamesByKey.ContainsKey(key))
                    {
                        info.NamesByKey[key] = text;
                    }

                    if (!info.DatesByItem.TryGetValue(key, out List<DateTime> dates))
                    {
                        dates = new List<DateTime>();
                        info.DatesByItem[key] = dates;
                    }

                    if (!dates.Contains(date))
                    {
                        dates.Add(date);
                    }
                }
            }

            foreach (List<DateTime> dates in info.DatesByItem.Values)
            {
                dates.Sort();
            }

            return info;
        }

        /// <summary>
        /// 项目名归一化：按词拆分（空白、连字符、下划线、标点等作分隔）后小写拼接，
        /// 只去掉 ORT / TEST / REPORT 这类独立的噪声词。
        /// 不能直接对整串做 Replace("ort"/"test")：那样会把 Report 去掉 ort 变成 rep，
        /// 导致 TestStatus 的「ORT Burn-In Test Report」和 Waterfall 的「Burn In Test」对不上。
        /// </summary>
        private static string NormKey(string name)
        {
            string[] words = WordSplit.Split((name ?? string.Empty).ToLowerInvariant());
            return string.Concat(words.Where(word => word.Length > 0
                && word != "ort" && word != "test" && word != "tests"
                && word != "report" && word != "reports"));
        }

        /// <summary>
        /// 测试项目匹配键：在 NormKey 的基础上把 EMI 的常见写法归成同一个键。
        /// 「Conducted Emission Test」和「Conducted EMI Measurement」都算 Conducted EMI，
        /// 这样 TestStatus 的项目名和 Waterfall 里的写法不同也能对上日期；单独的「EMI Test」也归入该类。
        /// </summary>
        private static string ItemKey(string name)
        {
            string key = NormKey(name);
            if (key.Length == 0)
            {
                return key;
            }
            if (key == "emi"
                || (key.Contains("conducted") && (key.Contains("emi") || key.Contains("emission"))))
            {
                return "conductedemi";
            }
            return key;
        }

        /// <summary>
        /// 按 TestStatus 的项目名取 Waterfall 对应日期：
        /// 1) 先按归一化项目键精确命中（ORT Burn-In Test Report / Burn In Test 都是 burnin）；
        /// 2) 报告里同一项目的写法确实变了（如多了 168H、EMI/EMISSION 等），再尝试唯一的包含关系；
        /// 有多个可能时不猜，让检查报出「Waterfall 找不到」。
        /// </summary>
        private static List<DateTime> WaterfallDatesFor(WaterfallInfo waterfall, string itemName)
        {
            if (waterfall == null)
            {
                return null;
            }
            string key = ItemKey(itemName);
            if (key.Length > 0 && waterfall.DatesByItem.TryGetValue(key, out List<DateTime> exact))
            {
                return exact;
            }
            if (key.Length < 4)
            {
                return null;
            }
            string matchedKey = null;
            foreach (string candidate in waterfall.DatesByItem.Keys)
            {
                if (candidate.Length < 4)
                {
                    continue;
                }
                if (candidate.IndexOf(key, StringComparison.Ordinal) < 0
                    && key.IndexOf(candidate, StringComparison.Ordinal) < 0)
                {
                    continue;
                }
                if (matchedKey != null && !string.Equals(matchedKey, candidate, StringComparison.Ordinal))
                {
                    return null; // 包含多个 Waterfall 项目，不能猜
                }
                matchedKey = candidate;
            }
            return matchedKey != null && waterfall.DatesByItem.TryGetValue(matchedKey, out List<DateTime> found)
                ? found
                : null;
        }

        /// <summary>Cover 的测试日期与结束日期（「APPROVED BY」同行右侧含 DATE 的表头，其下方第一个非空值）</summary>
        private static void ReadCoverDates(SheetView cover, out string testDate, out string endDate)
        {
            testDate = string.Empty;
            endDate = string.Empty;
            if (cover == null)
            {
                return;
            }

            if (TryFindCell(cover, new[] { "TEST DATE" }, out int labelRow, out int labelCol))
            {
                object value = ValueRight(cover, labelRow, labelCol);
                if (value != null)
                {
                    testDate = DisplayText(value).Trim();
                }
            }

            if (!TryFindCell(cover, new[] { "APPROVED BY" }, out labelRow, out labelCol))
            {
                return;
            }

            int dateHeaderRow = 0;
            int dateHeaderCol = 0;
            int lastCol = Math.Min(cover.MaxColumn, 40);
            for (int col = labelCol; col <= lastCol; col++)
            {
                if (cover.Value(labelRow, col) is string text
                    && text.ToUpperInvariant().IndexOf("DATE", StringComparison.Ordinal) >= 0)
                {
                    dateHeaderRow = labelRow;
                    dateHeaderCol = col;
                    break;
                }
            }

            if (dateHeaderCol == 0)
            {
                return;
            }

            object dateValue = ValueBelow(cover, dateHeaderRow, dateHeaderCol);
            string numeric = FmtNum(ParseDate(dateValue));
            endDate = numeric.Length > 0
                ? numeric
                : (dateValue == null ? string.Empty : DisplayText(dateValue).Trim());
        }

        /// <summary>把 Cover / Waterfall 能拿到的字段填进 meta（Model 由调用方先填好）</summary>
        private static void FillBasics(IWorkbook workbook, IFormulaEvaluator evaluator, OrtReportFolderMeta meta)
        {
            if (workbook == null || meta == null)
            {
                return;
            }

            ISheet coverSheet = SheetByName(workbook, "Cover") ?? FirstSheet(workbook);
            if (coverSheet != null)
            {
                ReadCoverDates(new SheetView(coverSheet, evaluator), out string testDate, out string endDate);
                meta.TestDate = testDate;
                meta.EndDate = endDate;
            }

            ISheet waterfallSheet = SheetByName(workbook, "Waterfall", true);
            if (waterfallSheet == null)
            {
                return;
            }

            WaterfallInfo waterfall = ReadWaterfall(new SheetView(waterfallSheet, evaluator));
            meta.Sn = waterfall.Sns.Count > 0 ? waterfall.Sns[0] : string.Empty;
            DateTime? firstDate = waterfall.FirstDate ?? EarliestItemDate(waterfall.DatesByItem);
            meta.StartDate = FmtNum(firstDate);
        }

        /// <summary>补 Model / Sn / 开始日 / 结束日 / 测试日，并统计 Waterfall 里的 S/N 与工令</summary>
        private static void FillSnColumns(string folder, OrtReportFolderMeta meta)
        {
            string workbookPath = LocateOrtWorkbook(folder);
            if (workbookPath == null)
            {
                return;
            }

            IWorkbook workbook;
            try
            {
                workbook = OpenWorkbook(workbookPath);
            }
            catch (Exception ex)
            {
                Logger.Warn($"打开报告主表失败（{workbookPath}）: {ex.Message}");
                return;
            }

            try
            {
                IFormulaEvaluator evaluator = CreateEvaluator(workbook);
                FillBasics(workbook, evaluator, meta);

                ISheet waterfallSheet = SheetByName(workbook, "Waterfall", true);
                if (waterfallSheet == null)
                {
                    return;
                }

                SheetView view = new SheetView(waterfallSheet, evaluator);

                // 找 S/N 表头（与 Python 一致：只认精确的 S/N / SN / S / N，前 40 行 × 30 列）
                int snRow = 0;
                int snCol = 0;
                for (int row = 1; row <= Math.Min(view.MaxRow, 40); row++)
                {
                    for (int col = 1; col <= Math.Min(view.MaxColumn, 30); col++)
                    {
                        if (view.Value(row, col) is string text)
                        {
                            string upper = text.Trim().ToUpperInvariant();
                            if (upper == "S/N" || upper == "SN" || upper == "S / N")
                            {
                                snRow = row;
                                snCol = col;
                                break;
                            }
                        }
                    }

                    if (snCol > 0)
                    {
                        break;
                    }
                }

                if (snCol == 0)
                {
                    return;
                }

                // 每个 UUT 一行（带测试项目）；没有测试项目的那行是工令
                for (int row = snRow + 1; row <= view.MaxRow; row++)
                {
                    object value = view.Value(row, snCol);
                    if (IsBlank(value))
                    {
                        continue;
                    }

                    bool hasItem = false;
                    for (int col = 1; col <= view.MaxColumn; col++)
                    {
                        if (col == snCol)
                        {
                            continue;
                        }

                        if (view.Value(row, col) is string other
                            && other.Trim().Length > 0
                            && !ParseDate(other).HasValue)
                        {
                            hasItem = true;
                            break;
                        }
                    }

                    if (hasItem)
                    {
                        meta.SnList.Add(DisplayText(value).Trim());
                    }
                    else if (meta.WorkOrder.Length == 0)
                    {
                        meta.WorkOrder = DisplayText(value).Trim();
                    }
                }

                meta.Qty = meta.SnList.Count;
            }
            finally
            {
                CloseQuietly(workbook);
            }
        }

        /// <summary>Report 第一份报告 F4 的测试人员英文名（F4 空时按 TESTED BY 标签向右找）</summary>
        private static void ReadTesterName(string folder, OrtReportFolderMeta meta)
        {
            string reportDir = FindReportDir(folder);
            if (reportDir == null)
            {
                return;
            }

            string[] files;
            try
            {
                files = Directory.GetFiles(reportDir);
            }
            catch (Exception ex)
            {
                Logger.Warn($"列举 Report 子文件夹失败（{reportDir}）: {ex.Message}");
                return;
            }

            string first = files
                .Select(Path.GetFileName)
                .Where(name => !string.IsNullOrEmpty(name))
                .Where(name => !name.StartsWith(LockPrefix, StringComparison.Ordinal))
                .Where(name =>
                {
                    string extension = Path.GetExtension(name).ToLowerInvariant();
                    return extension == ".xlsx" || extension == ".xlsm" || extension == ".xls";
                })
                .OrderBy(name => name, StringComparer.Ordinal)
                .FirstOrDefault();

            if (first == null)
            {
                return;
            }

            string path = Path.Combine(reportDir, first);
            IWorkbook workbook;
            try
            {
                workbook = OpenWorkbook(path);
            }
            catch (Exception ex)
            {
                Logger.Warn($"打开报告文件失败（{path}）: {ex.Message}");
                return;
            }

            try
            {
                ISheet sheet = FirstSheet(workbook);
                if (sheet == null)
                {
                    return;
                }

                SheetView view = new SheetView(sheet, CreateEvaluator(workbook));
                object value = view.Value(4, 4); // F4
                if (IsBlank(value))
                {
                    int row = 0;
                    int col = 0;
                    for (int r = 1; r <= 12; r++)
                    {
                        for (int c = 1; c <= 12; c++)
                        {
                            if (view.Value(r, c) is string text
                                && text.ToUpperInvariant().IndexOf("TESTED BY", StringComparison.Ordinal) >= 0)
                            {
                                row = r;
                                col = c;
                                break;
                            }
                        }

                        if (col > 0)
                        {
                            break;
                        }
                    }

                    if (col > 0)
                    {
                        value = ValueRight(view, row, col, 12);
                    }
                }

                if (value != null)
                {
                    meta.TesterName = DisplayText(value).Trim();
                }
            }
            finally
            {
                CloseQuietly(workbook);
            }
        }

        /* ##################################  报告文件 F6  ################################## */

        /// <summary>
        /// 读报告文件的 F6（TEST PERIOD 起始日）。返回 (解析出的日期, 原始值)。
        /// .xls 走 HSSF 读前 20 行 × 13 列做标签兜底；.xlsx/.xlsm 读第一张表 F6，
        /// 空则按 TEST PERIOD 表头向右取，再不就按 TEST PERIOD / 檢驗日期 等标签兜底。
        /// </summary>
        private static Tuple<DateTime?, object> ReadPeriodStart(string path)
        {
            string extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension == ".xls" || extension == ".xlsb")
            {
                List<List<object>> grid = ReadGridFromFile(path, 20, 13);
                object f6 = grid.Count > 5 && grid[5].Count > 5 ? grid[5][5] : null;
                DateTime? direct = ParseDate(f6);
                if (direct.HasValue)
                {
                    return Tuple.Create<DateTime?, object>(direct, f6);
                }

                string raw = PeriodFromGrid(grid);
                return Tuple.Create(ParseDate(raw), (object)raw);
            }

            IWorkbook workbook;
            try
            {
                workbook = OpenWorkbook(path);
            }
            catch (Exception ex)
            {
                // 与 Python 一致：新格式打不开就当作读不了
                throw new InvalidOperationException($"读不了 {Path.GetFileName(path)}: {ex.Message}", ex);
            }

            try
            {
                ISheet sheet = FirstSheet(workbook);
                if (sheet == null)
                {
                    return Tuple.Create<DateTime?, object>(null, null);
                }

                SheetView view = new SheetView(sheet, CreateEvaluator(workbook));
                object value = view.Value(6, 6); // F6
                if (IsBlank(value))
                {
                    int headerRow = 0;
                    int headerCol = 0;
                    int lastRow = Math.Min(15, view.MaxRow);
                    int lastCol = Math.Min(10, view.MaxColumn);
                    for (int row = 1; row <= lastRow; row++)
                    {
                        for (int col = 1; col <= lastCol; col++)
                        {
                            if (view.Value(row, col) is string text
                                && text.ToUpperInvariant().IndexOf("TEST PERIOD", StringComparison.Ordinal) >= 0)
                            {
                                headerRow = row;
                                headerCol = col;
                                break;
                            }
                        }

                        if (headerCol > 0)
                        {
                            break;
                        }
                    }

                    if (headerCol > 0)
                    {
                        value = ValueRight(view, headerRow, headerCol, 10);
                    }
                }

                DateTime? date = ParseDate(value);
                if (date.HasValue)
                {
                    return Tuple.Create<DateTime?, object>(date, value);
                }

                // 兜底：前 20 行 × 13 列里按标签找日期
                string raw = PeriodFromGrid(ReadGrid(view, 20, 13));
                return Tuple.Create(ParseDate(raw), (object)raw);
            }
            finally
            {
                CloseQuietly(workbook);
            }
        }

        /// <summary>
        /// 在二维网格里按「TEST PERIOD / 檢驗日期 / Insp.Date」这类标签找测试开始日期文本。
        /// </summary>
        private static string PeriodFromGrid(List<List<object>> grid)
        {
            if (grid == null)
            {
                return null;
            }

            foreach (List<object> row in grid)
            {
                if (row == null)
                {
                    continue;
                }

                foreach (object value in row)
                {
                    if (!(value is string text))
                    {
                        continue;
                    }

                    string upper = text.ToUpperInvariant();
                    bool hit = false;
                    foreach (string label in PeriodLabels)
                    {
                        if (upper.IndexOf(label, StringComparison.Ordinal) >= 0)
                        {
                            hit = true;
                            break;
                        }
                    }

                    if (!hit)
                    {
                        continue;
                    }

                    Match match = DateInText.Match(text);
                    if (match.Success)
                    {
                        return match.Groups[1].Value;
                    }
                }
            }

            return null;
        }

        /// <summary>从文件里读前若干行 × 若干列（.xls 兜底用）；文件打不开时抛出中文异常</summary>
        private static List<List<object>> ReadGridFromFile(string path, int rows, int cols)
        {
            IWorkbook workbook;
            try
            {
                workbook = OpenWorkbook(path);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"读不了 {Path.GetFileName(path)}: {ex.Message}", ex);
            }

            try
            {
                ISheet sheet = FirstSheet(workbook);
                return ReadGrid(sheet == null ? null : new SheetView(sheet, CreateEvaluator(workbook)), rows, cols);
            }
            finally
            {
                CloseQuietly(workbook);
            }
        }

        /// <summary>把表的前 rows 行 × cols 列读成二维列表（行列从 1 开始，超出范围就不读）</summary>
        private static List<List<object>> ReadGrid(SheetView view, int rows, int cols)
        {
            var grid = new List<List<object>>();
            if (view == null)
            {
                return grid;
            }

            int lastRow = rows <= 0 ? view.MaxRow : Math.Min(rows, view.MaxRow);
            int lastCol = cols <= 0 ? view.MaxColumn : Math.Min(cols, view.MaxColumn);
            for (int row = 1; row <= lastRow; row++)
            {
                var line = new List<object>();
                for (int col = 1; col <= lastCol; col++)
                {
                    line.Add(view.Value(row, col));
                }

                grid.Add(line);
            }

            return grid;
        }

        /* ##################################  报告文件匹配  ################################## */

        /// <summary>
        /// 在 Report 子文件夹里找某个测试项目的报告文件：
        /// 1) TestStatus 该项的超链接指向的文件优先（同项目多份同名/相似报告时，以表里的链接为准）；
        /// 2) 链接缺失/断了，再按 TestStatus 的项目名（归一化名称包含 → 名称关键词全覆盖）匹配；
        ///    报告文件开头的子编号在 TestStatus 里可能重排，所以子编号前缀只作最后兜底；
        /// 同一匹配层有多份时，最后修改日期最新的那版优先（时间相同再优先 Excel、短文件名）。
        /// </summary>
        private static string MatchReportFile(string reportDir, string subLabel, string itemName,
            string hyperlink = null)
        {
            if (string.IsNullOrWhiteSpace(reportDir) || !Directory.Exists(reportDir))
            {
                return null;
            }

            string[] all;
            try
            {
                all = Directory.GetFiles(reportDir);
            }
            catch (Exception ex)
            {
                Logger.Warn($"列举 Report 子文件夹失败（{reportDir}）: {ex.Message}");
                return null;
            }

            bool allowPdf = IsPdfAllowedReportItem(itemName);
            string[] files = all
                .Select(Path.GetFileName)
                .Where(name => !string.IsNullOrEmpty(name))
                .Where(name => !name.StartsWith(LockPrefix, StringComparison.Ordinal))
                .Where(name =>
                {
                    string extension = Path.GetExtension(name).ToLowerInvariant();
                    return extension == ".xlsx" || extension == ".xls"
                           || (allowPdf && extension == ".pdf");
                })
                .OrderBy(name => name, StringComparer.OrdinalIgnoreCase)
                .ToArray();

            if (files.Length == 0)
            {
                return null;
            }

            // 0) TestStatus 对应测试项目的超链接 > 任何文件名/日期规则
            string linked = ResolveLinkedReportFile(hyperlink, files);
            if (linked != null)
            {
                return linked;
            }

            // 1) 以 TestStatus 的测试项目名称为准：归一化名称包含
            string key = ItemKey(itemName);
            if (key.Length > 0)
            {
                string[] byName = files
                    .Where(file => NormKey(Path.GetFileNameWithoutExtension(file))
                        .IndexOf(key, StringComparison.Ordinal) >= 0)
                    .ToArray();
                if (byName.Length > 0)
                {
                    return PickNewestReportFile(reportDir, byName);
                }
            }

            // 2) 名称关键词全覆盖（忽略 ort / test / report 这类噪声词）
            string[] words = WordSplit.Split((itemName ?? string.Empty).ToLowerInvariant())
                .Where(word => word.Length > 2)
                .Where(word => word != "ort" && word != "test" && word != "report")
                .ToArray();
            // Conducted Emission Test / Conducted EMI Measurement：只要求同时有 conducted 与 emi，
            // 不再被末尾的 measurement / emission 等不同用词卡住
            if (key == "conductedemi" && words.Any(w => w.Contains("conducted")))
            {
                words = new[] { "conducted", "emi" };
            }
            if (words.Length == 0)
            {
                return null;
            }

            string[] byWords = files
                .Where(file =>
                {
                    string lower = Path.GetFileNameWithoutExtension(file).ToLowerInvariant();
                    return words.All(word => lower.IndexOf(word, StringComparison.Ordinal) >= 0);
                })
                .ToArray();
            if (byWords.Length > 0)
            {
                return PickNewestReportFile(reportDir, byWords);
            }

            // 3) 最后才按子编号前缀兜底：1.1 xxx.xlsx / 1.1.xxx.xlsx / 1.1_xxx.xlsx
            // TestStatus 的 Sub 编号与报告文件前缀不一定一致（例如 2.1 Thermal Shock 对应 1.1 文件），
            // 所以只能在没有项目名匹配时用，避免把其它项目的报告当成本项目的。
            string label = (subLabel ?? string.Empty).Trim();
            if (label.Length > 0)
            {
                string[] byPrefix = files
                    .Where(file => file.StartsWith(label + " ", StringComparison.Ordinal)
                                   || file.StartsWith(label + ".", StringComparison.Ordinal)
                                   || file.StartsWith(label + "_", StringComparison.Ordinal))
                    .ToArray();
                if (byPrefix.Length > 0)
                {
                    return PickNewestReportFile(reportDir, byPrefix);
                }
            }

            return null;
        }

        /// <summary>把 TestStatus 超链接地址解析成 Report 目录里真实存在的候选文件名；解析不到返回 null。</summary>
        private static string ResolveLinkedReportFile(string hyperlink, string[] files)
        {
            if (string.IsNullOrWhiteSpace(hyperlink))
            {
                return null;
            }
            string decoded = hyperlink.Trim().Trim('"');
            if (decoded.StartsWith("#", StringComparison.Ordinal))
            {
                return null;
            }
            try
            {
                decoded = Uri.UnescapeDataString(decoded);
            }
            catch (Exception)
            {
                // 原样继续
            }
            if (decoded.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    decoded = new Uri(decoded).LocalPath;
                }
                catch (Exception)
                {
                    // 走文件名兜底
                }
            }
            decoded = decoded.Replace('/', '\\');
            string targetName = decoded.Split(new[] { '\\' }, StringSplitOptions.RemoveEmptyEntries).LastOrDefault();
            if (string.IsNullOrWhiteSpace(targetName))
            {
                return null;
            }
            string exact = files.FirstOrDefault(file =>
                string.Equals(file, targetName, StringComparison.OrdinalIgnoreCase));
            if (exact != null)
            {
                return exact;
            }
            try
            {
                string decodedName = Uri.UnescapeDataString(targetName);
                return files.FirstOrDefault(file =>
                    string.Equals(file, decodedName, StringComparison.OrdinalIgnoreCase));
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>同一匹配层有多份报告时：按最后修改日期选最新；日期相同再优先 Excel（能读 F6）与短文件名。</summary>
        private static string PickNewestReportFile(string reportDir, IEnumerable<string> candidates)
        {
            return candidates
                .Select(name =>
                {
                    DateTime modified = DateTime.MinValue;
                    try
                    {
                        modified = File.GetLastWriteTimeUtc(Path.Combine(reportDir, name));
                    }
                    catch (Exception)
                    {
                        // 取不到修改时间按最旧处理
                    }
                    bool isPdf = string.Equals(Path.GetExtension(name), ".pdf", StringComparison.OrdinalIgnoreCase);
                    return new { Name = name, Modified = modified, IsPdf = isPdf };
                })
                .OrderByDescending(x => x.Modified)
                .ThenBy(x => x.IsPdf ? 1 : 0)
                .ThenBy(x => x.Name.Length)
                .ThenBy(x => x.Name, StringComparer.OrdinalIgnoreCase)
                .Select(x => x.Name)
                .FirstOrDefault();
        }

        private static bool LooksLikeReportFileLink(string address)
        {
            if (string.IsNullOrWhiteSpace(address))
            {
                return false;
            }
            string lower = address.Trim().ToLowerInvariant();
            int cut = lower.IndexOfAny(new[] { '?', '#' });
            if (cut >= 0)
            {
                lower = lower.Substring(0, cut);
            }
            return lower.EndsWith(".xlsx", StringComparison.Ordinal)
                   || lower.EndsWith(".xls", StringComparison.Ordinal)
                   || lower.EndsWith(".xlsm", StringComparison.Ordinal)
                   || lower.EndsWith(".pdf", StringComparison.Ordinal);
        }

        /// <summary>
        /// 哪些测试项目允许用 PDF 当报告文件：目前只有 Burn-In（现场常只提供 PDF 版 Burn-In Report）。
        /// 用项目名的字母数字归一化判断（"Burn In Test" / "Burn-In" / "BurnIn" 都能识别）。
        /// </summary>
        internal static bool IsPdfAllowedReportItem(string itemName)
        {
            string key = NonKeyChar.Replace((itemName ?? string.Empty).ToLowerInvariant(), string.Empty);
            return key.Contains("burnin");
        }

        /* ##################################  日期 / 数值工具  ################################## */

        /// <summary>
        /// 尽量把单元格值解析成日期：DateTime、Excel 序列号（1900 日期系统，1~80000）、
        /// 以及 2026/1/30、1/30/2026、20260130（分隔符 - . / 年月）三种文本；解析失败返回 null。
        /// </summary>
        private static DateTime? ParseDate(object value)
        {
            if (value == null)
            {
                return null;
            }

            if (value is DateTime dateTime)
            {
                return dateTime.Date;
            }

            if (value is bool)
            {
                return null;
            }

            if (value is double number)
            {
                return FromExcelSerial(number);
            }

            if (value is int intValue)
            {
                return FromExcelSerial(intValue);
            }

            if (value is long longValue)
            {
                return FromExcelSerial(longValue);
            }

            if (value is decimal decimalValue)
            {
                return FromExcelSerial((double)decimalValue);
            }

            string text = value as string ?? Convert.ToString(value, CultureInfo.InvariantCulture);
            if (string.IsNullOrWhiteSpace(text))
            {
                return null;
            }

            text = text.Trim();
            try
            {
                Match match = DateYearFirst.Match(text);
                if (match.Success)
                {
                    return MakeDate(IntOf(match, 1), IntOf(match, 2), IntOf(match, 3));
                }

                match = DateYearLast.Match(text);
                if (match.Success)
                {
                    return MakeDate(IntOf(match, 3), IntOf(match, 1), IntOf(match, 2));
                }

                match = DateCompact.Match(text);
                if (match.Success)
                {
                    return MakeDate(IntOf(match, 1), IntOf(match, 2), IntOf(match, 3));
                }
            }
            catch (Exception)
            {
                return null;
            }

            return null;
        }

        /// <summary>Excel 序列号 → 日期（1900 日期系统，基点 1899-12-30）</summary>
        private static DateTime? FromExcelSerial(double serial)
        {
            if (serial < MinExcelSerial || serial >= MaxExcelSerial)
            {
                return null;
            }

            try
            {
                return new DateTime(1899, 12, 30).AddDays(serial).Date;
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>严格构造日期，越界返回 null（对应 Python 里 date() 抛 ValueError 的分支）</summary>
        private static DateTime? MakeDate(int year, int month, int day)
        {
            try
            {
                return new DateTime(year, month, day);
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>取正则分组里的整数</summary>
        private static int IntOf(Match match, int group)
        {
            return int.Parse(match.Groups[group].Value, NumberStyles.Integer, CultureInfo.InvariantCulture);
        }

        /// <summary>日期 → yyyy/MM/dd（明细用）；空值返回空字符串</summary>
        private static string FmtDate(DateTime? date)
        {
            return date.HasValue ? date.Value.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture) : string.Empty;
        }

        /// <summary>日期 → yyyyMMdd（清单用）；空值返回空字符串</summary>
        private static string FmtNum(DateTime? date)
        {
            return date.HasValue ? date.Value.ToString("yyyyMMdd", CultureInfo.InvariantCulture) : string.Empty;
        }

        /// <summary>数值的 Python %g 风格文本（12.0 → 12）</summary>
        private static string G(double value)
        {
            return value.ToString("G", CultureInfo.InvariantCulture);
        }

        /// <summary>单元格值的显示文本（日期统一 yyyy/MM/dd）</summary>
        private static string DisplayText(object value)
        {
            if (value == null)
            {
                return string.Empty;
            }

            if (value is string text)
            {
                return text;
            }

            if (value is DateTime dateTime)
            {
                return dateTime.TimeOfDay == TimeSpan.Zero
                    ? dateTime.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture)
                    : dateTime.ToString("yyyy/MM/dd HH:mm", CultureInfo.InvariantCulture);
            }

            if (value is bool flag)
            {
                return flag ? "True" : "False";
            }

            if (value is double number)
            {
                return number.ToString("G", CultureInfo.InvariantCulture);
            }

            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        /// <summary>Python %r 风格的原始值文本（Issue 里回显 F6 原值用）</summary>
        private static string PyRepr(object value)
        {
            if (value == null)
            {
                return "None";
            }

            if (value is string text)
            {
                return "'" + text + "'";
            }

            return DisplayText(value);
        }

        /// <summary>把单元格值转 double：空值 / 空文本 / 非数字都返回 null</summary>
        private static double? ToNumber(object value)
        {
            if (value == null)
            {
                return null;
            }

            if (value is double number)
            {
                return number;
            }

            if (value is int intValue)
            {
                return intValue;
            }

            if (value is long longValue)
            {
                return longValue;
            }

            if (value is decimal decimalValue)
            {
                return (double)decimalValue;
            }

            string text = value as string;
            if (text == null)
            {
                return null;
            }

            text = text.Trim();
            if (text.Length == 0)
            {
                return null;
            }

            if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double parsed))
            {
                return parsed;
            }

            Logger.Debug($"TestStatus 单元格不是数字，按空值处理: {text}");
            return null;
        }

        /// <summary>单元格是否为空（null 或纯空白文本）</summary>
        private static bool IsBlank(object value)
        {
            if (value == null)
            {
                return true;
            }

            string text = value as string;
            return text != null && text.Trim().Length == 0;
        }

        /// <summary>拼接 NG 原因（多个原因用「; 」连接）</summary>
        private static string AppendReason(string reason, string piece)
        {
            return string.IsNullOrEmpty(reason) ? piece : reason + "; " + piece;
        }

        /// <summary>明细里显示项目用的「子编号 名称 (第N行)」</summary>
        private static string ItemLabel(OrtReportTestItem item)
        {
            return $"{item.Sub} {item.Name} (第{item.Row}行)";
        }

        /// <summary>各项测试里最早的日期</summary>
        private static DateTime? EarliestItemDate(Dictionary<string, List<DateTime>> datesByItem)
        {
            DateTime? earliest = null;
            if (datesByItem == null)
            {
                return null;
            }

            foreach (List<DateTime> dates in datesByItem.Values)
            {
                foreach (DateTime date in dates)
                {
                    if (!earliest.HasValue || date < earliest.Value)
                    {
                        earliest = date;
                    }
                }
            }

            return earliest;
        }

        /* ##################################  工作表 / 文件工具  ################################## */

        /// <summary>
        /// 按名称找工作表：先精确同名，再前缀匹配（startswith），最后忽略大小写 + 去空白比较。
        /// </summary>
        private static ISheet SheetByName(IWorkbook workbook, string name, bool startswith = false)
        {
            if (workbook == null || string.IsNullOrEmpty(name))
            {
                return null;
            }

            int count = workbook.NumberOfSheets;
            for (int index = 0; index < count; index++)
            {
                ISheet sheet = workbook.GetSheetAt(index);
                if (sheet != null && string.Equals(sheet.SheetName, name, StringComparison.Ordinal))
                {
                    return sheet;
                }
            }

            if (startswith)
            {
                string prefix = name.Trim().ToLowerInvariant();
                for (int index = 0; index < count; index++)
                {
                    ISheet sheet = workbook.GetSheetAt(index);
                    if (sheet?.SheetName != null
                        && sheet.SheetName.Trim().ToLowerInvariant().StartsWith(prefix, StringComparison.Ordinal))
                    {
                        return sheet;
                    }
                }
            }

            for (int index = 0; index < count; index++)
            {
                ISheet sheet = workbook.GetSheetAt(index);
                if (sheet?.SheetName != null
                    && string.Equals(sheet.SheetName.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    return sheet;
                }
            }

            return null;
        }

        /// <summary>第一张工作表；没有工作表返回 null</summary>
        private static ISheet FirstSheet(IWorkbook workbook)
        {
            if (workbook == null || workbook.NumberOfSheets <= 0)
            {
                return null;
            }

            return workbook.GetSheetAt(0);
        }

        /// <summary>找 Report 子文件夹（不区分大小写、忽略首尾空白）</summary>
        private static string FindReportDir(string folder)
        {
            try
            {
                foreach (string dir in Directory.GetDirectories(folder))
                {
                    if (string.Equals(Path.GetFileName(dir).Trim(), "report", StringComparison.OrdinalIgnoreCase))
                    {
                        return dir;
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Warn($"列举报告文件夹失败（{folder}）: {ex.Message}");
            }

            return null;
        }

        /// <summary>递归找 Excel 锁文件（~$xxx），返回文件名列表</summary>
        private static List<string> FindLockFiles(string folder)
        {
            var names = new List<string>();
            try
            {
                foreach (string path in Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories))
                {
                    string name = Path.GetFileName(path);
                    if (name != null && name.StartsWith(LockPrefix, StringComparison.Ordinal))
                    {
                        names.Add(name);
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Warn($"扫描 Excel 锁文件失败（{folder}）: {ex.Message}");
            }

            names.Sort(StringComparer.Ordinal);
            return names;
        }

        /// <summary>
        /// 收集主表候选：strict = 文件名含「ORT Test Report」，否则放宽成含「Test Report」。
        /// 只认 .xlsx，且跳过 ~$ 锁文件（自身产生的临时文件）。
        /// </summary>
        private static List<string> CollectWorkbookCandidates(IEnumerable<string> files, bool strict)
        {
            var candidates = new List<string>();
            foreach (string path in files)
            {
                string name = Path.GetFileName(path);
                if (string.IsNullOrEmpty(name) || name.StartsWith(LockPrefix, StringComparison.Ordinal))
                {
                    continue;
                }

                if (!string.Equals(Path.GetExtension(name), ".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                bool hit = strict
                    ? OrtReportName.IsMatch(name)
                    : name.IndexOf("Test Report", StringComparison.OrdinalIgnoreCase) >= 0;
                if (hit)
                {
                    candidates.Add(path);
                }
            }

            return candidates;
        }

        /// <summary>报告文件夹名（去掉末尾的斜杠；用于清单去重）</summary>
        private static string FolderName(string folder)
        {
            string trimmed = folder.TrimEnd('\\', '/');
            if (trimmed.Length == 0)
            {
                trimmed = folder;
            }

            string name = Path.GetFileName(trimmed);
            return string.IsNullOrEmpty(name) ? trimmed : name;
        }

        /* ##################################  NPOI 读表底座  ################################## */

        /// <summary>
        /// 打开工作簿：先整份读进内存（FileShare.ReadWrite，被 Excel 占用也能读），
        /// 再按文件内容判断引擎（OLE2 复合文档 → HSSF，ZIP/OOXML → XSSF），统一当 IWorkbook 用。
        /// </summary>
        private static IWorkbook OpenWorkbook(string path)
        {
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                throw new FileNotFoundException($"文件不存在: {path}", path);
            }

            byte[] bytes;
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete))
            using (var buffer = new MemoryStream())
            {
                stream.CopyTo(buffer);
                bytes = buffer.ToArray();
            }

            if (bytes.Length == 0)
            {
                throw new InvalidDataException("文件内容为空");
            }

            bool isOle2 = bytes.Length >= 8
                && bytes[0] == 0xD0 && bytes[1] == 0xCF && bytes[2] == 0x11 && bytes[3] == 0xE0;
            MemoryStream content = new MemoryStream(bytes, false);
            return isOle2
                ? (IWorkbook)new HSSFWorkbook(content)
                : new XSSFWorkbook(content);
        }

        /// <summary>关闭工作簿（失败不影响返回）</summary>
        private static void CloseQuietly(IWorkbook workbook)
        {
            try
            {
                workbook?.Close();
            }
            catch (Exception)
            {
                // 只读打开，关闭失败无需上报
            }
        }

        /// <summary>公式求值器（公式单元格没缓存结果时用它兜底）；创建失败返回 null</summary>
        private static IFormulaEvaluator CreateEvaluator(IWorkbook workbook)
        {
            if (workbook == null)
            {
                return null;
            }

            try
            {
                return workbook.GetCreationHelper().CreateFormulaEvaluator();
            }
            catch (Exception ex)
            {
                Logger.Warn($"创建公式求值器失败: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 工作表视图：缓存最大行列，按 1 基行列读单元格（等价 openpyxl 的 ws.cell(row, column)）。
        /// </summary>
        private sealed class SheetView
        {
            private readonly ISheet _sheet;
            private readonly IFormulaEvaluator _evaluator;
            private HashSet<long> _mergedInner;
            private bool _mergedLoaded;

            public SheetView(ISheet sheet, IFormulaEvaluator evaluator)
            {
                _sheet = sheet;
                _evaluator = evaluator;
                MaxRow = sheet == null ? 0 : sheet.LastRowNum + 1;
                MaxColumn = ComputeMaxColumn(sheet);
            }

            /// <summary>最大行号（1 基，空表为 0）</summary>
            public int MaxRow { get; }

            /// <summary>最大列号（1 基，空表为 0）</summary>
            public int MaxColumn { get; }

            /// <summary>
            /// 读单元格原始值（1 基）；空单元格返回 null。
            /// 合并区域里「非左上角」的格一律当空——Excel 只把值算在锚点格上，
            /// openpyxl（原工具用的库）也是这么读的。老报告的 TestStatus 里常见
            /// `B12:C12` 合并、残值却留在 C12（例如一行的 6 与 EMC），
            /// 不按合并语义取会把「EMC 分节行」误当成一个测试项目。
            /// </summary>
            public object Value(int row1, int col1)
            {
                if (row1 < 1 || col1 < 1)
                {
                    return null;
                }

                if (IsMergedInnerCell(row1 - 1, col1 - 1))
                {
                    return null;
                }

                return ReadCell(_sheet, _evaluator, row1, col1);
            }

            /// <summary>读单元格的原生 Excel 超链接地址（TestStatus 测试项目指向 Report 文件）；没有返回 null。</summary>
            public string HyperlinkAddress(int row1, int col1)
            {
                if (_sheet == null || row1 < 1 || col1 < 1)
                {
                    return null;
                }
                try
                {
                    IRow row = _sheet.GetRow(row1 - 1);
                    if (row == null)
                    {
                        return null;
                    }
                    ICell cell = row.GetCell(col1 - 1);
                    IHyperlink link = cell?.Hyperlink;
                    string address = link?.Address;
                    return string.IsNullOrWhiteSpace(address) ? null : address.Trim();
                }
                catch (Exception)
                {
                    return null;
                }
            }

            /// <summary>是不是合并区域里非锚点（非左上角）的格</summary>
            private bool IsMergedInnerCell(int row0, int col0)
            {
                if (_sheet == null)
                {
                    return false;
                }

                if (!_mergedLoaded)
                {
                    _mergedLoaded = true;
                    _mergedInner = new HashSet<long>();
                    try
                    {
                        int count = _sheet.NumMergedRegions;
                        for (int i = 0; i < count; i++)
                        {
                            CellRangeAddress range = _sheet.GetMergedRegion(i);
                            if (range == null)
                            {
                                continue;
                            }

                            for (int r = range.FirstRow; r <= range.LastRow; r++)
                            {
                                for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                                {
                                    if (r == range.FirstRow && c == range.FirstColumn)
                                    {
                                        continue;
                                    }

                                    _mergedInner.Add(MergedKey(r, c));
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Logger.Warn($"读取合并单元格信息失败，按无合并处理: {ex.Message}");
                    }
                }

                return _mergedInner != null && _mergedInner.Contains(MergedKey(row0, col0));
            }

            /// <summary>行列表坐标压成一个 long 键（列号 20 位足够）</summary>
            private static long MergedKey(int row0, int col0)
            {
                return ((long)row0 << 20) | (uint)col0;
            }

            /// <summary>扫所有行得到最大列号（NPOI 没有表级列数）</summary>
            private static int ComputeMaxColumn(ISheet sheet)
            {
                if (sheet == null)
                {
                    return 0;
                }

                int max = 0;
                for (int row = sheet.FirstRowNum; row <= sheet.LastRowNum; row++)
                {
                    try
                    {
                        IRow current = sheet.GetRow(row);
                        if (current != null && current.LastCellNum > max)
                        {
                            max = current.LastCellNum;
                        }
                    }
                    catch (Exception)
                    {
                        // 坏行直接跳过
                    }
                }

                return max;
            }
        }

        /// <summary>读一个单元格的原始值：文本/数值/布尔/日期，公式优先取缓存结果，再退化到求值器</summary>
        private static object ReadCell(ISheet sheet, IFormulaEvaluator evaluator, int row1, int col1)
        {
            if (sheet == null || row1 < 1 || col1 < 1)
            {
                return null;
            }

            ICell cell;
            try
            {
                IRow row = sheet.GetRow(row1 - 1);
                if (row == null)
                {
                    return null;
                }

                cell = row.GetCell(col1 - 1);
            }
            catch (Exception)
            {
                return null;
            }

            if (cell == null)
            {
                return null;
            }

            try
            {
                CellType type = cell.CellType;
                if (type == CellType.Formula)
                {
                    object cached = CachedFormulaValue(cell);
                    return cached ?? EvaluatedValue(cell, evaluator);
                }

                return PlainValue(cell, type);
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>非公式单元格的原始值</summary>
        private static object PlainValue(ICell cell, CellType type)
        {
            switch (type)
            {
                case CellType.String:
                    return cell.StringCellValue;
                case CellType.Boolean:
                    return cell.BooleanCellValue;
                case CellType.Numeric:
                    return NumericValue(cell);
                case CellType.Error:
                    try
                    {
                        return FormulaError.ForInt(cell.ErrorCellValue).String;
                    }
                    catch (Exception)
                    {
                        return null;
                    }

                case CellType.Blank:
                default:
                    // 空白 / 未知类型都当空值
                    return null;
            }
        }

        /// <summary>数值单元格：日期格式的转成 DateTime，其余保留 double</summary>
        private static object NumericValue(ICell cell)
        {
            try
            {
                if (DateUtil.IsCellDateFormatted(cell))
                {
                    DateTime? date = cell.DateCellValue;
                    if (date.HasValue)
                    {
                        return date.Value;
                    }
                }
            }
            catch (Exception)
            {
                // 日期格式异常就按普通数值处理
            }

            try
            {
                return cell.NumericCellValue;
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>
        /// 公式单元格的缓存结果（等价 openpyxl 的 data_only=True）；没有缓存结果时返回 null。
        /// </summary>
        private static object CachedFormulaValue(ICell cell)
        {
            try
            {
                switch (cell.CachedFormulaResultType)
                {
                    case CellType.Numeric:
                        return NumericValue(cell);
                    case CellType.String:
                        return cell.StringCellValue;
                    case CellType.Boolean:
                        return cell.BooleanCellValue;
                    case CellType.Error:
                        try
                        {
                            return FormulaError.ForInt(cell.ErrorCellValue).String;
                        }
                        catch (Exception)
                        {
                            return null;
                        }

                    default:
                        return null;
                }
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>用求值器算公式（缓存结果取不到时的兜底）；求值失败当空值</summary>
        private static object EvaluatedValue(ICell cell, IFormulaEvaluator evaluator)
        {
            if (evaluator == null)
            {
                return null;
            }

            try
            {
                CellValue value = evaluator.Evaluate(cell);
                if (value == null)
                {
                    return null;
                }

                switch (value.CellType)
                {
                    case CellType.Numeric:
                        double number = value.NumberValue;
                        try
                        {
                            if (DateUtil.IsCellDateFormatted(cell))
                            {
                                DateTime? date = cell.DateCellValue;
                                if (date.HasValue)
                                {
                                    return date.Value;
                                }
                            }
                        }
                        catch (Exception)
                        {
                            // 日期格式异常就按普通数值处理
                        }

                        return number;
                    case CellType.String:
                        return value.StringValue;
                    case CellType.Boolean:
                        return value.BooleanValue;
                    default:
                        return null;
                }
            }
            catch (Exception ex)
            {
                Logger.Debug($"公式求值失败，按空值处理: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// TestStatus 列标题文字判定：去首尾空白、合并换行/连续空格、转大写后，
        /// 必须整格等于标题（如 "FAIL" / "TOTAL"），或标题后跟空格再接附加说明（如 "FAIL COUNT"）。
        /// 不能把说明性的 "UNITS UNTESTED (FAILED IN PRIOR TESTS)"、"% OF FAIL" 当标题。
        /// </summary>
        internal static bool IsStatusHeaderMatch(string cellText, string header)
        {
            if (string.IsNullOrWhiteSpace(cellText) || string.IsNullOrWhiteSpace(header))
            {
                return false;
            }
            string normalized = NormalizeHeaderText(cellText);
            string target = NormalizeHeaderText(header);
            return normalized == target
                   || normalized.StartsWith(target + " ", StringComparison.Ordinal);
        }

        private static string NormalizeHeaderText(string text)
        {
            string[] parts = (text ?? string.Empty).Trim().ToUpperInvariant()
                .Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
            return string.Join(" ", parts);
        }

        /// <summary>
        /// 在 TestStatus 里找真正的列标题格：先整表找整格完全相等的（真正的 "FAIL" / "TOTAL"），
        /// 找不到才退回接受「标题 + 附加文字」形式的格子；绝不把左侧说明文字当标题。
        /// </summary>
        private static bool TryFindStatusHeader(SheetView view, string header, out int row, out int col)
        {
            row = 0;
            col = 0;
            if (view == null || string.IsNullOrWhiteSpace(header))
            {
                return false;
            }

            int lastRow = Math.Min(view.MaxRow, 80);
            int lastCol = Math.Min(view.MaxColumn, 40);
            int fallbackRow = 0;
            int fallbackCol = 0;
            string target = NormalizeHeaderText(header);
            for (int r = 1; r <= lastRow; r++)
            {
                for (int c = 1; c <= lastCol; c++)
                {
                    if (!(view.Value(r, c) is string text) || !IsStatusHeaderMatch(text, header))
                    {
                        continue;
                    }
                    if (NormalizeHeaderText(text) == target)
                    {
                        row = r;
                        col = c;
                        return true;
                    }
                    if (fallbackRow == 0)
                    {
                        fallbackRow = r;
                        fallbackCol = c;
                    }
                }
            }
            if (fallbackRow > 0)
            {
                row = fallbackRow;
                col = fallbackCol;
                return true;
            }
            return false;
        }

        /// <summary>找第一个文本命中全部 needle 的单元格（不区分大小写），行数默认前 80 行、列数默认前 40 列</summary>
        private static bool TryFindCell(SheetView view, string[] needles, out int row, out int col, int maxRow = 0)
        {
            row = 0;
            col = 0;
            if (view == null || needles == null || needles.Length == 0)
            {
                return false;
            }

            int lastRow = maxRow > 0 ? maxRow : Math.Min(view.MaxRow, 80);
            int lastCol = Math.Min(view.MaxColumn, 40);
            string[] upperNeedles = needles.Select(item => item.ToUpperInvariant()).ToArray();

            for (int r = 1; r <= lastRow; r++)
            {
                for (int c = 1; c <= lastCol; c++)
                {
                    if (!(view.Value(r, c) is string text))
                    {
                        continue;
                    }

                    string upper = text.ToUpperInvariant();
                    bool all = true;
                    foreach (string needle in upperNeedles)
                    {
                        if (upper.IndexOf(needle, StringComparison.Ordinal) < 0)
                        {
                            all = false;
                            break;
                        }
                    }

                    if (all)
                    {
                        row = r;
                        col = c;
                        return true;
                    }
                }
            }

            return false;
        }

        /// <summary>同一行向右第一个非空值（limit 为结束列号，0 = 前 40 列）</summary>
        private static object ValueRight(SheetView view, int row, int col, int limit = 0)
        {
            if (view == null)
            {
                return null;
            }

            int end = limit > 0 ? limit : Math.Min(view.MaxColumn, 40);
            for (int c = col + 1; c <= end; c++)
            {
                object value = view.Value(row, c);
                if (!IsBlank(value))
                {
                    return value;
                }
            }

            return null;
        }

        /// <summary>同一列向下第一个非空值（limit 为结束行号，0 = 前 80 行）</summary>
        private static object ValueBelow(SheetView view, int row, int col, int limit = 0)
        {
            if (view == null)
            {
                return null;
            }

            int end = limit > 0 ? limit : Math.Min(view.MaxRow, 80);
            for (int r = row + 1; r <= end; r++)
            {
                object value = view.Value(r, col);
                if (!IsBlank(value))
                {
                    return value;
                }
            }

            return null;
        }
    }
}
