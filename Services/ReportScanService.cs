using NLog;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 报告扫描服务：遍历报告根目录，按工作编号匹配报告夹，写 report_links 表；
    /// 匹配到的报告夹再用与「ORT 报告检查与打包」同一套两层校验
    /// （<see cref="OrtReportExcelService.Analyze"/>）判定，结论写回：
    /// - plans.ReportStatus：通过 → 已完成，不通过 → 进行中（用户设「无要求」则不再覆盖）；
    /// - plans.Status（状况列）：通过 → Close，不通过 → Ongoing；
    /// - plans.ReportCheckNote / ReportCheckedAt：把第二层的具体原因与判定时间一起存下来，
    ///   界面上「报告状态」单元格的提示里能直接看到。
    /// 设计为可中断的高耗时任务：每处理完一个报告夹检查一次 CancellationToken，
    /// 当前报告夹的校验做完再退出，保证数据完整。
    /// 与计划索引、一键报告生成通过 HighCostTaskCoordinator 互斥。
    /// </summary>
    public class ReportScanService
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly DatabaseService _db;
        private readonly AppSettingsService _appSettings;

        public ReportScanService(DatabaseService db, AppSettingsService appSettings)
        {
            _db = db;
            _appSettings = appSettings;
        }

        /// <summary>进度/状态变化通知（已切回 UI 线程）</summary>
        public event Action Changed;

        /// <summary>扫描完成通知（参数为匹配到的报告夹数量；被中断时也会触发）</summary>
        public event Action<int> ScanCompleted;

        public bool IsRunning { get; private set; }
        public string CurrentFolder { get; private set; }
        public int Processed { get; private set; }
        public int Total { get; private set; }
        public bool WasInterrupted { get; private set; }

        /// <summary>
        /// 后台执行扫描。调用方通过 HighCostTaskCoordinator.RequestStartAsync 包装启动。
        /// </summary>
        public async Task RunAsync(CancellationToken ct)
        {
            if (IsRunning)
            {
                _logger.Info("报告扫描已在进行，跳过本次触发");
                return;
            }
            string root = _appSettings.ReportDir;
            if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root))
            {
                _logger.Info($"报告扫描跳过：报告路径未配置或不存在（{root}）");
                return;
            }
            List<string> jobNos = _db.FreeSql.Select<Plan>()
                .Where(p => p.JobNo != null && p.JobNo != "")
                .ToList(p => p.JobNo)
                .Where(j => !string.IsNullOrWhiteSpace(j))
                .Distinct()
                .ToList();
            if (jobNos.Count == 0)
            {
                _logger.Info("报告扫描跳过：计划表里没有工作编号");
                return;
            }

            IsRunning = true;
            WasInterrupted = false;
            Processed = 0;
            CurrentFolder = null;
            Total = CountCandidateDirs(root);
            RaiseChanged();

            List<ReportLink> found = [];
            Dictionary<string, ReportVerdict> verdicts = new();
            // 内容签名缓存：文件夹没动过就直接沿用上次结论（不用再打开 Excel）
            bool layer1Only = _appSettings.ReportScanLayer1Only;
            Dictionary<string, ReportCheckCache> cache = LoadCache();
            Dictionary<string, ReportCheckCache> cacheWrites = new(StringComparer.OrdinalIgnoreCase);
            int cacheHits = 0;
            try
            {
                await Task.Run(() =>
                {
                    HashSet<string> matched = new();
                    foreach (string dir in EnumerateDirs(root, 4))
                    {
                        if (ct.IsCancellationRequested)
                        {
                            WasInterrupted = true;
                            break;
                        }
                        string name = Path.GetFileName(dir);
                        CurrentFolder = name;
                        string job = jobNos.FirstOrDefault(j => !matched.Contains(j)
                            && name.IndexOf(j, StringComparison.OrdinalIgnoreCase) >= 0);
                        if (job == null)
                        {
                            Processed++;
                            RaiseChanged();
                            continue;
                        }
                        string reportSub = null;
                        string overview = null;
                        try
                        {
                            reportSub = Directory.GetDirectories(dir)
                                .FirstOrDefault(d => Path.GetFileName(d).Equals("Report", StringComparison.OrdinalIgnoreCase));
                            overview = Directory.GetFiles(dir, "*.xls*")
                                .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
                                .OrderByDescending(f => f.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                                .FirstOrDefault();
                        }
                        catch
                        {
                            Processed++;
                            RaiseChanged();
                            continue;
                        }
                        if (reportSub == null || overview == null)
                        {
                            Processed++;
                            RaiseChanged();
                            continue;
                        }
                        matched.Add(job);
                        found.Add(new ReportLink
                        {
                            JobNo = job,
                            ReportDir = reportSub,
                            OverviewFile = overview,
                            UpdatedAt = DateTime.Now
                        });

                        // 两层校验判定（第一层 TestStatus 数量 + 第二层 Report 齐全且 F6 不早于 Waterfall）；
                        // 认定不了主表（命名不合规）就不下结论，免得把好好的记录改成 NG
                        string overviewForCheck = OrtReportExcelService.LocateOrtWorkbook(dir);
                        if (overviewForCheck == null)
                        {
                            _logger.Info($"报告夹认不出主表（需要 \"* ORT Test Report*.xlsx\"），本次跳过判定: {dir}");
                            Processed++;
                            RaiseChanged();
                            continue;
                        }

                        // 先看缓存：文件夹内容没变（签名一致）就直接用上次结论，不再打开 Excel；
                        // 快速模式下签名带 L1，换了模式会自动重算
                        string signature = ComputeSignature(dir, layer1Only);
                        if (signature != null
                            && cache.TryGetValue(dir, out ReportCheckCache cached)
                            && string.Equals(cached.Signature, signature, StringComparison.Ordinal))
                        {
                            verdicts[job] = new ReportVerdict(cached.Ok, cached.Note ?? string.Empty);
                            cacheHits++;
                            Processed++;
                            RaiseChanged();
                            if (ct.IsCancellationRequested)
                            {
                                WasInterrupted = true;
                                break;
                            }
                            continue;
                        }

                        OrtReportCheckOptions options = new OrtReportCheckOptions { CheckLayer2 = !layer1Only };
                        OrtReportCheckResult check = OrtReportExcelService.Analyze(dir, options);
                        verdicts[job] = new ReportVerdict(check.Ok, ReportVerdictRules.NoteFor(check));
                        if (signature != null)
                        {
                            cacheWrites[dir] = new ReportCheckCache
                            {
                                FolderPath = dir,
                                Signature = signature,
                                Ok = check.Ok,
                                Note = verdicts[job].Note,
                                CheckedAt = DateTime.Now
                            };
                        }
                        Processed++;
                        RaiseChanged();
                        if (ct.IsCancellationRequested)
                        {
                            WasInterrupted = true;
                            break;
                        }
                    }
                }, ct).ConfigureAwait(true);
            }
            catch (OperationCanceledException)
            {
                WasInterrupted = true;
            }
            catch (Exception ex)
            {
                _logger.Warn($"报告扫描异常: {ex.Message}");
            }
            finally
            {
                try
                {
                    PersistResults(found, verdicts);
                    PersistCache(cacheWrites);
                }
                catch (Exception ex)
                {
                    _logger.Warn($"保存报告扫描结果失败: {ex.Message}");
                }
                IsRunning = false;
                CurrentFolder = null;
                RaiseChanged();
                int ok = verdicts.Values.Count(v => v.Ok);
                _logger.Info($"报告扫描结束: 匹配 {found.Count} 个报告夹，判定 {verdicts.Count} 条（OK {ok} / NG {verdicts.Count - ok}），缓存命中 {cacheHits} 条，模式 {(layer1Only ? "只查第一层" : "两层")}{(WasInterrupted ? "（被中断）" : "")}");
                try
                {
                    ScanCompleted?.Invoke(found.Count);
                }
                catch (Exception ex)
                {
                    _logger.Warn($"报告扫描完成回调异常: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// 把扫描结果写库：report_links 全量刷新；计划表按 jobNo 增量更新——
        /// 判定通过则 报告状态=已完成、状况=Close；不通过则 报告状态=进行中、状况=Ongoing。
        /// 用户在报告状态里选了「无要求」的记录一律不动（那是用户明确表示这份报告不用管）。
        /// 判定明细与判定时间每次都刷新，方便在「报告状态」的提示里看到 NG 的具体原因。
        /// </summary>
        private void PersistResults(List<ReportLink> found, Dictionary<string, ReportVerdict> verdicts)
        {
            _db.FreeSql.Delete<ReportLink>().Where("1=1").ExecuteAffrows();
            if (found.Count > 0)
            {
                _db.FreeSql.Insert(found).ExecuteAffrows();
            }
            if (verdicts.Count == 0)
            {
                return;
            }

            int locked = 0;
            int updated = 0;
            foreach (KeyValuePair<string, ReportVerdict> kv in verdicts)
            {
                Plan plan = _db.FreeSql.Select<Plan>().Where(p => p.JobNo == kv.Key).First();
                if (plan == null)
                {
                    continue;
                }
                if (ReportStatusKind.IsUserLocked(plan.ReportStatus))
                {
                    locked++;
                    continue;
                }

                string reportStatus = ReportVerdictRules.ReportStatusOf(kv.Value.Ok);
                string planStatus = ReportVerdictRules.PlanStatusOf(kv.Value.Ok);
                DateTime now = DateTime.Now;

                bool changed = false;
                if (plan.ReportStatus != reportStatus)
                {
                    plan.ReportStatus = reportStatus;
                    changed = true;
                }
                if (plan.Status != planStatus)
                {
                    plan.Status = planStatus;
                    changed = true;
                }
                if (plan.ReportCheckNote != kv.Value.Note)
                {
                    plan.ReportCheckNote = kv.Value.Note;
                    changed = true;
                }
                if (plan.ReportCheckedAt != now)
                {
                    plan.ReportCheckedAt = now;
                    changed = true;
                }
                if (!changed)
                {
                    continue;
                }

                plan.UpdatedAt = now;
                _db.FreeSql.Update<Plan>().SetSource(plan).Where(p => p.Id == plan.Id).ExecuteAffrows();
                updated++;
            }

            if (locked > 0)
            {
                _logger.Info($"报告判定跳过 {locked} 条：报告状态被设为「{ReportStatusKind.NotRequired}」");
            }
            _logger.Info($"报告判定已写回计划表 {updated} 条");
        }

        /// <summary>一条报告的判定结论</summary>
        private sealed class ReportVerdict
        {
            public ReportVerdict(bool ok, string note)
            {
                Ok = ok;
                Note = note ?? string.Empty;
            }

            /// <summary>两层校验是否通过</summary>
            public bool Ok { get; }

            /// <summary>结论明细（写进 plans.ReportCheckNote）</summary>
            public string Note { get; }
        }

        /// <summary>
        /// 读缓存表：文件夹路径（忽略大小写）→ 上次判定。
        /// 读不到按空缓存处理（最坏就是全量重算），不让它拖垮扫描。
        /// </summary>
        private Dictionary<string, ReportCheckCache> LoadCache()
        {
            var map = new Dictionary<string, ReportCheckCache>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (ReportCheckCache row in _db.FreeSql.Select<ReportCheckCache>().ToList())
                {
                    if (!string.IsNullOrWhiteSpace(row.FolderPath))
                    {
                        map[row.FolderPath] = row;
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"读取报告判定缓存失败，本次全量重算: {ex.Message}");
            }
            return map;
        }

        /// <summary>
        /// 写缓存：本次重算过的更新/插入；磁盘上已经不存在的报告夹把缓存删掉（免得表越积越大）。
        /// </summary>
        private void PersistCache(Dictionary<string, ReportCheckCache> writes)
        {
            try
            {
                foreach (ReportCheckCache write in writes.Values)
                {
                    ReportCheckCache existing = _db.FreeSql.Select<ReportCheckCache>()
                        .Where(c => c.FolderPath == write.FolderPath).First();
                    if (existing == null)
                    {
                        _db.FreeSql.Insert(write).ExecuteAffrows();
                    }
                    else
                    {
                        write.Id = existing.Id;
                        _db.FreeSql.Update<ReportCheckCache>().SetSource(write).Where(c => c.Id == existing.Id).ExecuteAffrows();
                    }
                }

                List<ReportCheckCache> all = _db.FreeSql.Select<ReportCheckCache>().ToList();
                foreach (ReportCheckCache row in all)
                {
                    if (!string.IsNullOrWhiteSpace(row.FolderPath) && !Directory.Exists(row.FolderPath))
                    {
                        _db.FreeSql.Delete<ReportCheckCache>().Where(c => c.Id == row.Id).ExecuteAffrows();
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"写报告判定缓存失败（不影响本次结论）: {ex.Message}");
            }
        }

        /// <summary>
        /// 文件夹内容签名：检查模式 + 主表 + Report 目录下文件的「数量 / 最新写入时间 / 总字节数」。
        /// 一致就认为这份报告没被动过，可以直接用缓存。算不出来（权限/占用）返回 null，表示这次不缓存。
        /// </summary>
        private static string ComputeSignature(string folder, bool layer1Only)
        {
            try
            {
                var builder = new System.Text.StringBuilder(layer1Only ? "L1" : "L12");
                AppendFileSignature(builder, OrtReportExcelService.LocateOrtWorkbook(folder));

                string reportDir = Directory.GetDirectories(folder)
                    .FirstOrDefault(d => Path.GetFileName(d).Equals("Report", StringComparison.OrdinalIgnoreCase));
                if (reportDir == null)
                {
                    builder.Append("|R0");
                }
                else
                {
                    FileInfo[] files = new DirectoryInfo(reportDir).GetFiles();
                    long newest = 0;
                    long total = 0;
                    foreach (FileInfo file in files)
                    {
                        total += file.Length;
                        if (file.LastWriteTimeUtc.Ticks > newest)
                        {
                            newest = file.LastWriteTimeUtc.Ticks;
                        }
                    }
                    builder.Append("|R").Append(files.Length).Append('|').Append(newest).Append('|').Append(total);
                }
                return builder.ToString();
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>把一个文件的「长度 + 修改时间」拼进签名（文件不存在就记 -）</summary>
        private static void AppendFileSignature(System.Text.StringBuilder builder, string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                builder.Append("|-");
                return;
            }
            var info = new FileInfo(path);
            builder.Append('|').Append(info.Length).Append('|').Append(info.LastWriteTimeUtc.Ticks);
        }

        private static int CountCandidateDirs(string root)
        {
            int count = 0;
            try
            {
                foreach (string _ in EnumerateDirs(root, 4))
                {
                    count++;
                }
            }
            catch
            {
            }
            return Math.Max(count, 1);
        }

        private static IEnumerable<string> EnumerateDirs(string root, int depth)
        {
            if (depth < 0)
            {
                yield break;
            }
            string[] dirs;
            try
            {
                dirs = Directory.GetDirectories(root);
            }
            catch
            {
                yield break;
            }
            foreach (string dir in dirs)
            {
                yield return dir;
                foreach (string sub in EnumerateDirs(dir, depth - 1))
                {
                    yield return sub;
                }
            }
        }

        private void RaiseChanged()
        {
            try
            {
                if (Application.Current?.Dispatcher != null && !Application.Current.Dispatcher.CheckAccess())
                {
                    Application.Current.Dispatcher.Invoke(() => Changed?.Invoke());
                }
                else
                {
                    Changed?.Invoke();
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"报告扫描进度通知失败: {ex.Message}");
            }
        }
    }
}
