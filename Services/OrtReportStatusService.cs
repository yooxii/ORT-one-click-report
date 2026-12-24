using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 计划表「报告状态」的新判断依据：查询 eLab(SIM621) 是否有唯一匹配记录且报告已上传。
    /// 本地报告扫描不再写报告状态；工具菜单「更新报告状态」和自动上传后都调用本服务。
    /// </summary>
    public sealed class OrtReportStatusService
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly DatabaseService _db;
        private readonly SapService _sap;

        public OrtReportStatusService(DatabaseService db, SapService sap)
        {
            _db = db ?? throw new ArgumentNullException(nameof(db));
            _sap = sap ?? throw new ArgumentNullException(nameof(sap));
        }

        public bool IsLoggedIn => _sap.IsLoggedIn;

        /// <summary>
        /// 更新报告状态时要跳过的计划：
        /// 1) 工作编号以 Q 开头（QRT 等非领用/免报告计划，不受 eLab 报告状态同步影响）；
        /// 2) 报告状态由用户设为「无要求」（保持锁定，不覆盖）。
        /// </summary>
        public static bool ShouldAutoUpdate(Plan plan)
        {
            if (plan == null)
            {
                return false;
            }
            if (ReportStatusKind.IsUserLocked(plan.ReportStatus))
            {
                return false;
            }
            string jobNo = (plan.JobNo ?? "").TrimStart();
            return !jobNo.StartsWith("Q", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>批量查 eLab：按机种分组查询，日期边界为空表示全日期；达到上限直接报错，不当作查不到。</summary>
        public static List<OrtReportRecord> QueryElabByModels(SapService sap, IEnumerable<string> models,
            string dateFrom, string dateTo, out string error)
        {
            error = string.Empty;
            string from = OrtRecordRules.NormalizeDateText(dateFrom);
            string to = OrtRecordRules.NormalizeDateText(dateTo);
            if (from.Length == 0) from = "00000000";
            if (to.Length == 0) to = "99999999";
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var result = new List<OrtReportRecord>();
            const int limit = 5000;
            foreach (string model in (models ?? Enumerable.Empty<string>())
                         .Where(m => !string.IsNullOrWhiteSpace(m))
                         .Select(m => m.Trim())
                         .Distinct(StringComparer.OrdinalIgnoreCase))
            {
                List<OrtReportRecord> rows = sap.QueryElabRecords(model, "", "", "", "", "", from, to, false, limit);
                if (rows.Count >= limit)
                {
                    error = $"eLab 查询机种 {model} 达到上限 {limit} 条，请按日期拆分范围后再试";
                    return new List<OrtReportRecord>();
                }
                foreach (OrtReportRecord row in rows)
                {
                    string key = !string.IsNullOrWhiteSpace(row.RowId)
                        ? row.RowId.Trim().ToUpperInvariant()
                        : $"{row.PartNo}|{row.MoNo}|{row.StartDate}|{row.BarCode}|{row.InternalSr}|{row.EndDate}".ToUpperInvariant();
                    if (seen.Add(key))
                    {
                        result.Add(row);
                    }
                }
            }
            return result;
        }

        /// <summary>同步全部计划：eLab 查询结果对每个计划算报告状态/状况/提示；「无要求」锁定不动。</summary>
        public int SyncAll(CancellationToken ct, out string error)
        {
            return SyncCore(null, ct, out error);
        }

        /// <summary>只同步指定计划主键（自动上传成功后用，不批量改其他行）。</summary>
        public int SyncPlanIds(IEnumerable<long> planIds, CancellationToken ct, out string error)
        {
            HashSet<long> ids = new(planIds ?? Enumerable.Empty<long>());
            return SyncCore(ids, ct, out error);
        }

        /// <summary>
        /// 本地「检查完成情况」为不通过（No Pass）时：把计划表的报告状态改为「进行中」、
        /// 完成状况改为 Ongoing（与 eLab 判定「未上传」时的对应关系一致），并记下检查时间。
        /// </summary>
        public int MarkLocalCheckNotPass(IEnumerable<long> planIds)
        {
            List<long> ids = (planIds ?? Enumerable.Empty<long>()).Where(id => id > 0).Distinct().ToList();
            if (ids.Count == 0)
            {
                return 0;
            }
            // 与「更新报告状态」一致：Q 开头的工作编号、报告状态「无要求」的不改
            ids = _db.FreeSql.Select<Plan>().Where(p => ids.Contains(p.Id)).ToList()
                .Where(ShouldAutoUpdate).Select(p => p.Id).ToList();
            if (ids.Count == 0)
            {
                return 0;
            }
            DateTime now = DateTime.Now;
            int updated = _db.FreeSql.Update<Plan>()
                .Set(p => p.ReportStatus, ReportStatusKind.InProgress)
                .Set(p => p.Status, ReportVerdictRules.PlanStatusOngoing)
                .Set(p => p.ReportCheckedAt, now)
                .Set(p => p.UpdatedAt, now)
                .Where(p => ids.Contains(p.Id))
                .ExecuteAffrows();
            _logger.Info($"报告完成情况检查不通过，计划报告状态改为「{ReportStatusKind.InProgress}」/ 状况 Ongoing：{updated} 条");
            return updated;
        }

        private int SyncCore(HashSet<long> onlyIds, CancellationToken ct, out string error)
        {
            error = string.Empty;
            if (!_sap.IsLoggedIn)
            {
                error = "尚未登录 SAP和BAP，无法从 eLab 更新报告状态";
                return 0;
            }
            try
            {
                List<Plan> allPlans = _db.FreeSql.Select<Plan>().ToList();
                List<Requisition> allReqs = _db.FreeSql.Select<Requisition>().ToList();
                List<Plan> targets = allPlans
                    .Where(p => (onlyIds == null || onlyIds.Contains(p.Id)) && ShouldAutoUpdate(p))
                    .ToList();
                if (targets.Count == 0)
                {
                    _logger.Info("eLab 报告状态同步：没有需要更新的计划（Q 开头的工作编号、报告状态为「无要求」的已跳过）");
                    return 0;
                }
                List<DateTime> dates = targets.Where(p => p.StartDate.HasValue)
                    .Select(p => p.StartDate.Value.Date).ToList();
                int tolerance = OrtStartDateRules.NormalizeGraceDays(SapService.ReadSettings().OrtPlanStartToleranceDays);
                string dateFrom = dates.Count > 0 ? dates.Min().ToString("yyyyMMdd") : "";
                // eLab 记录的开始日期可能比计划开始日晚一点（允许范围内），查询上界要往后放宽
                string dateTo = dates.Count > 0 ? dates.Max().AddDays(tolerance).ToString("yyyyMMdd") : "";
                List<OrtReportRecord> elabRows = QueryElabByModels(_sap,
                    targets.Select(p => p.ModelName), dateFrom, dateTo, out error);
                if (error.Length > 0)
                {
                    return 0;
                }
                Dictionary<long, OrtPlanPairingResult> pairings = OrtPlanPairing.ResolveAll(allPlans, allReqs);

                int updated = 0;
                foreach (Plan plan in targets)
                {
                    if (ct.IsCancellationRequested)
                    {
                        break;
                    }
                    OrtPlanPairingResult pairing = pairings.TryGetValue(plan.Id, out OrtPlanPairingResult cached)
                        ? cached
                        : OrtPlanPairing.Resolve(plan, allPlans, allReqs);
                    Requisition req = pairing.IsResolved ? pairing.Requisition : null;
                    List<OrtReportRecord> modelRows = elabRows
                        .Where(r => OrtPlanPairRules.SameText(r.PartNo, plan.ModelName)).ToList();
                    OrtElabStatusResult verdict = OrtElabMatchRules.EvaluatePlanStatus(plan, req, modelRows, tolerance);
                    string planStatus = verdict.Uploaded
                        ? ReportVerdictRules.PlanStatusClosed
                        : ReportVerdictRules.PlanStatusOngoing;
                    DateTime now = DateTime.Now;
                    if (string.Equals(plan.ReportStatus, verdict.Status, StringComparison.Ordinal)
                        && string.Equals(plan.Status, planStatus, StringComparison.Ordinal)
                        && string.Equals(plan.ReportCheckNote ?? "", verdict.Note ?? "", StringComparison.Ordinal)
                        && plan.ReportCheckedAt.HasValue)
                    {
                        continue;
                    }
                    plan.ReportStatus = verdict.Status;
                    plan.Status = planStatus;
                    plan.ReportCheckNote = verdict.Note ?? "";
                    plan.ReportCheckedAt = now;
                    plan.UpdatedAt = now;
                    _db.FreeSql.Update<Plan>()
                        .Set(p => p.ReportStatus, plan.ReportStatus)
                        .Set(p => p.Status, plan.Status)
                        .Set(p => p.ReportCheckNote, plan.ReportCheckNote)
                        .Set(p => p.ReportCheckedAt, now)
                        .Set(p => p.UpdatedAt, now)
                        .Where(p => p.Id == plan.Id)
                        .ExecuteAffrows();
                    updated++;
                }
                _logger.Info($"eLab 报告状态同步完成：目标 {targets.Count} 条，更新 {updated} 条（Q 开头、报告状态「无要求」的计划已跳过）"
                             + (error.Length > 0 ? "，错误：" + error : ""));
                return updated;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                _logger.Warn($"eLab 报告状态同步失败：{ex.Message}");
                return 0;
            }
        }
    }
}
