using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;

namespace ORT一键报告.Services
{
    /// <summary>单条（右键静默）自动上传的结论。</summary>
    public sealed class OrtAutoRunOutcome
    {
        public bool Ok { get; set; }
        public bool AlreadyDone { get; set; }
        public bool Inserted { get; set; }
        public bool Uploaded { get; set; }
        public string Message { get; set; } = string.Empty;
        /// <summary>eLab 找到多条无法自动区分、需要用户点选具体报告记录</summary>
        public bool ElabAmbiguous { get; set; }
        public List<OrtReportRecord> ElabCandidates { get; set; } = new();
    }

    /// <summary>
    /// 自动上传报告的编排服务：右键静默单条、批量窗口都调用这里；
    /// 纯规则放在 <see cref="OrtPlanPairRules"/> / <see cref="OrtElabMatchRules"/>。
    /// </summary>
    public sealed class OrtAutoUploadService
    {
        private const string LedgerFileName = "ORT已完成清单.json";
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly DatabaseService _db;
        private readonly SapService _sap;
        private readonly IPermissionService _permission;
        private readonly OrtRegistrationService _registration;
        private readonly OrtUploadService _upload;
        private readonly OrtReportStatusService _status;

        public OrtAutoUploadService(DatabaseService db, SapService sap, IPermissionService permission)
        {
            _db = db ?? throw new ArgumentNullException(nameof(db));
            _sap = sap ?? throw new ArgumentNullException(nameof(sap));
            _permission = permission;
            _registration = new OrtRegistrationService(sap, permission);
            _upload = new OrtUploadService(sap);
            _status = new OrtReportStatusService(db, sap);
        }

        public bool IsLoggedIn => _sap.IsLoggedIn;

        public static string LedgerPath(DatabaseService db)
        {
            return Path.Combine(db?.DataDir ?? "", LedgerFileName);
        }

        public static string CacheDir(DatabaseService db)
        {
            return Path.Combine(db?.DataDir ?? "", "ORT自动上传缓存");
        }

        public List<Plan> LoadPlans() => _db.FreeSql.Select<Plan>().ToList();
        public List<Requisition> LoadRequisitions() => _db.FreeSql.Select<Requisition>().ToList();

        /// <summary>
        /// 保存人工指定的领退配对（null/0 = 清除人工指定，回到自动评分）。保存后持久化在计划表，
        /// 重新扫描/导入/刷新不会覆盖；同一条领退允许被多条计划共用。
        /// </summary>
        public bool SaveManualRequisition(long planId, long? requisitionId, out string error)
        {
            error = string.Empty;
            Plan plan = _db.FreeSql.Select<Plan>().Where(p => p.Id == planId).ToOne();
            if (plan == null)
            {
                error = "计划记录已不存在";
                return false;
            }
            long? value = requisitionId.HasValue && requisitionId.Value > 0 ? requisitionId : null;
            if (value.HasValue)
            {
                Requisition req = _db.FreeSql.Select<Requisition>().Where(r => r.Id == value.Value).ToOne();
                if (req == null)
                {
                    error = "所选领退记录已不存在";
                    return false;
                }
                if (!OrtPlanPairRules.SameText(plan.ModelName, req.ModelName))
                {
                    error = $"领退 {req.RequisitionNo} 的机种（{req.ModelName}）与计划机种（{plan.ModelName}）不一致，不能配对";
                    return false;
                }
            }
            string user = _permission?.CurrentUser ?? "";
            DateTime now = DateTime.Now;
            _db.FreeSql.Update<Plan>()
                .Set(p => p.ManualRequisitionId, value)
                .Set(p => p.UpdatedAt, now)
                .Set(p => p.UpdatedBy, user)
                .Where(p => p.Id == planId)
                .ExecuteAffrows();
            _logger.Info($"计划 {plan.JobNo} 人工领退配对改为：{(value.HasValue ? value.Value.ToString() : "（清除，自动配对）")}，操作者 {user}");
            return true;
        }

        /// <summary>保存人工指定的 eLab 记录 ROWID（空 = 清除，回到自动匹配）。</summary>
        public bool SaveManualElabRow(long planId, string rowId, out string error)
        {
            error = string.Empty;
            Plan plan = _db.FreeSql.Select<Plan>().Where(p => p.Id == planId).ToOne();
            if (plan == null)
            {
                error = "计划记录已不存在";
                return false;
            }
            string value = (rowId ?? "").Trim();
            if (value.Length > 64)
            {
                error = "eLab 记录 ROWID 过长";
                return false;
            }
            string user = _permission?.CurrentUser ?? "";
            _db.FreeSql.Update<Plan>()
                .Set(p => p.ManualElabRowId, value.Length == 0 ? null : value)
                .Set(p => p.UpdatedAt, DateTime.Now)
                .Set(p => p.UpdatedBy, user)
                .Where(p => p.Id == planId)
                .ExecuteAffrows();
            _logger.Info($"计划 {plan.JobNo} 人工指定 eLab ROWID 改为：{(value.Length == 0 ? "（清除，自动匹配）" : value)}，操作者 {user}");
            return true;
        }

        /* ###############################  第一步  ################################ */

        public List<OrtAutoPlanRow> PreviewPlans(IReadOnlyList<Plan> allPlans, IReadOnlyList<Requisition> allReqs,
            string modelFilter, DateTime? from, DateTime? to, SapSettings settings, out string error)
        {
            error = string.Empty;
            settings ??= new SapSettings();
            if (!_sap.IsLoggedIn)
            {
                error = "尚未登录 SAP和BAP，无法查询 eLab";
                return new List<OrtAutoPlanRow>();
            }
            HashSet<string> models = SplitFilter(modelFilter);
            List<Plan> selected = (allPlans ?? new List<Plan>()).Where(p => p != null
                    && (from == null || (p.StartDate.HasValue && p.StartDate.Value.Date >= from.Value.Date))
                    && (to == null || (p.StartDate.HasValue && p.StartDate.Value.Date <= to.Value.Date))
                    && (models.Count == 0 || models.Contains((p.ModelName ?? "").Trim())))
                .ToList();
            if (selected.Count == 0)
            {
                return new List<OrtAutoPlanRow>();
            }
            List<DateTime> dates = selected.Where(p => p.StartDate.HasValue)
                .Select(p => p.StartDate.Value.Date).ToList();
            int tolerance = OrtStartDateRules.NormalizeGraceDays(settings.OrtPlanStartToleranceDays);
            string dateFrom = from?.ToString("yyyyMMdd") ?? (dates.Count > 0 ? dates.Min().ToString("yyyyMMdd") : "");
            string dateTo = dates.Count > 0
                ? dates.Max().AddDays(tolerance).ToString("yyyyMMdd")
                : (to?.ToString("yyyyMMdd") ?? "");
            try
            {
                List<OrtReportRecord> elabRows = OrtReportStatusService.QueryElabByModels(_sap,
                    selected.Select(p => p.ModelName), dateFrom, dateTo, out error);
                if (error.Length > 0)
                {
                    return new List<OrtAutoPlanRow>();
                }
                Dictionary<long, OrtPlanPairingResult> pairings = OrtPlanPairing.ResolveAll(allPlans, allReqs);
                var result = new List<OrtAutoPlanRow>();
                foreach (Plan plan in selected)
                {
                    var modelRows = elabRows.Where(r => OrtPlanPairRules.SameText(r.PartNo, plan.ModelName)).ToList();
                    pairings.TryGetValue(plan.Id, out OrtPlanPairingResult cached);
                    result.Add(BuildPlanRow(plan, allPlans, allReqs, modelRows, settings, cached));
                }
                return result;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                _logger.Warn($"自动上传第一步预览失败：{ex.Message}");
                return new List<OrtAutoPlanRow>();
            }
        }

        private static OrtAutoPlanRow BuildPlanRow(Plan plan, IReadOnlyList<Plan> allPlans,
            IReadOnlyList<Requisition> allReqs, IReadOnlyList<OrtReportRecord> elabRows, SapSettings settings,
            OrtPlanPairingResult cachedPairing = null)
        {
            var row = new OrtAutoPlanRow
            {
                PlanId = plan.Id,
                JobNo = (plan.JobNo ?? "").Trim(),
                PlanModel = (plan.ModelName ?? "").Trim(),
                Model = (plan.ModelName ?? "").Trim(),
                TestProject = (plan.TestItem ?? "").Trim(),
                SampleSize = (plan.SampleSize ?? "").Trim(),
                Stage = (plan.Stage ?? "").Trim(),
                StartDate = OrtPlanPairRules.DateKey(plan.StartDate),
                TestUser = (settings?.OrtTestUser ?? "").Trim()
            };
            OrtPlanPairingResult pairing = cachedPairing ?? OrtPlanPairing.Resolve(plan, allPlans, allReqs);
            if (!pairing.IsResolved)
            {
                return SkipPlan(row, pairing.Reason + "（可在计划表右键「领退配对…」人工指定）");
            }
            Requisition req = pairing.Requisition;
            row.RequisitionId = req.Id;
            row.RequisitionNo = (req.RequisitionNo ?? "").Trim();
            row.WorkOrder = (req.WorkOrder ?? "").Trim();
            row.Barcode = OrtPlanPairRules.FirstLine(req.SN);
            if (string.IsNullOrWhiteSpace(row.Model)) return SkipPlan(row, "计划没有机种");
            if (string.IsNullOrWhiteSpace(row.StartDate)) return SkipPlan(row, "计划没有开始日期");
            if (string.IsNullOrWhiteSpace(row.TestProject)) return SkipPlan(row, "计划没有测试项目");
            if (string.IsNullOrWhiteSpace(row.SampleSize)) return SkipPlan(row, "计划没有样品数");
            if (string.IsNullOrWhiteSpace(row.TestUser)) return SkipPlan(row, "未设置预设测试人员");
            if (string.IsNullOrWhiteSpace(row.Barcode)) return SkipPlan(row, "领退记录没有 S/N（外控条码）");

            int tolerance = OrtStartDateRules.NormalizeGraceDays(settings?.OrtPlanStartToleranceDays ?? 0);
            OrtElabResolution existing = OrtElabMatchRules.ResolveForPlan(plan, req, elabRows, tolerance);
            if (existing.Record != null)
            {
                OrtReportRecord found = existing.Record;
                row.Status = "已存在";
                row.Message = $"eLab 已有记录（{existing.Basis}，ROWID {found.RowId}）";
                row.ElabRowId = found.RowId;
                row.ElabMoNo = found.MoNo;
                row.ElabBarCode = found.BarCode;
                row.ElabFileName = found.FileName;
                row.ElabFilePath = found.FilePath;
                row.CanInsert = false;
                return row;
            }
            if (existing.Candidates.Count > 1)
            {
                return SkipPlan(row, existing.Note + "；请在计划表右键「指定 eLab 报告…」选定");
            }
            row.Status = "待新增";
            row.CanInsert = true;
            return row;
        }

        private static OrtAutoPlanRow SkipPlan(OrtAutoPlanRow row, string reason)
        {
            row.Status = "跳过";
            row.Message = reason;
            row.CanInsert = false;
            return row;
        }

        private static HashSet<string> SplitFilter(string filter)
        {
            return new HashSet<string>((filter ?? "").Split(new[] { ',', '，', ';', '；' },
                    StringSplitOptions.RemoveEmptyEntries).Select(s => s.Trim())
                .Where(s => s.Length > 0), StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>执行一笔「待新增」。写前重新读取数据库和配对规则；失败只改传入行状态。</summary>
        public OrtAutoPlanRow ExecuteInsertPlan(OrtAutoPlanRow input, SapSettings settings)
        {
            OrtAutoPlanRow row = input ?? new OrtAutoPlanRow();
            try
            {
                settings ??= SapService.ReadSettings();
                if (!_sap.IsLoggedIn) return FailPlan(row, "尚未登录 SAP和BAP");
                if (string.IsNullOrWhiteSpace(settings.OrtTestUser))
                    return FailPlan(row, "未设置预设测试人员，请先在 ORT 上传预设里填写");
                if (!row.CanInsert) return FailPlan(row, "这一行不可新增（" + row.Message + "）");

                List<Plan> allPlans = LoadPlans();
                List<Requisition> allReqs = LoadRequisitions();
                Plan plan = allPlans.FirstOrDefault(p => p.Id == row.PlanId);
                Requisition req = allReqs.FirstOrDefault(r => r.Id == row.RequisitionId);
                if (plan == null) return FailPlan(row, "计划记录已不存在");
                if (req == null) return FailPlan(row, "领退记录已不存在");
                OrtPlanPairingResult pairing = OrtPlanPairing.Resolve(plan, allPlans, allReqs);
                if (!pairing.IsResolved || pairing.Requisition.Id != req.Id)
                    return FailPlan(row, "计划↔领退配对已变化或不明确，请重新预览或指定领退记录");
                if (string.IsNullOrWhiteSpace(plan.TestItem)) return FailPlan(row, "计划没有测试项目");
                if (string.IsNullOrWhiteSpace(plan.SampleSize)) return FailPlan(row, "计划没有样品数");
                string sn = OrtPlanPairRules.FirstLine(req.SN);
                if (string.IsNullOrWhiteSpace(sn)) return FailPlan(row, "领退记录没有 S/N（外控条码）");

                OrtRecordRequest request = _registration.BuildRequest(req, plan, settings, out string buildError);
                if (request == null || buildError.Length > 0) return FailPlan(row, buildError);
                request.TestUser = settings.OrtTestUser.Trim();
                request.TestProject = plan.TestItem.Trim();
                request.Qty = plan.SampleSize.Trim();

                List<string> workOrders = OrtPlanPairRules.Lines(req.WorkOrder);
                if (workOrders.Count == 0) return FailPlan(row, "领退表没有 WorkOrder，无法确定工令");
                OrtLookupResult lookup = _sap.LookupOrt(sn, plan.ModelName, request.TestUser, null,
                    string.Join("\n", workOrders));
                if (lookup.Candidates.Count > 0)
                {
                    if (!lookup.ExpectedMoMatched)
                        return FailPlan(row, BuildLookupMismatchMessage(workOrders, lookup.Candidates));
                    if (lookup.CandidateAmbiguous)
                    {
                        List<OrtLookupCandidate> matched = lookup.Candidates
                            .Where(c => workOrders.Any(mo => OrtPlanPairRules.SameText(mo, c.MoNo))).ToList();
                        return FailPlan(row, "SIM94 查到多条符合领退工令的记录，无法唯一确定："
                                             + DescribeLookupCandidates(matched) + "；请人工确认工令资料后重试");
                    }
                    if (!string.IsNullOrWhiteSpace(lookup.MoNo)) request.MoNo = lookup.MoNo.Trim();
                    OrtLookupCandidate chosen = lookup.Candidates.FirstOrDefault(c =>
                        OrtPlanPairRules.SameText(c.MoNo, lookup.MoNo)
                        && OrtPlanPairRules.SameText(c.PalletNo, lookup.PalletNo));
                    if (chosen != null && !string.IsNullOrWhiteSpace(chosen.PartNo)
                        && !OrtPlanPairRules.SameText(chosen.PartNo, plan.ModelName))
                        return FailPlan(row, $"条码带出的机种 {chosen.PartNo} 与计划机种 {plan.ModelName} 不一致");
                }
                else
                {
                    string lookupMo = (lookup.MoNo ?? "").Trim();
                    if (lookupMo.Length > 0)
                    {
                        if (!workOrders.Any(mo => OrtPlanPairRules.SameText(mo, lookupMo)))
                            return FailPlan(row, $"条码带出的工令 {lookupMo} 不在领退表 WorkOrder 里");
                        request.MoNo = lookupMo;
                    }
                    else if (workOrders.Count == 1)
                    {
                        // 原程序很多条码在 SIM94 没有对照，工令带不出来；此时用领退表的 WorkOrder 补齐。
                        request.MoNo = workOrders[0];
                    }
                    else
                    {
                        return FailPlan(row, "条码带不出工令且领退表有多个 WorkOrder，无法确定工令");
                    }
                }
                if (!string.IsNullOrWhiteSpace(lookup.PartNo)
                    && !OrtPlanPairRules.SameText(lookup.PartNo, plan.ModelName))
                    return FailPlan(row, $"条码带出的机种 {lookup.PartNo} 与计划机种 {plan.ModelName} 不一致");

                (bool ok, string message) = _registration.Register(request, skipIfExists: true,
                    selectedLookup: lookup.Candidates.Count > 0 ? lookup : null);
                if (!ok) return FailPlan(row, message);
                bool already = message != null && message.Contains("已经登记过");
                row.Status = already ? "已存在" : "新增成功";
                row.Message = already ? message : "已登记 SIM621（ORT_NO=" + request.PalletNo + "）";
                row.CanInsert = false;
                if (!string.IsNullOrWhiteSpace(request.PalletNo))
                {
                    DateTime now = DateTime.Now;
                    _db.FreeSql.Update<Plan>()
                        .Set(p => p.OrtNo, request.PalletNo)
                        .Set(p => p.OrtRegisteredAt, now)
                        .Set(p => p.UpdatedAt, now)
                        .Where(p => p.Id == plan.Id).ExecuteAffrows();
                    _db.FreeSql.Update<Requisition>()
                        .Set(r => r.OrtNo, request.PalletNo)
                        .Set(r => r.OrtRegisteredAt, now)
                        .Set(r => r.UpdatedAt, now)
                        .Where(r => r.Id == req.Id).ExecuteAffrows();
                }
                _logger.Info($"自动上传补录记录：{plan.ModelName}/{plan.JobNo} SN={sn} 结果={row.Status}"
                             + (already ? "" : " ORT_NO=" + request.PalletNo));
                return row;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "自动上传补录记录失败");
                return FailPlan(row, ex.Message);
            }
        }

        private static OrtAutoPlanRow FailPlan(OrtAutoPlanRow row, string message)
        {
            row.Status = "失败";
            row.Message = message ?? "";
            row.CanInsert = false;
            return row;
        }

        /// <summary>把 SIM94 候选行简要列出，用来解释为什么没有自动选中。</summary>
        private static string DescribeLookupCandidates(IEnumerable<OrtLookupCandidate> candidates)
        {
            List<OrtLookupCandidate> list = (candidates ?? Enumerable.Empty<OrtLookupCandidate>())
                .Where(c => c != null).ToList();
            const int max = 8;
            string text = string.Join("；", list.Take(max).Select(c =>
                $"{(c.IsRework ? "重工" : "正常")}工令 {c.MoNo} / 棧板 {c.PalletNo}"));
            if (list.Count > max) text += $" … 共 {list.Count} 条";
            return text;
        }

        private static string BuildLookupMismatchMessage(IEnumerable<string> workOrders,
            IEnumerable<OrtLookupCandidate> candidates)
        {
            string expected = string.Join("/", (workOrders ?? Enumerable.Empty<string>())
                .Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim()));
            return $"领退工令 {expected} 在 SIM94 没有对应行；条码查到：{DescribeLookupCandidates(candidates)}";
        }

        /* ###############################  第二步  ################################ */

        public List<OrtAutoReportRow> PreviewReports(IEnumerable<OrtReportRow> manifestRows, SapSettings settings,
            out string error)
        {
            error = string.Empty;
            settings ??= new SapSettings();
            if (!_sap.IsLoggedIn)
            {
                error = "尚未登录 SAP和BAP，无法查询 eLab";
                return new List<OrtAutoReportRow>();
            }
            List<OrtReportRow> sources = (manifestRows ?? Enumerable.Empty<OrtReportRow>())
                .Where(r => r != null).ToList();
            if (sources.Count == 0)
            {
                return new List<OrtAutoReportRow>();
            }
            List<DateTime> dates = sources.Select(r => OrtRecordRules.NormalizeDate(r.StartDate))
                .Where(d => d.HasValue).Select(d => d.Value.Date).ToList();
            int tolerance = OrtStartDateRules.NormalizeGraceDays(settings?.OrtPlanStartToleranceDays ?? 0);
            // eLab 记录的开始日期（计划开始日）可能比报告开始日早一点点，查询下界往前放宽允许天数
            string dateFrom = dates.Count > 0 ? dates.Min().AddDays(-tolerance).ToString("yyyyMMdd") : "";
            string dateTo = dates.Count > 0 ? dates.Max().ToString("yyyyMMdd") : "";
            try
            {
                List<OrtReportRecord> elabRows = OrtReportStatusService.QueryElabByModels(_sap,
                    sources.Select(r => r.Model), dateFrom, dateTo, out error);
                if (error.Length > 0) return new List<OrtAutoReportRow>();
                return sources.Select(r => BuildReportRow(r, elabRows, settings)).ToList();
            }
            catch (Exception ex)
            {
                error = ex.Message;
                _logger.Warn($"自动上传第二步预览失败：{ex.Message}");
                return new List<OrtAutoReportRow>();
            }
        }

        private static OrtAutoReportRow BuildReportRow(OrtReportRow source, IReadOnlyList<OrtReportRecord> elabRows,
            SapSettings settings)
        {
            var row = new OrtAutoReportRow
            {
                Source = source,
                Model = (source.Model ?? "").Trim(),
                Sn = (source.Sn ?? "").Trim(),
                StartDate = OrtRecordRules.NormalizeDateText(source.StartDate),
                EndDate = OrtRecordRules.NormalizeDateText(source.EndDate),
                ReportName = string.IsNullOrWhiteSpace(source.ReportName) ? (source.Folder ?? "").Trim() : source.ReportName.Trim(),
                Zip = (source.Zip ?? "").Trim(),
                FileVer = string.IsNullOrWhiteSpace(settings.OrtReportVersion) ? "A01" : settings.OrtReportVersion.Trim(),
                Result = (source.TestResult ?? "").Trim().ToUpperInvariant()
            };
            if (row.Model.Length == 0 || row.StartDate.Length == 0)
                return SkipReport(row, "报告清单缺少机种或开始日期");
            int matchTolerance = OrtStartDateRules.NormalizeGraceDays(settings?.OrtPlanStartToleranceDays ?? 0);
            List<OrtReportRecord> matches = OrtElabMatchRules.UploadMatches(elabRows, row.Model, row.StartDate, matchTolerance);
            if (matches.Count == 0)
                return SkipReport(row, "eLab 未找到同机种且开始日期在允许范围内的记录");
            if (matches.Count > 1)
                return SkipReport(row, $"eLab 同机种且开始日期在允许范围内查到 {matches.Count} 条，无法区分");
            OrtReportRecord record = matches[0];
            FillMatched(row, record);
            if (OrtElabMatchRules.IsUploaded(record))
            {
                if (OrtPlanPairRules.SameText(record.FileName, row.ReportName))
                {
                    row.Status = "已上传";
                    row.Message = "eLab 已有相同报告，跳过";
                    row.CanUpload = false;
                    return row;
                }
                return SkipReport(row, $"eLab 已有不同报告：{record.FileName}");
            }
            if (string.IsNullOrWhiteSpace(row.ReportName)) return SkipReport(row, "报告检查工具没有给出报告名");
            if (string.IsNullOrWhiteSpace(row.Zip) || !File.Exists(row.Zip))
                return SkipReport(row, "压缩包不存在");
            if (string.IsNullOrWhiteSpace(row.Result)) row.Result = (record.Result ?? "").Trim().ToUpperInvariant();
            if (string.IsNullOrWhiteSpace(row.Result)) return SkipReport(row, "报告测试结果未知");
            if (string.IsNullOrWhiteSpace(row.EndDate)) row.EndDate = OrtRecordRules.NormalizeDateText(record.EndDate);
            if (string.IsNullOrWhiteSpace(row.EndDate)) return SkipReport(row, "报告结束日期未知");
            if (string.IsNullOrWhiteSpace(settings.OrtUploadUser))
                return SkipReport(row, "未设置预设上传人员");
            row.Status = "待上传";
            row.Message = "匹配 ROWID " + record.RowId;
            row.CanUpload = true;
            return row;
        }

        private static OrtAutoReportRow SkipReport(OrtAutoReportRow row, string reason)
        {
            row.Status = "跳过";
            row.Message = reason ?? "";
            row.CanUpload = false;
            return row;
        }

        private static void FillMatched(OrtAutoReportRow row, OrtReportRecord record)
        {
            if (record == null) return;
            row.MatchedRowId = record.RowId;
            row.MatchedMoNo = record.MoNo;
            row.MatchedBarCode = record.BarCode;
            row.MatchedFileName = record.FileName;
            row.MatchedFileVer = record.FileVer;
            row.MatchedFilePath = record.FilePath;
        }

        /// <summary>
        /// 执行一笔报告上传。写前重新查询 eLab；默认目标冲突/已有不同报告一律不覆盖，
        /// 只有 overwrite=true（用户在「检查完成情况」窗口确认过「覆盖上传」）才允许覆盖共享 zip 并回写同一条 SIM621。
        /// </summary>
        public OrtAutoReportRow ExecuteUploadReport(OrtAutoReportRow input, SapSettings settings, bool overwrite = false)
        {
            OrtAutoReportRow row = input ?? new OrtAutoReportRow();
            try
            {
                settings ??= SapService.ReadSettings();
                if (!_sap.IsLoggedIn) return FailReport(row, "尚未登录 SAP和BAP");
                if (string.IsNullOrWhiteSpace(settings.OrtUploadUser))
                    return FailReport(row, "未设置预设上传人员，请先在 ORT 上传预设里填写");
                if (!row.CanUpload) return FailReport(row, "这一行不可上传（" + row.Message + "）");
                if (string.IsNullOrWhiteSpace(row.Model) || string.IsNullOrWhiteSpace(row.StartDate))
                    return FailReport(row, "缺少机种或开始日期");
                if (string.IsNullOrWhiteSpace(row.ReportName)) return FailReport(row, "报告名为空");
                if (string.IsNullOrWhiteSpace(row.Zip) || !File.Exists(row.Zip))
                    return FailReport(row, "压缩包不存在");
                string finalResult = string.IsNullOrWhiteSpace(row.Result) ? "" : row.Result.Trim().ToUpperInvariant();
                string endDate = OrtRecordRules.NormalizeDateText(row.EndDate);
                string fileVer = string.IsNullOrWhiteSpace(row.FileVer)
                    ? (string.IsNullOrWhiteSpace(settings.OrtReportVersion) ? "A01" : settings.OrtReportVersion.Trim())
                    : row.FileVer.Trim();

                int tolerance = OrtStartDateRules.NormalizeGraceDays(settings.OrtPlanStartToleranceDays);
                DateTime? reportDate = OrtRecordRules.NormalizeDate(row.StartDate);
                string queryFrom = reportDate.HasValue ? reportDate.Value.AddDays(-tolerance).ToString("yyyyMMdd") : row.StartDate;
                string queryTo = reportDate.HasValue ? reportDate.Value.ToString("yyyyMMdd") : row.StartDate;
                List<OrtReportRecord> elabRows = OrtReportStatusService.QueryElabByModels(_sap,
                    new[] { row.Model }, queryFrom, queryTo, out string queryError);
                if (queryError.Length > 0) return FailReport(row, queryError);
                // 预览/配对时已经确定了具体的 eLab 记录（例如工令+条码强匹配）就直接用那个 ROWID，
                // 避免同机种在允许日期范围内另有记录时被误判成多条；
                // 没带 ROWID 时才按「机种 + 开始日期在允许范围内」匹配。
                string matchedRowId = (row.MatchedRowId ?? "").Trim();
                List<OrtReportRecord> matches = matchedRowId.Length > 0
                    ? elabRows.Where(r => r != null && OrtPlanPairRules.SameText(r.RowId, matchedRowId)).ToList()
                    : OrtElabMatchRules.UploadMatches(elabRows, row.Model, row.StartDate, tolerance);
                if (matches.Count == 0) return FailReport(row, "eLab 未找到同机种且开始日期在允许范围内的记录");
                if (matches.Count > 1) return FailReport(row, $"eLab 同机种且开始日期在允许范围内查到 {matches.Count} 条，无法区分");
                OrtReportRecord record = matches[0];
                FillMatched(row, record);
                if (OrtElabMatchRules.IsUploaded(record))
                {
                    if (!overwrite && OrtPlanPairRules.SameText(record.FileName, row.ReportName))
                    {
                        row.Status = "已上传";
                        row.Message = "eLab 已有相同报告，跳过";
                        row.CanUpload = false;
                        return row;
                    }
                    if (!overwrite)
                    {
                        return FailReport(row, $"eLab 已有不同报告：{record.FileName}");
                    }
                }
                if (string.IsNullOrWhiteSpace(finalResult))
                {
                    finalResult = (record.Result ?? "").Trim().ToUpperInvariant();
                }
                if (string.IsNullOrWhiteSpace(finalResult)) return FailReport(row, "测试结果未知（需要 PASS/FAIL）");
                if (string.IsNullOrWhiteSpace(endDate)) endDate = OrtRecordRules.NormalizeDateText(record.EndDate);
                if (string.IsNullOrWhiteSpace(endDate)) return FailReport(row, "结束日期为空");
                if (!Directory.Exists(OrtUploadService.ReportShareRoot))
                    return FailReport(row, "报告共享 " + OrtUploadService.ReportShareRoot + " 访问不可用");
                string zipName = Path.GetFileName(row.Zip);
                string target = Path.Combine(OrtUploadService.ReportShareRoot, zipName);
                if (!overwrite && File.Exists(target))
                    return FailReport(row, "共享已存在同名 zip：" + zipName + "（不自动覆盖）");

                (bool ok, string message, string filePath, bool needOverwrite) = _upload.Upload(record, row.Zip,
                    row.ReportName, fileVer, finalResult, settings.OrtUploadUser.Trim(), endDate, overwrite: overwrite);
                if (!ok)
                {
                    return FailReport(row, needOverwrite && !overwrite ? "共享已存在同名 zip（不自动覆盖）" : message);
                }
                row.Result = finalResult;
                row.EndDate = endDate;
                row.FileVer = fileVer;
                row.Status = "已上传";
                row.Message = "已上传 " + row.ReportName + " / " + fileVer;
                row.CanUpload = false;
                row.MatchedFileName = row.ReportName;
                row.MatchedFileVer = fileVer;
                row.MatchedFilePath = filePath;
                if (row.Source != null)
                {
                    row.Source.Status = OrtReportStatus.Done;
                    row.Source.Note = "自动上传成功";
                    row.Source.ReportName = row.ReportName;
                    row.Source.TestResult = finalResult;
                }
                List<long> planIds = MarkUploadedPlans(record, row, DateTime.Now, tolerance);
                if (row.Source != null)
                {
                    _ = OrtReportPackageService.AppendDoneRecord(LedgerPath(_db), row.Source,
                        Path.Combine(OrtUploadService.ReportShareRoot, zipName), "auto");
                }
                _ = _status.SyncPlanIds(planIds, CancellationToken.None, out _);
                _logger.Info($"自动上传报告成功：{row.Model} {row.StartDate} SN={row.Sn} ROWID={record.RowId} "
                             + $"报告={row.ReportName} 版本={fileVer} 结果={finalResult}");
                return row;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "自动上传报告失败");
                return FailReport(row, ex.Message);
            }
        }

        private static OrtAutoReportRow FailReport(OrtAutoReportRow row, string message)
        {
            row.Status = "失败";
            row.Message = message ?? "";
            row.CanUpload = false;
            return row;
        }

        private List<long> MarkUploadedPlans(OrtReportRecord record, OrtAutoReportRow row, DateTime now, int toleranceDays)
        {
            List<Plan> all = LoadPlans();
            List<Plan> plans = all.Where(p =>
                    (!string.IsNullOrWhiteSpace(record.PalletNo) && OrtPlanPairRules.SameText(p.OrtNo, record.PalletNo))
                    || (OrtPlanPairRules.SameText(p.ModelName, row.Model)
                        && OrtStartDateRules.IsReportStartAllowed(OrtPlanPairRules.DateKey(p.StartDate),
                            row.StartDate, toleranceDays, out _)))
                .ToList();
            string text = "已上傳 " + now.ToString("yyyyMMdd");
            foreach (Plan plan in plans)
            {
                plan.UploadELab = text;
                _db.FreeSql.Update<Plan>()
                    .Set(p => p.UploadELab, text)
                    .Set(p => p.UpdatedAt, now)
                    .Where(p => p.Id == plan.Id).ExecuteAffrows();
            }
            return plans.Select(p => p.Id).Distinct().ToList();
        }

        public int SyncStatuses(IEnumerable<long> planIds)
        {
            int count = _status.SyncPlanIds(planIds, CancellationToken.None, out string error);
            if (error.Length > 0) _logger.Warn($"自动上传后同步报告状态失败：{error}");
            return count;
        }

        public int SyncAllStatuses(out string error)
        {
            return _status.SyncAll(CancellationToken.None, out error);
        }

        /* ###############################  右键静默单条  ################################ */

        public OrtAutoRunOutcome RunSinglePlan(Plan plan, Requisition req, ReportLink link, SapSettings settings,
            Action<string> log = null, CancellationToken ct = default, bool overwrite = false)
        {
            var outcome = new OrtAutoRunOutcome();
            try
            {
                settings ??= SapService.ReadSettings();
                if (!_sap.IsLoggedIn)
                {
                    outcome.Message = "尚未登录 SAP和BAP";
                    return outcome;
                }
                if (string.IsNullOrWhiteSpace(settings.OrtTestUser))
                {
                    outcome.Message = "未设置预设测试人员，请先在 ORT 上传预设里填写";
                    return outcome;
                }
                if (string.IsNullOrWhiteSpace(settings.OrtUploadUser))
                {
                    outcome.Message = "未设置预设上传人员，请先在 ORT 上传预设里填写";
                    return outcome;
                }
                if (plan == null)
                {
                    outcome.Message = "未找到对应计划记录";
                    return outcome;
                }
                if (link == null || string.IsNullOrWhiteSpace(link.ReportDir) || !Directory.Exists(link.ReportDir))
                {
                    outcome.Message = "未找到报告文件夹，请先更新报告索引";
                    return outcome;
                }
                string reportFolder = OrtReportCheckService.ResolveReportFolder(link);
                if (!Directory.Exists(reportFolder))
                {
                    outcome.Message = "未找到报告文件夹，请先更新报告索引";
                    return outcome;
                }
                List<Plan> allPlans = LoadPlans();
                List<Requisition> allReqs = LoadRequisitions();
                Plan dbPlan = allPlans.FirstOrDefault(p => p.Id == plan.Id);
                if (dbPlan == null)
                {
                    outcome.Message = "计划记录已不存在";
                    return outcome;
                }
                OrtPlanPairingResult pairing = OrtPlanPairing.Resolve(dbPlan, allPlans, allReqs);
                if (!pairing.IsResolved)
                {
                    outcome.Message = pairing.Reason;
                    return outcome;
                }
                Requisition dbReq = pairing.Requisition;
                if (req != null && req.Id != dbReq.Id)
                {
                    outcome.Message = $"传入的领退 {req.RequisitionNo} 与当前配对 {dbReq.RequisitionNo} 不一致，请重新确认领退记录";
                    return outcome;
                }
                if (string.IsNullOrWhiteSpace(dbPlan.TestItem) || string.IsNullOrWhiteSpace(dbPlan.SampleSize)
                    || string.IsNullOrWhiteSpace(OrtPlanPairRules.FirstLine(dbReq.SN)))
                {
                    outcome.Message = "计划缺少测试项目/样品数或领退缺少 S/N";
                    return outcome;
                }

                // 先查 eLab：已有同报告且共享文件存在就直接成功（不重复检查打包）。
                string sn = OrtPlanPairRules.FirstLine(dbReq.SN);
                List<OrtReportRecord> existingRows = _sap.QueryElabRecords(dbPlan.ModelName, "", "", "", sn, "", 
                    "00000000", "99999999", false, 5000);
                int planGraceDays = OrtStartDateRules.NormalizeGraceDays(settings.OrtPlanStartToleranceDays);
                OrtElabResolution existingResolution = OrtElabMatchRules.ResolveForPlan(
                    dbPlan, dbReq, existingRows, planGraceDays);
                if (existingResolution.Record == null && existingResolution.Candidates.Count > 1)
                {
                    outcome.ElabAmbiguous = true;
                    outcome.ElabCandidates = existingResolution.Candidates;
                    outcome.Message = existingResolution.Note + "；请选择对应的 eLab 报告";
                    return outcome;
                }
                if (existingResolution.Record == null && !string.IsNullOrWhiteSpace(plan.ManualElabRowId)
                    && !string.IsNullOrWhiteSpace(existingResolution.Note))
                {
                    outcome.Message = existingResolution.Note;
                    return outcome;
                }
                OrtReportRecord existing = existingResolution.Record;

                // 检查/打包报告，并做写库前的预检（机种、开始日期、共享、目标冲突）。
                string packageOutDir = OrtReportCheckService.ResolvePackageOutDir(settings);
                try
                {
                    Directory.CreateDirectory(packageOutDir);
                }
                catch (Exception ex)
                {
                    outcome.Message = $"报告打包目录不可用：{packageOutDir}（{ex.Message}）";
                    return outcome;
                }
                OrtReportCheckOptions options = new()
                {
                    OutDir = packageOutDir,
                    PlanStartDate = OrtPlanPairRules.DateKey(dbPlan.StartDate),
                    PlanStartGraceDays = planGraceDays
                };
                OrtReportCheckResult check = OrtReportCheckService.CheckAndPack(reportFolder, options, log);
                if (!check.Ok)
                {
                    // 检查完成情况 No Pass：计划表报告状态改为「进行中」、状况 Ongoing
                    // （Q 开头的工作编号、报告状态「无要求」的计划按规则跳过，不改）
                    if (OrtReportStatusService.ShouldAutoUpdate(dbPlan))
                    {
                        try
                        {
                            _status.MarkLocalCheckNotPass(new[] { dbPlan.Id });
                            dbPlan.ReportStatus = ReportStatusKind.InProgress;
                            dbPlan.Status = ReportVerdictRules.PlanStatusOngoing;
                        }
                        catch (Exception ex)
                        {
                            _logger.Warn(ex, "报告检查未通过后更新计划报告状态失败");
                        }
                    }
                    outcome.Message = "报告检查未通过：" + Shorten(string.Join("；", check.Issues), 220);
                    return outcome;
                }
                string reportName = (check.Name ?? "").Trim();
                string reportModel = (check.Model ?? "").Trim();
                string reportStart = OrtRecordRules.NormalizeDateText(check.StartDate);
                string planStart = OrtPlanPairRules.DateKey(dbPlan.StartDate);
                if (reportName.Length == 0 || reportModel.Length == 0 || reportStart.Length == 0)
                {
                    outcome.Message = "报告检查没有给出完整的报告名/机种/开始日期";
                    return outcome;
                }
                if (!OrtPlanPairRules.SameText(reportModel, dbPlan.ModelName))
                {
                    outcome.Message = $"报告机种（{reportModel}）与计划机种（{dbPlan.ModelName}）不一致";
                    return outcome;
                }
                if (!OrtStartDateRules.IsReportStartAllowed(planStart, reportStart, planGraceDays, out string startError))
                {
                    outcome.Message = startError;
                    return outcome;
                }
                if (!Directory.Exists(OrtUploadService.ReportShareRoot))
                {
                    outcome.Message = "报告共享 " + OrtUploadService.ReportShareRoot + " 访问不可用";
                    return outcome;
                }
                string zipName = string.IsNullOrWhiteSpace(check.Zip) ? "" : Path.GetFileName(check.Zip);
                if (zipName.Length == 0 || !File.Exists(check.Zip))
                {
                    outcome.Message = "报告压缩包不存在";
                    return outcome;
                }
                if (existing != null && OrtElabMatchRules.IsUploaded(existing))
                {
                    string existingZip = Path.Combine(OrtUploadService.ReportShareRoot,
                        Path.GetFileName(existing.FilePath));
                    if (!File.Exists(existingZip) && !overwrite)
                    {
                        outcome.Message = "eLab 标记已上传但共享报告文件不存在，需人工核对";
                        return outcome;
                    }
                    if (!overwrite && OrtPlanPairRules.SameText(existing.FileName, reportName))
                    {
                        outcome.Ok = true;
                        outcome.AlreadyDone = true;
                        outcome.Message = $"已上传（{existing.FileName} / {existing.FileVer}），无需重复处理";
                        return outcome;
                    }
                    if (!overwrite)
                    {
                        outcome.Message = $"eLab 已有不同报告：{existing.FileName}，不自动覆盖";
                        return outcome;
                    }
                }
                if (!overwrite && existing == null && File.Exists(Path.Combine(OrtUploadService.ReportShareRoot, zipName)))
                {
                    outcome.Message = "共享已存在同名 zip：" + zipName + "（不自动覆盖）";
                    return outcome;
                }

                var reportRow = new OrtAutoReportRow
                {
                    Model = reportModel,
                    Sn = (check.Sn ?? "").Trim(),
                    StartDate = reportStart,
                    EndDate = OrtRecordRules.NormalizeDateText(check.EndDate),
                    ReportName = reportName,
                    Zip = check.Zip,
                    FileVer = string.IsNullOrWhiteSpace(settings.OrtReportVersion) ? "A01" : settings.OrtReportVersion.Trim(),
                    Result = (check.TestResult ?? "").Trim().ToUpperInvariant(),
                    Source = new OrtReportRow
                    {
                        Model = reportModel,
                        Folder = reportName,
                        Sn = check.Sn ?? "",
                        StartDate = reportStart,
                        EndDate = OrtRecordRules.NormalizeDateText(check.EndDate),
                        Zip = check.Zip,
                        Status = OrtReportStatus.Pending,
                        ReportName = reportName,
                        TestResult = check.TestResult ?? ""
                    }
                };
                if (existing != null)
                {
                    reportRow.MatchedRowId = existing.RowId ?? "";
                }
                // 覆盖上传：在 eLab 现有版本上递增（与手工上传窗口一样 A01 → A02），不沿用旧版本号
                if (overwrite && !string.IsNullOrWhiteSpace(reportRow.FileVer) && existing != null
                    && OrtElabMatchRules.IsUploaded(existing))
                {
                    reportRow.FileVer = OrtUploadService.SuggestVersion(existing);
                }
                if (string.IsNullOrWhiteSpace(reportRow.Result))
                    reportRow.Result = (existing?.Result ?? "").Trim().ToUpperInvariant();
                if (string.IsNullOrWhiteSpace(reportRow.Result))
                {
                    outcome.Message = "报告测试结果未知（需要 PASS/FAIL），不能自动上传";
                    return outcome;
                }
                if (string.IsNullOrWhiteSpace(reportRow.EndDate))
                    reportRow.EndDate = OrtRecordRules.NormalizeDateText(existing?.EndDate);
                if (string.IsNullOrWhiteSpace(reportRow.EndDate))
                {
                    outcome.Message = "报告结束日期未知，不能自动上传";
                    return outcome;
                }

                if (existing == null)
                {
                    var insertRow = new OrtAutoPlanRow
                    {
                        PlanId = dbPlan.Id,
                        RequisitionId = dbReq.Id,
                        JobNo = dbPlan.JobNo ?? "",
                        PlanModel = dbPlan.ModelName ?? "",
                        Model = dbPlan.ModelName ?? "",
                        TestProject = dbPlan.TestItem ?? "",
                        SampleSize = dbPlan.SampleSize ?? "",
                        StartDate = planStart,
                        TestUser = settings.OrtTestUser.Trim(),
                        Status = "待新增",
                        CanInsert = true
                    };
                    insertRow = ExecuteInsertPlan(insertRow, settings);
                    if (!insertRow.CanInsert && insertRow.Status == "失败")
                    {
                        outcome.Message = "补录失败：" + insertRow.Message;
                        return outcome;
                    }
                    outcome.Inserted = insertRow.Status == "新增成功";
                }

                reportRow.CanUpload = true;
                reportRow.Status = "待上传";
                reportRow = ExecuteUploadReport(reportRow, settings, overwrite: overwrite);
                outcome.Uploaded = reportRow.Status == "已上传";
                outcome.Ok = outcome.Uploaded;
                outcome.Message = outcome.Uploaded
                    ? (overwrite ? "已覆盖上传：" + reportRow.Message
                        : (outcome.Inserted ? "已补录并上传：" + reportRow.Message : reportRow.Message))
                    : (outcome.Inserted ? "记录已补录，但报告上传失败：" + reportRow.Message : reportRow.Message);
                _ = SyncStatuses(new[] { dbPlan.Id });
                return outcome;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "右键静默自动上传失败");
                outcome.Message = ex.Message;
                return outcome;
            }
        }

        private static string Shorten(string text, int max)
        {
            if (string.IsNullOrEmpty(text) || text.Length <= max) return text ?? "";
            return text.Substring(0, max - 1) + "…";
        }
    }
}
