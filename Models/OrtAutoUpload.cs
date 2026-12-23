using System;
using System.Collections.Generic;
using System.Linq;

namespace ORT一键报告.Models
{
    /// <summary>计划表与领退表配对的纯规则（计划表页签与自动上传共用）。</summary>
    public static class OrtPlanPairRules
    {
        public static string Clean(string value) => (value ?? string.Empty).Trim();

        public static string FirstLine(string text)
        {
            return (text ?? string.Empty).Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(item => item.Trim())
                .FirstOrDefault(item => item.Length > 0) ?? string.Empty;
        }

        public static List<string> Lines(string text)
        {
            return (text ?? string.Empty).Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(item => item.Trim())
                .Where(item => item.Length > 0)
                .ToList();
        }

        public static bool SameText(string left, string right)
        {
            return string.Equals(Clean(left), Clean(right), StringComparison.OrdinalIgnoreCase);
        }

        public static string DateKey(DateTime? date) => date.HasValue ? date.Value.ToString("yyyyMMdd") : string.Empty;

        /// <summary>
        /// 计划 → 领退候选。优先备注里包含回线 RT 工令或 WorkOrder；没有任何强匹配才退回
        /// 「机种相同且领用日期 = 计划开始日期」。返回全部候选，由调用方判断是否唯一。
        /// </summary>
        public static List<Requisition> RequisitionsForPlan(Plan plan, IEnumerable<Requisition> requisitions)
        {
            List<Requisition> all = (requisitions ?? Enumerable.Empty<Requisition>())
                .Where(r => r != null).ToList();
            if (plan == null)
            {
                return new List<Requisition>();
            }
            string remark = plan.Remark ?? string.Empty;
            List<Requisition> strong = all.Where(r =>
                    (!string.IsNullOrWhiteSpace(r.ReturnRtOrder) && remark.IndexOf(r.ReturnRtOrder, StringComparison.OrdinalIgnoreCase) >= 0)
                    || (!string.IsNullOrWhiteSpace(r.WorkOrder) && remark.IndexOf(r.WorkOrder, StringComparison.OrdinalIgnoreCase) >= 0))
                .ToList();
            if (strong.Count > 0)
            {
                return strong;
            }
            string model = Clean(plan.ModelName);
            string date = DateKey(plan.StartDate);
            return all.Where(r => SameText(r.ModelName, model) && DateKey(r.RequisitionDate) == date).ToList();
        }

        /// <summary>
        /// 领退 → 计划候选。强匹配规则与 <see cref="RequisitionsForPlan"/> 对称；
        /// 强匹配为空时退回「机种相同且计划开始日期 = 领用日期」。
        /// </summary>
        public static List<Plan> PlansForRequisition(Requisition requisition, IEnumerable<Plan> plans)
        {
            List<Plan> all = (plans ?? Enumerable.Empty<Plan>()).Where(p => p != null).ToList();
            if (requisition == null)
            {
                return new List<Plan>();
            }
            List<Plan> strong = all.Where(p =>
                    (!string.IsNullOrWhiteSpace(requisition.ReturnRtOrder)
                     && (p.Remark ?? string.Empty).IndexOf(requisition.ReturnRtOrder, StringComparison.OrdinalIgnoreCase) >= 0)
                    || (!string.IsNullOrWhiteSpace(requisition.WorkOrder)
                        && (p.Remark ?? string.Empty).IndexOf(requisition.WorkOrder, StringComparison.OrdinalIgnoreCase) >= 0))
                .ToList();
            if (strong.Count > 0)
            {
                return strong;
            }
            string model = Clean(requisition.ModelName);
            string date = DateKey(requisition.RequisitionDate);
            return all.Where(p => SameText(p.ModelName, model) && DateKey(p.StartDate) == date).ToList();
        }

        /// <summary>机种系列取机种名去掉首尾空白后的前 6 个字符（不区分大小写）；空机种返回空串。</summary>
        public const int ModelSeriesLength = 6;

        public static string ModelSeriesKey(string model)
        {
            string text = Clean(model);
            return text.Length <= ModelSeriesLength ? text : text.Substring(0, ModelSeriesLength);
        }

        public static bool SameModelSeries(string left, string right)
        {
            string a = ModelSeriesKey(left);
            string b = ModelSeriesKey(right);
            return a.Length > 0 && b.Length > 0 && string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
        }
    }

    /// <summary>eLab 查询结果与本地计划/领退记录的匹配规则。</summary>
    public static class OrtElabMatchRules
    {
        public static bool IsUploaded(OrtReportRecord record)
        {
            return record != null
                   && !string.IsNullOrWhiteSpace(record.FileName)
                   && !string.IsNullOrWhiteSpace(record.FilePath);
        }

        /// <summary>工令取领退 WorkOrder（不取 ReturnRtOrder），条码认 BAR_CODE 或 INTERNAL_SR。</summary>
        public static List<OrtReportRecord> StrongMatches(IEnumerable<OrtReportRecord> rows, Requisition requisition)
        {
            List<OrtReportRecord> result = new();
            if (rows == null || requisition == null)
            {
                return result;
            }
            List<string> workOrders = OrtPlanPairRules.Lines(requisition.WorkOrder);
            string sn = OrtPlanPairRules.FirstLine(requisition.SN);
            if (workOrders.Count == 0 || string.IsNullOrWhiteSpace(sn))
            {
                return result;
            }
            foreach (OrtReportRecord row in rows)
            {
                if (row == null)
                {
                    continue;
                }
                bool moMatch = workOrders.Any(mo => OrtPlanPairRules.SameText(mo, row.MoNo));
                bool snMatch = OrtPlanPairRules.SameText(sn, row.BarCode)
                               || OrtPlanPairRules.SameText(sn, row.InternalSr);
                if (moMatch && snMatch)
                {
                    result.Add(row);
                }
            }
            return result;
        }

        /// <summary>
        /// 第二步上传的匹配：机种相同，且 eLab 记录的开始日期不晚于报告开始日期、也不早于报告开始日期超过
        /// toleranceDays 天（默认 0 = 严格同一天）。也就是允许「计划/eLab 开始日比报告开始日早一点点」，
        /// 但不允许 eLab 记录开始日比报告开始日还晚（报告早于计划的情况不会在这里被接受）。
        /// </summary>
        public static List<OrtReportRecord> UploadMatches(IEnumerable<OrtReportRecord> rows, string model, string startDate,
            int toleranceDays = 0)
        {
            string date = OrtRecordRules.NormalizeDateText(startDate);
            if (rows == null || string.IsNullOrWhiteSpace(model) || string.IsNullOrEmpty(date))
            {
                return new List<OrtReportRecord>();
            }
            DateTime? reportDate = OrtRecordRules.NormalizeDate(date);
            if (!reportDate.HasValue)
            {
                return new List<OrtReportRecord>();
            }
            int grace = OrtStartDateRules.NormalizeGraceDays(toleranceDays);
            var result = new List<OrtReportRecord>();
            foreach (OrtReportRecord row in rows)
            {
                if (row == null || !OrtPlanPairRules.SameText(row.PartNo, model))
                {
                    continue;
                }
                DateTime? rowDate = OrtRecordRules.NormalizeDate(row.StartDate);
                if (!rowDate.HasValue)
                {
                    continue;
                }
                int delta = (reportDate.Value.Date - rowDate.Value.Date).Days;
                if (delta >= 0 && delta <= grace)
                {
                    result.Add(row);
                }
            }
            return result;
        }

        /// <summary>
        /// 计划表报告状态的判定：先用工令+条码，唯一命中才采用；否则退回机种+开始日期，
        /// 也只在唯一命中时采用。只要有匹配记录且 FILE_NAME / FILE_PATH 都有值才算「已上传」。
        /// </summary>
        public static OrtElabStatusResult EvaluatePlanStatus(Plan plan, Requisition requisition,
            IEnumerable<OrtReportRecord> rows, int toleranceDays = 0)
        {
            var result = new OrtElabStatusResult { Status = ReportStatusKind.InProgress };
            if (plan == null)
            {
                result.Note = "没有计划记录";
                return result;
            }
            List<OrtReportRecord> modelRows = (rows ?? Enumerable.Empty<OrtReportRecord>())
                .Where(r => r != null && OrtPlanPairRules.SameText(r.PartNo, plan.ModelName))
                .ToList();
            List<OrtReportRecord> strong = OrtElabMatchRules.StrongMatches(modelRows, requisition);
            string basis;
            List<OrtReportRecord> chosen;
            if (strong.Count == 1)
            {
                basis = "工令+条码";
                chosen = strong;
            }
            else
            {
                string date = OrtPlanPairRules.DateKey(plan.StartDate);
                DateTime? planDate = OrtRecordRules.NormalizeDate(date);
                int grace = OrtStartDateRules.NormalizeGraceDays(toleranceDays);
                List<OrtReportRecord> weak = new List<OrtReportRecord>();
                if (planDate.HasValue)
                {
                    // eLab 记录的开始日期可以在计划开始日当天 ~ 之后 grace 天内（报告开始日比计划晚一点），
                    // 但早于计划开始日期的不接受。
                    weak = modelRows.Where(r =>
                    {
                        DateTime? recordDate = OrtRecordRules.NormalizeDate(r.StartDate);
                        if (!recordDate.HasValue)
                        {
                            return false;
                        }
                        int delta = (recordDate.Value.Date - planDate.Value.Date).Days;
                        return delta >= 0 && delta <= grace;
                    }).ToList();
                }
                if (weak.Count == 1)
                {
                    basis = "机种+开始日期";
                    chosen = weak;
                }
                else if (weak.Count > 1)
                {
                    result.Note = $"eLab 同机种同开始日期查到 {weak.Count} 条记录，无法唯一匹配";
                    return result;
                }
                else
                {
                    // 再兜底：eLab 报告名/路径里明确写了当前计划的工作编号（例如 ..._RT260142），
                    // 即使日期或领退配对略有差异，这条记录也属于该计划；唯一命中才采用。
                    List<OrtReportRecord> byJob = modelRows
                        .Where(r => ReportMentionsJob(r, plan.JobNo))
                        .ToList();
                    if (byJob.Count == 1)
                    {
                        basis = "报告文件名工令";
                        chosen = byJob;
                    }
                    else if (byJob.Count > 1)
                    {
                        result.Note = $"eLab 报告文件名含工令 {OrtPlanPairRules.Clean(plan.JobNo)} 查到 {byJob.Count} 条记录，无法唯一匹配";
                        return result;
                    }
                    else
                    {
                        result.Note = strong.Count > 1
                            ? $"eLab 工令+条码命中 {strong.Count} 条且机种+开始日期没有唯一记录"
                            : "eLab 未查到匹配记录";
                        return result;
                    }
                }
            }

            OrtReportRecord record = chosen[0];
            result.Record = record;
            result.Basis = basis;
            if (!IsUploaded(record))
            {
                result.Note = $"eLab 已登记（{basis}，ROWID {record.RowId}），但报告未上传";
                return result;
            }
            result.Status = ReportStatusKind.Complete;
            result.Note = $"eLab 已上传（{basis}）：{record.FileName}"
                          + (string.IsNullOrWhiteSpace(record.FileVer) ? "" : " / " + record.FileVer)
                          + $" / ROWID {record.RowId}";
            if (result.Note.Length > 460)
            {
                result.Note = result.Note.Substring(0, 459) + "…";
            }
            return result;
        }

        /// <summary>
        /// eLab 记录的报告文件名/路径是否明确提到这个计划工令（RT/QRT…），要求前后不是字母数字，
        /// 避免 RT260142 误配到 RT2601420 之类更长的编号。
        /// </summary>
        public static bool ReportMentionsJob(OrtReportRecord row, string jobNo)
        {
            string job = OrtPlanPairRules.Clean(jobNo);
            if (row == null || job.Length == 0)
            {
                return false;
            }
            foreach (string text in new[] { row.FileName, row.FilePath })
            {
                if (string.IsNullOrEmpty(text))
                {
                    continue;
                }
                int index = 0;
                while ((index = text.IndexOf(job, index, StringComparison.OrdinalIgnoreCase)) >= 0)
                {
                    bool leftOk = index == 0 || !char.IsLetterOrDigit(text[index - 1]);
                    int end = index + job.Length;
                    bool rightOk = end >= text.Length || !char.IsLetterOrDigit(text[end]);
                    if (leftOk && rightOk)
                    {
                        return true;
                    }
                    index += job.Length;
                }
            }
            return false;
        }
    }

    public sealed class OrtElabStatusResult
    {
        public string Status { get; set; } = ReportStatusKind.InProgress;
        public string Note { get; set; } = string.Empty;
        public string Basis { get; set; } = string.Empty;
        public OrtReportRecord Record { get; set; }
        public bool Uploaded => Status == ReportStatusKind.Complete;
    }

    /// <summary>自动上传窗口「第一步」的预览/执行行。</summary>
    public sealed class OrtAutoPlanRow
    {
        public long PlanId { get; set; }
        public long RequisitionId { get; set; }
        public string JobNo { get; set; } = string.Empty;
        public string PlanModel { get; set; } = string.Empty;
        public string RequisitionNo { get; set; } = string.Empty;
        public string WorkOrder { get; set; } = string.Empty;
        public string Barcode { get; set; } = string.Empty;
        public string Model { get; set; } = string.Empty;
        public string TestProject { get; set; } = string.Empty;
        public string SampleSize { get; set; } = string.Empty;
        public string Stage { get; set; } = string.Empty;
        public string StartDate { get; set; } = string.Empty;
        public string TestUser { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
        public string ElabRowId { get; set; } = string.Empty;
        public string ElabMoNo { get; set; } = string.Empty;
        public string ElabBarCode { get; set; } = string.Empty;
        public string ElabFileName { get; set; } = string.Empty;
        public string ElabFilePath { get; set; } = string.Empty;
        public bool CanInsert { get; set; }

        public string DisplayAction => Status + (string.IsNullOrWhiteSpace(Message) ? "" : "：" + Message);
    }

    /// <summary>自动上传窗口「第二步」的报告行。</summary>
    public sealed class OrtAutoReportRow
    {
        public OrtReportRow Source { get; set; }
        public string Model { get; set; } = string.Empty;
        public string Sn { get; set; } = string.Empty;
        public string StartDate { get; set; } = string.Empty;
        public string EndDate { get; set; } = string.Empty;
        public string ReportName { get; set; } = string.Empty;
        public string Zip { get; set; } = string.Empty;
        public string FileVer { get; set; } = string.Empty;
        public string Result { get; set; } = string.Empty;
        public string MatchedRowId { get; set; } = string.Empty;
        public string MatchedMoNo { get; set; } = string.Empty;
        public string MatchedBarCode { get; set; } = string.Empty;
        public string MatchedFileName { get; set; } = string.Empty;
        public string MatchedFileVer { get; set; } = string.Empty;
        public string MatchedFilePath { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
        public bool CanUpload { get; set; }
        public string DisplayAction => Status + (string.IsNullOrWhiteSpace(Message) ? "" : "：" + Message);
    }
}
