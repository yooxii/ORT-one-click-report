using System.Collections.Generic;
using System.Linq;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 「检查完成情况」打开时判断计划在 eLab(SIM621) 是否已有压缩包（报告已上传：FILE_NAME / FILE_PATH 都有值）。
    /// 匹配规则沿用 eLab 报告状态：先用工令+条码，唯一命中才采用；否则用机种+开始日期唯一命中。
    /// 返回 plan.Id → eLab 现有记录，供窗口把按钮显示成「覆盖上传」。
    /// </summary>
    public static class OrtReportCompletionElabRules
    {
        public static Dictionary<long, OrtReportRecord> UploadedRecords(IEnumerable<Plan> plans,
            IEnumerable<Requisition> requisitions, IEnumerable<OrtReportRecord> elabRows, int startToleranceDays = 0)
        {
            Dictionary<long, OrtReportRecord> result = new();
            List<Requisition> allReqs = (requisitions ?? Enumerable.Empty<Requisition>()).Where(r => r != null).ToList();
            List<Plan> planList = (plans ?? Enumerable.Empty<Plan>()).Where(p => p != null).ToList();
            List<OrtReportRecord> allRows = (elabRows ?? Enumerable.Empty<OrtReportRecord>()).Where(r => r != null).ToList();
            Dictionary<long, OrtPlanPairingResult> pairings = OrtPlanPairing.ResolveAll(planList, allReqs);
            foreach (Plan plan in planList)
            {
                if (plan == null || plan.Id <= 0)
                {
                    continue;
                }
                OrtPlanPairingResult pairing = pairings.TryGetValue(plan.Id, out OrtPlanPairingResult cached)
                    ? cached
                    : OrtPlanPairing.Resolve(plan, planList, allReqs);
                Requisition req = pairing.IsResolved ? pairing.Requisition : null;
                List<OrtReportRecord> modelRows = allRows
                    .Where(r => OrtPlanPairRules.SameText(r.PartNo, plan.ModelName)).ToList();
                OrtElabStatusResult verdict = OrtElabMatchRules.EvaluatePlanStatus(plan, req, modelRows, startToleranceDays);
                if (verdict.Uploaded && verdict.Record != null)
                {
                    result[plan.Id] = verdict.Record;
                }
            }
            return result;
        }
    }
}
