using System;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 报告开始日期（Waterfall 第一天）与计划开始日期的关系：
    /// 可以比计划开始日晚一点（允许范围内），但**绝不能早于**计划开始日期。
    /// 允许晚的天数保存在 SapSettings.OrtPlanStartToleranceDays（预设 3 天，可在 ORT 上传预设里调整）。
    /// </summary>
    public static class OrtStartDateRules
    {
        public const int DefaultGraceDays = 3;

        public static int NormalizeGraceDays(int days)
        {
            if (days < 0) return 0;
            return days > 3650 ? 3650 : days;
        }

        /// <summary>
        /// reportStart 只有在 [planStart, planStart + graceDays] 之间才允许；早于 planStart 一律不允许。
        /// 允许时 reason 为提醒文字（晚 1..N 天时说明晚几天，正好同一天为空串）。
        /// </summary>
        public static bool IsReportStartAllowed(string planStart, string reportStart, int graceDays, out string reason)
        {
            reason = "";
            int grace = NormalizeGraceDays(graceDays);
            DateTime? plan = OrtRecordRules.NormalizeDate(planStart);
            DateTime? report = OrtRecordRules.NormalizeDate(reportStart);
            if (!plan.HasValue)
            {
                reason = "计划开始日期为空或无法识别";
                return false;
            }
            if (!report.HasValue)
            {
                reason = "报告开始日期为空或无法识别";
                return false;
            }
            int delta = (report.Value.Date - plan.Value.Date).Days;
            if (delta < 0)
            {
                reason = $"报告开始日 {report.Value:yyyyMMdd} 早于计划开始日 {plan.Value:yyyyMMdd}（不允许早于计划开始日期）";
                return false;
            }
            if (delta > grace)
            {
                reason = $"报告开始日 {report.Value:yyyyMMdd} 比计划开始日 {plan.Value:yyyyMMdd} 晚 {delta} 天，超过允许的 {grace} 天";
                return false;
            }
            if (delta > 0)
            {
                reason = $"报告开始日比计划开始日晚 {delta} 天（允许范围内）";
            }
            return true;
        }
    }
}
