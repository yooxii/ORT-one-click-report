namespace ORT一键报告.Models
{
    /// <summary>
    /// 报告两层校验（<see cref="OrtReportCheckResult"/>）的结论怎么落到计划表上：
    /// - 通过 → 报告状态「已完成」、完成狀況「Close」；
    /// - 不通过 → 报告状态「进行中」、完成狀況「Ongoing」。
    /// 抽成一个纯规则类，方便单测覆盖「判定 → 两个状态列」的映射，不用真去读 Excel。
    /// </summary>
    public static class ReportVerdictRules
    {
        /// <summary>判定通过时写进「完成狀況」的取值（与计划表状况下拉一致）</summary>
        public const string PlanStatusClosed = "Close";

        /// <summary>判定不通过时写进「完成狀況」的取值</summary>
        public const string PlanStatusOngoing = "Ongoing";

        /// <summary>判定结论 → 计划表的「完成狀況」取值</summary>
        public static string PlanStatusOf(bool ok) => ok ? PlanStatusClosed : PlanStatusOngoing;

        /// <summary>判定结论 → 计划表的「报告状态」取值</summary>
        public static string ReportStatusOf(bool ok) => ok ? ReportStatusKind.Complete : ReportStatusKind.InProgress;

        /// <summary>
        /// 判定结论 → 存进「报告状态」提示里的一段文字：
        /// 通过时是一句话结论（几个测试项目、报告是否齐全），不通过时把两层校验的原因拼起来（超长截断）。
        /// </summary>
        /// <param name="result">单个报告文件夹的两层校验结果</param>
        public static string NoteFor(OrtReportCheckResult result)
        {
            if (result == null)
            {
                return string.Empty;
            }

            if (result.Ok)
            {
                return $"两层校验通过：{result.Items.Count} 个测试项目，Report 齐全且 F6 不早于 Waterfall";
            }

            const int maxLength = 460;
            string text = string.Join("；", result.Issues);
            if (text.Length > maxLength)
            {
                text = text.Substring(0, maxLength) + "…";
            }
            return string.IsNullOrWhiteSpace(text) ? "两层校验未通过" : text;
        }
    }
}
