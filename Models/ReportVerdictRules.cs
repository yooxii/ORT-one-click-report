namespace ORT一键报告.Models
{
    /// <summary>
    /// 报告两层校验（<see cref="OrtReportCheckResult"/>）的结论与测试结果的纯规则。
    /// 注意：计划表的「报告状态」现在改由 eLab 查询结果判断（见 OrtElabMatchRules），
    /// 这里的 ReportStatusOf 仅保留给旧逻辑/单测兼容，不再用于写入计划表。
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
                if (result.ManualPass)
                {
                    return $"人工判定通过：已放行 {result.WaivedIssues.Count} 条自动检查问题";
                }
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

        /// <summary>
        /// 从 TestStatus 各行的 FAIL 数量推整体测试结果：任何一行 FAIL &gt; 0 → FAIL，
        /// 全部可解析且都是 0 → PASS；没有 FAIL 数据或存在无法解析的值 → 空（不猜）。
        /// </summary>
        public static string TestResultOf(System.Collections.Generic.IEnumerable<OrtReportTestItem> items)
        {
            if (items == null)
            {
                return string.Empty;
            }
            bool sawValue = false;
            foreach (OrtReportTestItem item in items)
            {
                if (item == null)
                {
                    continue;
                }
                string text = (item.FailText ?? string.Empty).Trim();
                if (text.Length == 0)
                {
                    return string.Empty;
                }
                if (!double.TryParse(text, System.Globalization.NumberStyles.Float
                        | System.Globalization.NumberStyles.AllowThousands,
                        System.Globalization.CultureInfo.InvariantCulture, out double fail)
                    || double.IsNaN(fail) || double.IsInfinity(fail) || fail < 0)
                {
                    return string.Empty;
                }
                sawValue = true;
                if (fail > 0)
                {
                    return "FAIL";
                }
            }
            return sawValue ? "PASS" : string.Empty;
        }
    }
}
