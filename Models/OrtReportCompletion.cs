using System.Collections.Generic;
using System.Linq;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 右键「检查完成情况」的一条结果：计划行对应的报告文件夹和检查结论。
    /// 只做只读检查，不打包、不写库、不改报告状态。
    /// </summary>
    public sealed class OrtReportCompletionItem
    {
        public string JobNo { get; set; } = string.Empty;

        public string Model { get; set; } = string.Empty;

        public string TestProject { get; set; } = string.Empty;

        public string ReportFolder { get; set; } = string.Empty;

        public bool FolderExists { get; set; }

        public OrtReportCheckResult Result { get; set; } = new OrtReportCheckResult();

        public string Verdict => !FolderExists ? "未找到文件夹" : (Result?.Ok == true ? "通过" : "未通过");

        public string ReportName => Result?.Name ?? string.Empty;

        public string StartDate => OrtRecordRules.NormalizeDateText(Result?.StartDate ?? string.Empty);

        public string EndDate => OrtRecordRules.NormalizeDateText(Result?.EndDate ?? string.Empty);

        public string TestResult => string.IsNullOrWhiteSpace(Result?.TestResult)
            ? string.Empty
            : Result.TestResult.Trim().ToUpperInvariant();

        public string Message
        {
            get
            {
                if (!FolderExists)
                {
                    return "未找到报告文件夹，请先更新报告索引";
                }
                if (Result == null)
                {
                    return "没有检查结果";
                }
                if (Result.Ok)
                {
                    return Result.Warnings.Count > 0
                        ? $"检查通过（{Result.Items.Count} 项，{Result.Warnings.Count} 条提示）"
                        : $"检查通过（{Result.Items.Count} 项）";
                }
                List<string> issues = Result.Issues ?? new List<string>();
                if (issues.Count == 0)
                {
                    return "检查未通过";
                }
                string first = issues[0] ?? string.Empty;
                return issues.Count > 1 ? $"{first}（另有 {issues.Count - 1} 条）" : first;
            }
        }
    }
}
