using System.Collections.Generic;
using System.Linq;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 右键「检查完成情况」的一条结果：计划行对应的报告文件夹、检查结论和打包结果。
    /// 检查通过时 zip 会落到打包输出目录，供随后的上传使用；本身不写数据库、不改报告状态。
    /// </summary>
    public sealed class OrtReportCompletionItem
    {
        /// <summary>对应的计划行 Id（自动上传时按它回查计划/领退）</summary>
        public long PlanId { get; set; }

        public string JobNo { get; set; } = string.Empty;

        public string Model { get; set; } = string.Empty;

        public string TestProject { get; set; } = string.Empty;

        public string ReportFolder { get; set; } = string.Empty;

        public bool FolderExists { get; set; }

        public OrtReportCheckResult Result { get; set; } = new OrtReportCheckResult();

        public string Verdict => !FolderExists
            ? "未找到文件夹"
            : (Result?.ManualPass == true ? "人工通过" : (Result?.Ok == true ? "通过" : "未通过"));

        public string ReportName => Result?.Name ?? string.Empty;

        public string StartDate => OrtRecordRules.NormalizeDateText(Result?.StartDate ?? string.Empty);

        public string EndDate => OrtRecordRules.NormalizeDateText(Result?.EndDate ?? string.Empty);

        public string TestResult => string.IsNullOrWhiteSpace(Result?.TestResult)
            ? string.Empty
            : Result.TestResult.Trim().ToUpperInvariant();

        public string PackagePath => Result?.Zip ?? string.Empty;

        /// <summary>打开「检查完成情况」时查 eLab：这条计划是否已经有压缩包（报告已上传）</summary>
        public bool ElabPackageExists { get; set; }

        public string ElabPackageName { get; set; } = string.Empty;

        public string ElabPackageVersion { get; set; } = string.Empty;

        /// <summary>这份检查结果的保存/检查时间（数据库持久化记录）</summary>
        public System.DateTime? CheckedAt { get; set; }

        /// <summary>这次显示的是上次保存到数据库的结果（打开窗口时没有重新检查）</summary>
        public bool FromCache { get; set; }

        /// <summary>保存检查结果的操作人</summary>
        public string CheckedBy { get; set; } = string.Empty;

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
                    string packed = string.IsNullOrWhiteSpace(Result.Zip)
                        ? "未生成 zip"
                        : "已打包：" + Result.Zip;
                    string headline = Result.ManualPass ? "人工判定通过" : "检查通过";
                    string manualText = Result.ManualPass && !string.IsNullOrWhiteSpace(Result.ManualPassNote)
                        ? $"｜{Result.ManualPassNote}" : "";
                    string baseText = $"{headline}（{Result.Items.Count} 项）{manualText}｜{packed}";
                    return Result.Warnings.Count > 0
                        ? baseText + $"；{Result.Warnings.Count} 条提示"
                        : baseText;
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

    /// <summary>「检查完成情况」窗口异步加载的最终结果（窗口打开后才执行检查）。</summary>
    public sealed class OrtReportCompletionLoadResult
    {
        public List<OrtReportCompletionItem> Items { get; set; } = new List<OrtReportCompletionItem>();

        /// <summary>加载过程中是否把检查未通过的计划报告状态改成了「进行中」/Ongoing。</summary>
        public bool ReportStatusChanged { get; set; }
    }
}
