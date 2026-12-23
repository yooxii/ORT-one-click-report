using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 计划表右键「指定目录作为报告文件夹」的校验与解析：
    /// 1) 选的可以是报告根文件夹（下面有 Report 子目录 + 顶层概览 Excel），也可以直接选它的 Report 子目录；
    /// 2) 顶层必须有且只有一份含全部报告概览数据（TestStatus + Waterfall）的 Excel；
    /// 3) 报告概览文件/文件夹名的机种必须与当前计划记录一致；
    /// 4) 文件夹名或概览文件名里带 RT/QRT 工令时必须包含当前记录的工令（防止同机种不同工令选错目录）。
    /// </summary>
    public static class ReportFolderBinding
    {
        /// <summary>
        /// 校验所选目录是否属于指定计划记录并返回要保存的 ReportLink；不通过时返回 null 并给出原因。
        /// </summary>
        public static ReportLink Resolve(string selectedDir, Plan plan, out string error)
        {
            error = null;
            if (plan == null || string.IsNullOrWhiteSpace(plan.JobNo))
            {
                error = "请先选择一条有工作编号的计划记录。";
                return null;
            }
            if (string.IsNullOrWhiteSpace(selectedDir) || !Directory.Exists(selectedDir))
            {
                error = "所选目录不存在或无法访问：" + (selectedDir ?? "");
                return null;
            }
            string full;
            try
            {
                full = Path.GetFullPath(selectedDir.Trim())
                    .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                if (full.Length == 0)
                {
                    full = selectedDir.Trim();
                }
            }
            catch (Exception ex)
            {
                error = "无法识别所选目录：" + ex.Message;
                return null;
            }

            string folder;
            string reportDir;
            if (string.Equals(Path.GetFileName(full), "Report", StringComparison.OrdinalIgnoreCase))
            {
                reportDir = full;
                folder = Path.GetDirectoryName(full);
                if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
                {
                    error = "所选 Report 目录的上一级不存在，无法确认报告文件夹。";
                    return null;
                }
            }
            else
            {
                folder = full;
                try
                {
                    reportDir = Directory.GetDirectories(folder)
                        .FirstOrDefault(d => string.Equals(Path.GetFileName(d), "Report", StringComparison.OrdinalIgnoreCase));
                }
                catch (Exception ex)
                {
                    error = "读取所选目录失败：" + ex.Message;
                    return null;
                }
                if (reportDir == null)
                {
                    error = "所选目录下没有 Report 子文件夹，不是有效的报告文件夹：\n" + folder;
                    return null;
                }
            }

            List<string> overviews;
            try
            {
                overviews = OrtReportExcelService.FindOverviewWorkbooks(folder);
            }
            catch (Exception ex)
            {
                error = "读取顶层报告文档失败：" + ex.Message;
                return null;
            }
            if (overviews.Count == 0)
            {
                error = "所选目录顶层没有找到含全部报告概览数据的 Excel（需要同时含有 TestStatus 与 Waterfall 概览表）。\n"
                        + "请选择报告文件夹（下面有 Report 子目录和顶层概览 Excel），或直接选它的 Report 子目录。\n" + folder;
                return null;
            }
            if (overviews.Count > 1)
            {
                error = "所选目录顶层有多个报告概览文档，无法确定要使用哪一份：\n  "
                        + string.Join("\n  ", overviews.Select(Path.GetFileName))
                        + "\n请只保留一份顶层报告概览文档后再指定。";
                return null;
            }
            string overview = overviews[0];
            string folderName = Path.GetFileName(folder) ?? "";
            string overviewName = Path.GetFileName(overview) ?? "";

            // 机种校验：概览文件名的机种前缀优先；文件名认不出机种时退回看文件夹名是否写着该机种
            string planModel = (plan.ModelName ?? "").Trim();
            if (planModel.Length > 0)
            {
                string fileModel = (OrtReportExcelService.ModelOf(overview) ?? "").Trim();
                bool modelOk = fileModel.Length > 0
                    ? string.Equals(fileModel, planModel, StringComparison.OrdinalIgnoreCase)
                    : folderName.IndexOf(planModel, StringComparison.OrdinalIgnoreCase) >= 0;
                if (!modelOk)
                {
                    error = $"所选报告不是这条记录的：概览文档的机种是「{(fileModel.Length > 0 ? fileModel : "认不出")}」，"
                            + $"当前记录 {plan.JobNo} 的机种是「{planModel}」。\n{overview}";
                    return null;
                }
            }

            // 工令校验：文件夹名/概览文件名里出现 RT/QRT 工令时，必须包含当前记录的工令
            string jobNo = plan.JobNo.Trim();
            string names = folderName + " " + overviewName;
            if (names.IndexOf(jobNo, StringComparison.OrdinalIgnoreCase) < 0)
            {
                string[] otherJobs = Regex.Matches(names, @"Q?RT\d{6,}", RegexOptions.IgnoreCase)
                    .Cast<Match>().Select(m => m.Value).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
                if (otherJobs.Length > 0)
                {
                    error = $"所选目录/报告概览文件名里的工令是「{string.Join("、", otherJobs)}」，与当前记录的工令「{jobNo}」不一致。\n{overview}";
                    return null;
                }
            }

            return new ReportLink
            {
                JobNo = jobNo,
                ReportDir = reportDir,
                OverviewFile = overview,
                UpdatedAt = DateTime.Now,
                IsManual = true,
            };
        }

        /// <summary>
        /// 扫描结果与手动指定的报告文件夹合并：手动指定的工令优先保留，扫描到的同工令自动结果被替换，
        /// 其余工令仍用扫描结果。扫描后写回 report_links 时用它，保证手动指定不会被下一次扫描冲掉。
        /// </summary>
        public static List<ReportLink> PreferManualLinks(IEnumerable<ReportLink> autoFound, IEnumerable<ReportLink> manual)
        {
            List<ReportLink> manualList = (manual ?? Enumerable.Empty<ReportLink>())
                .Where(m => m != null && !string.IsNullOrWhiteSpace(m.JobNo))
                .GroupBy(m => m.JobNo.Trim(), StringComparer.OrdinalIgnoreCase)
                .Select(g => g.First())
                .ToList();
            HashSet<string> manualJobs = new(manualList.Select(m => m.JobNo.Trim()), StringComparer.OrdinalIgnoreCase);
            List<ReportLink> result = (autoFound ?? Enumerable.Empty<ReportLink>())
                .Where(f => f != null && !string.IsNullOrWhiteSpace(f.JobNo) && !manualJobs.Contains(f.JobNo.Trim()))
                .ToList();
            result.AddRange(manualList);
            return result;
        }
    }
}
