using NLog;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.IO;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 单份报告文件夹的检查 + 打包，从报告检查窗口的 CheckOne（全新检查分支）抽出来，
    /// 让右键静默上传和批量窗口共用同一套规则。
    /// </summary>
    public static class OrtReportCheckService
    {
        private static readonly Logger Log = LogManager.GetCurrentClassLogger();

        /// <summary>
        /// 只检查、不打包：给右键「检查完成情况」用。规则和报告检查窗口一致（两层检查都开），
        /// 但不写 zip、不碰已完成清单。
        /// </summary>
        public static OrtReportCheckResult CheckOnly(string folder, OrtReportCheckOptions options = null,
            Action<string> log = null)
        {
            options ??= new OrtReportCheckOptions();
            options.CheckLayer1 = true;
            options.CheckLayer2 = true;
            options.DoZip = false;
            options.SkipDone = false;
            options.ResumeManifest = false;

            OrtReportCheckResult result = OrtReportExcelService.Analyze(folder, options);
            foreach (string warning in result.Warnings)
            {
                log?.Invoke("  ! " + warning);
            }
            result.TestResult = ReportVerdictRules.TestResultOf(result.Items);
            return result;
        }

        /// <summary>
        /// report_links.ReportDir 保存的是报告根目录下的 Report 子目录，检查/打包需要它的上一级
        /// （主表 * ORT Test Report*.xlsx 在上一级）。如果历史数据直接存了根目录则保持原样。
        /// </summary>
        public static string ResolveReportFolder(ReportLink link)
        {
            if (link == null || string.IsNullOrWhiteSpace(link.ReportDir))
            {
                return string.Empty;
            }
            string folder = link.ReportDir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            if (string.Equals(Path.GetFileName(folder), "Report", StringComparison.OrdinalIgnoreCase))
            {
                folder = Path.GetDirectoryName(folder) ?? folder;
            }
            return folder;
        }

        /// <summary>右键单条检查：找到该计划的报告文件夹并跑一次只读检查。</summary>
        public static OrtReportCompletionItem CheckCompletion(Plan plan, ReportLink link)
        {
            var item = new OrtReportCompletionItem
            {
                JobNo = plan?.JobNo ?? string.Empty,
                Model = plan?.ModelName ?? string.Empty,
                TestProject = plan?.TestItem ?? string.Empty,
                ReportFolder = ResolveReportFolder(link)
            };
            if (string.IsNullOrWhiteSpace(item.ReportFolder) || !Directory.Exists(item.ReportFolder))
            {
                item.FolderExists = false;
                item.Result = new OrtReportCheckResult { Folder = item.ReportFolder ?? string.Empty };
                item.Result.Issues.Add("未找到报告文件夹，请先更新报告索引");
                return item;
            }

            item.FolderExists = true;
            try
            {
                item.Result = CheckOnly(item.ReportFolder, new OrtReportCheckOptions());
            }
            catch (Exception ex)
            {
                Log.Warn(ex, "单条报告完成情况检查失败：{0}", item.ReportFolder);
                item.Result = new OrtReportCheckResult
                {
                    Folder = item.ReportFolder,
                    Name = Path.GetFileName(item.ReportFolder),
                    Ok = false
                };
                item.Result.Issues.Add("检查失败：" + ex.Message);
            }
            return item;
        }

        public static OrtReportCheckResult CheckAndPack(string folder, OrtReportCheckOptions options,
            Action<string> log = null)
        {
            options ??= new OrtReportCheckOptions();
            options.CheckLayer1 = true;
            options.CheckLayer2 = true;
            options.DoZip = true;
            options.SkipDone = false;
            options.ResumeManifest = false;

            OrtReportCheckResult result = OrtReportExcelService.Analyze(folder, options);
            foreach (string warning in result.Warnings)
            {
                log?.Invoke("  ! " + warning);
            }
            if (!result.Ok)
            {
                return result;
            }

            try
            {
                string target = OrtReportPackageService.ZipTarget(folder, options.OutDir, options.ZipKeepRoot);
                List<string> skipped = OrtReportPackageService.ZipFolder(folder, target,
                    flat: !options.ZipKeepRoot, overwrite: true);
                result.Zip = target;
                if (skipped.Count > 0)
                {
                    log?.Invoke($"  跳过 {skipped.Count} 个压缩包内文件");
                }
            }
            catch (Exception ex)
            {
                result.Ok = false;
                result.Issues.Add("打包失败：" + ex.Message);
                Log.Warn(ex, "单份报告打包失败：{0}", folder);
            }
            result.TestResult = ReportVerdictRules.TestResultOf(result.Items);
            return result;
        }
    }
}
