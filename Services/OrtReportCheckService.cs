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
