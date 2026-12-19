using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;

namespace ORT一键报告.Services
{
    /// <summary>
    /// ORT 报告上传（对应老程式 C_SIM529 的 Test Report 窗口）：
    /// 查询 SIM621 的测试记录 → 选压缩包 → 复制到共享目录 → 写回 报告名/版本/路径/上传人/完成日期/测试结果
    /// → 呈核（调存储过程 SEND_ORT_SIM621）。
    ///
    /// 只做「上传这一件事」，不负责界面；界面里所有确认（覆盖、签核失败原话）由调用方展示。
    /// </summary>
    public sealed class OrtUploadService
    {
        /// <summary>旧程式 C_SIM529 实际写死的报告共享，不能从设置改。</summary>
        public const string ReportShareRoot = @"\\bnt56\e-lab$\";

        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _sap;

        public OrtUploadService(SapService sim44)
        {
            _sap = sim44;
        }

        /// <summary>确保已登录（先试本机凭据，不行弹登录框）</summary>
        public bool EnsureLogin(Window owner)
        {
            if (_sap.IsLoggedIn)
            {
                return true;
            }
            if (_sap.TryAutoLogin(out _))
            {
                return true;
            }
            Window dialog = new Plans.Views.WindowSapLogin(_sap);
            if (owner != null && owner.IsVisible)
            {
                dialog.Owner = owner;
            }
            return dialog.ShowDialog() == true;
        }

        /// <summary>按条件查测试记录（ORT_NO 就是栈板号）</summary>
        public List<OrtReportRecord> Query(string partNo, string testProject, string palletNo, string testUser,
            DateTime? from, DateTime? to)
        {
            return _sap.QueryOrtRecords(partNo ?? "", testProject ?? "", palletNo ?? "", testUser ?? "",
                from?.ToString("yyyyMMdd") ?? "", to?.ToString("yyyyMMdd") ?? "", 500);
        }

        /// <summary>建议的报告名：压缩包文件名（去掉 .zip），没有就沿用记录里已有的报告名</summary>
        public static string SuggestFileName(OrtReportRecord record, string zipPath)
        {
            if (!string.IsNullOrWhiteSpace(zipPath))
            {
                string name = Path.GetFileNameWithoutExtension(zipPath.Trim());
                if (!string.IsNullOrWhiteSpace(name))
                {
                    return name;
                }
            }
            return record?.FileName ?? "";
        }

        /// <summary>建议的报告版本：已上传过就递增（A01 → A02），否则 A01</summary>
        public static string SuggestVersion(OrtReportRecord record)
        {
            return OrtRecordRules.NextFileVersion(record?.FileVer);
        }

        /// <summary>落地路径 = 共享根目录 + 报告名.zip（报告名里已经带 .zip 就不重复加）</summary>
        public static string TargetPath(string shareRoot, string fileName)
        {
            string root = (shareRoot ?? "").Trim();
            string name = (fileName ?? "").Trim();
            if (name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
            {
                name = name.Substring(0, name.Length - 4);
            }
            if (root.Length == 0 || name.Length == 0)
            {
                return "";
            }
            return Path.Combine(root, name + ".zip");
        }

        /// <summary>
        /// 上传一份报告：校验 → 复制压缩包到共享（先写 .part 再改名）→ 写回 SIM621 的报告列。
        /// 返回 (是否成功, 提示, 落地的共享路径, 是否因为目标已存在而需要确认覆盖)。
        /// </summary>
        public (bool ok, string message, string filePath, bool needOverwrite) Upload(
            OrtReportRecord record, string zipPath, string fileName, string fileVer, string result,
            string uploadUser, string endDate, bool overwrite)
        {
            if (record == null)
            {
                return (false, "请先查询并选中一条测试记录", "", false);
            }
            if (string.IsNullOrWhiteSpace(record.RowId))
            {
                return (false, "这条记录缺少 ROWID，请重新查询后再试", "", false);
            }
            if (string.IsNullOrWhiteSpace(zipPath) || !File.Exists(zipPath))
            {
                return (false, "请先选择要上传的报告压缩包（zip）", "", false);
            }
            if (string.IsNullOrWhiteSpace(fileName))
            {
                return (false, "试验报告名称未填写", "", false);
            }
            if (string.IsNullOrWhiteSpace(fileVer))
            {
                return (false, "报告版本未填写（一般 A01 起）", "", false);
            }
            if (string.IsNullOrWhiteSpace(result))
            {
                return (false, "测试结果未选择（PASS / FAIL）", "", false);
            }

            string zipFileName = Path.GetFileName(zipPath.Trim());
            if (string.IsNullOrWhiteSpace(zipFileName))
            {
                return (false, "压缩包路径没有文件名", "", false);
            }
            string target = Path.Combine(ReportShareRoot, zipFileName);
            string dbFilePath = zipFileName;
            bool created = false;

            try
            {
                if (!Directory.Exists(ReportShareRoot))
                {
                    return (false, "报告共享 " + ReportShareRoot + " 访问不可用", "", false);
                }

                bool samePlace = string.Equals(Path.GetFullPath(zipPath), Path.GetFullPath(target),
                    StringComparison.OrdinalIgnoreCase);
                if (!samePlace)
                {
                    if (File.Exists(target) && !overwrite)
                    {
                        return (false, "共享目录里已经有同名报告，确认要覆盖吗？", target, true);
                    }
                    string temp = target + ".part";
                    File.Copy(zipPath, temp, true);
                    if (File.Exists(target))
                    {
                        File.Delete(target);
                    }
                    File.Move(temp, target);
                    created = true;
                }

                string finalResult = result.Trim().ToUpperInvariant();
                int affected = _sap.UpdateOrtReport(record.RowId, fileName.Trim(), fileVer.Trim(), dbFilePath,
                    (uploadUser ?? "").Trim(), endDate ?? "", finalResult);
                if (affected <= 0)
                {
                    if (created && File.Exists(target))
                    {
                        try { File.Delete(target); } catch { }
                    }
                    return (false, "SAP和BAP 没有更新任何记录（ROWID 可能已变化，请重新查询）", "", false);
                }

                _logger.Info($"ORT 报告上传成功：ORT_NO={record.PalletNo} 报告={fileName} 版本={fileVer} "
                             + $"结果={finalResult} 路径={target}");
                return (true, "", dbFilePath, false);
            }
            catch (SapException ex)
            {
                if (created && File.Exists(target))
                {
                    try { File.Delete(target); } catch { }
                }
                _logger.Error($"ORT 报告上传失败（写库）：{ex.Message}");
                return (false, ex.Message, "", false);
            }
            catch (Exception ex)
            {
                if (created && File.Exists(target))
                {
                    try { File.Delete(target); } catch { }
                }
                _logger.Error(ex, "ORT 报告上传失败");
                return (false, ex.Message, "", false);
            }
        }

        /// <summary>呈核：调 SEND_ORT_SIM621（失败原话直接往上抛，比如「該單據已簽核!」）</summary>
        public (bool ok, string message) SignOff(OrtReportRecord record)
        {
            if (record == null)
            {
                return (false, "请先查询并选中一条测试记录");
            }
            if (!record.HasReport)
            {
                return (false, "这条记录还没有上传报告，先上传再呈核");
            }
            try
            {
                _sap.SignOffOrt(record.RowId, record.PartNo, record.Product);
                _logger.Info($"ORT 报告呈核成功：ORT_NO={record.PalletNo}");
                return (true, "");
            }
            catch (SapException ex)
            {
                _logger.Warn($"ORT 报告呈核失败：{ex.Message}");
                return (false, ex.Message);
            }
        }

        /// <summary>
        /// 上传成功后回写计划表「上傳系統」：按计划行上记的 ORT_NO（栈板号）匹配，
        /// 没有登记过 ORT_NO 的计划不动。
        /// </summary>
        public static int MarkPlanUploaded(DatabaseService db, string palletNo, DateTime when)
        {
            if (db == null || string.IsNullOrWhiteSpace(palletNo))
            {
                return 0;
            }
            string text = "已上傳 " + when.ToString("yyyyMMdd");
            List<Plan> plans = db.FreeSql.Select<Plan>().Where(p => p.OrtNo == palletNo).ToList();
            int updated = 0;
            foreach (Plan plan in plans)
            {
                if (string.Equals(plan.UploadELab, text, StringComparison.Ordinal))
                {
                    continue;
                }
                plan.UploadELab = text;
                plan.UpdatedAt = when;
                db.FreeSql.Update<Plan>().SetSource(plan).Where(p => p.Id == plan.Id).ExecuteAffrows();
                updated++;
            }
            return updated;
        }
    }
}
