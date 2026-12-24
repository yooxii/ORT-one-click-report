using FreeSql;
using Newtonsoft.Json;
using NLog;
using ORT一键报告.Models;
using System;
using System.IO;

namespace ORT一键报告.Services
{
    /// <summary>从数据库取出的报告检查结果（含保存时间/操作人）。</summary>
    public sealed class StoredOrtReportCheck
    {
        public OrtReportCheckResult Result { get; set; }

        public DateTime? CheckedAt { get; set; }

        public string CheckedBy { get; set; } = "";
    }

    /// <summary>
    /// 报告检查结果数据库持久化：以报告文件夹规范化路径为键，保存最近一次检查/打包结果。
    /// 失败只记日志、不影响检查本身；测试可传入独立的 IFreeSql 实例。
    /// </summary>
    public static class OrtReportCheckStore
    {
        private static readonly Logger Log = LogManager.GetCurrentClassLogger();

        /// <summary>报告文件夹 → 唯一键：完整路径、去末尾斜杠、统一大写（Windows 路径不区分大小写）。</summary>
        public static string FolderKey(string folder)
        {
            string text = (folder ?? "").Trim();
            if (text.Length == 0)
            {
                return "";
            }
            try
            {
                text = Path.GetFullPath(text);
            }
            catch
            {
                // 路径非法时退回原文本规范化
            }
            text = text.TrimEnd('\\', '/');
            return text.ToUpperInvariant();
        }

        private static IFreeSql ResolveOrm()
        {
            try
            {
                return (App.ServiceProvider?.GetService(typeof(DatabaseService)) as DatabaseService)?.FreeSql;
            }
            catch
            {
                return null;
            }
        }

        private static string ResolveOperator()
        {
            try
            {
                var auth = App.ServiceProvider?.GetService(typeof(AuthService)) as AuthService;
                User user = auth?.CurrentUser;
                if (user != null)
                {
                    string name = (user.DisplayName ?? "").Trim();
                    string account = (user.Username ?? "").Trim();
                    if (name.Length > 0 && account.Length > 0)
                    {
                        return name + "（" + account + "）";
                    }
                    if (name.Length > 0)
                    {
                        return name;
                    }
                    if (account.Length > 0)
                    {
                        return account;
                    }
                }
            }
            catch
            {
                // 取不到登录人就退回本机用户
            }
            try
            {
                return Environment.UserName ?? "";
            }
            catch
            {
                return "";
            }
        }

        /// <summary>保存（新增或覆盖同文件夹的旧记录）。生产环境用 App 的数据库连接。</summary>
        public static void Save(OrtReportCheckResult result, string operatorName = null)
        {
            Save(result, ResolveOrm(), operatorName);
        }

        /// <summary>保存到指定 IFreeSql（测试 / 调用方已有连接时用）。</summary>
        public static void Save(OrtReportCheckResult result, IFreeSql orm, string operatorName = null)
        {
            if (result == null || orm == null)
            {
                return;
            }
            string key = FolderKey(result.Folder);
            if (key.Length == 0 || !Directory.Exists(result.Folder))
            {
                return;
            }
            try
            {
                if (result.RuleVersion <= 0)
                {
                    result.RuleVersion = OrtReportCheckResult.CurrentRuleVersion;
                }
                string json = JsonConvert.SerializeObject(result);
                DateTime now = DateTime.Now;
                string by = operatorName ?? ResolveOperator();
                OrtReportCheckRecord existing = orm.Select<OrtReportCheckRecord>()
                    .Where(x => x.FolderKey == key).First();
                if (existing == null)
                {
                    orm.Insert(new OrtReportCheckRecord
                    {
                        FolderKey = key,
                        Folder = result.Folder,
                        ResultJson = json,
                        CheckedAt = now,
                        CheckedBy = by,
                    }).ExecuteAffrows();
                }
                else
                {
                    existing.Folder = result.Folder;
                    existing.ResultJson = json;
                    existing.CheckedAt = now;
                    existing.CheckedBy = by;
                    orm.Update<OrtReportCheckRecord>().SetSource(existing).ExecuteAffrows();
                }
            }
            catch (Exception ex)
            {
                Log.Warn(ex, "保存报告检查结果到数据库失败：{0}", result.Folder);
            }
        }

        /// <summary>按报告文件夹读取上次保存的检查结果；没有或读取失败返回 null。生产环境用 App 的数据库连接。</summary>
        public static StoredOrtReportCheck Load(string folder)
        {
            return Load(folder, ResolveOrm());
        }

        /// <summary>按报告文件夹读取上次保存的检查结果（指定 IFreeSql）。</summary>
        public static StoredOrtReportCheck Load(string folder, IFreeSql orm)
        {
            if (orm == null)
            {
                return null;
            }
            string key = FolderKey(folder);
            if (key.Length == 0)
            {
                return null;
            }
            try
            {
                OrtReportCheckRecord record = orm.Select<OrtReportCheckRecord>()
                    .Where(x => x.FolderKey == key).First();
                if (record == null || string.IsNullOrWhiteSpace(record.ResultJson))
                {
                    return null;
                }
                OrtReportCheckResult result = JsonConvert.DeserializeObject<OrtReportCheckResult>(record.ResultJson);
                if (result == null)
                {
                    return null;
                }
                if (result.RuleVersion < OrtReportCheckResult.CurrentRuleVersion)
                {
                    return null; // 旧规则缓存：首次打开时重新检查
                }
                return new StoredOrtReportCheck
                {
                    Result = result,
                    CheckedAt = record.CheckedAt,
                    CheckedBy = record.CheckedBy ?? "",
                };
            }
            catch (Exception ex)
            {
                Log.Warn(ex, "读取报告检查结果缓存失败：{0}", folder);
                return null;
            }
        }
    }
}
