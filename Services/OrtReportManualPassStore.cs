using Newtonsoft.Json;
using NLog;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace ORT一键报告.Services
{
    /// <summary>人工判定 PASS 的一条记录（按报告文件夹保存，报告内容签名变了就自动失效）。</summary>
    public sealed class OrtReportManualPassEntry
    {
        public string Folder { get; set; } = string.Empty;
        public string Signature { get; set; } = string.Empty;
        public string PassedBy { get; set; } = string.Empty;
        public DateTime PassedAt { get; set; }
        public string Reason { get; set; } = string.Empty;
        public List<string> WaivedIssues { get; set; } = new List<string>();
    }

    /// <summary>
    /// 报告检查的「人工判定 PASS」记录：存在数据文件夹（和 ort_plans.db 同级，共用），
    /// 以「报告文件夹 + 文件夹内所有文件的相对路径/大小/最后修改时间」为键；
    /// 报告文件之后被修改或增删，原人工判定自动失效，回到自动检查结果。
    /// </summary>
    public static class OrtReportManualPassStore
    {
        private const string FileName = "ort_report_manual_passes.json";
        private static readonly Logger Log = LogManager.GetCurrentClassLogger();
        private static readonly object Gate = new();

        /// <summary>默认记录文件：当前数据文件夹下的 ort_report_manual_passes.json（取不到数据文件夹时退回程序目录 Data\）。</summary>
        public static string DefaultPath()
        {
            try
            {
                if (ORT一键报告.App.ServiceProvider?.GetService(typeof(DatabaseService)) is DatabaseService db
                    && !string.IsNullOrWhiteSpace(db.DataDir))
                {
                    return Path.Combine(db.DataDir, FileName);
                }
            }
            catch
            {
                // 启动早期还没有 DI，退回程序目录
            }
            return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Data", FileName);
        }

        private static string ResolvePath(string storePath)
        {
            return string.IsNullOrWhiteSpace(storePath) ? DefaultPath() : storePath;
        }

        private static string NormalizeFolder(string folder)
        {
            string text = (folder ?? string.Empty).Trim();
            if (text.Length == 0)
            {
                return string.Empty;
            }
            try
            {
                text = Path.GetFullPath(text);
            }
            catch
            {
                // 路径不合法就按原文比较
            }
            return text.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }

        /// <summary>
        /// 计算报告文件夹的内容签名：列出所有非 ~$ 锁文件，按相对路径排序，
        /// 逐个拼「相对路径|长度|最后修改时间(UTC ticks)」后取 SHA-256。
        /// 任何文件改动/增删/改名都会让签名变化；文件夹不存在或读不了返回空串。
        /// </summary>
        public static string ComputeSignature(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder))
            {
                return string.Empty;
            }
            try
            {
                string full = Path.GetFullPath(folder);
                if (!Directory.Exists(full))
                {
                    return string.Empty;
                }
                string root = full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                string prefix = root + Path.DirectorySeparatorChar;
                var lines = new List<string>();
                foreach (string file in Directory.EnumerateFiles(full, "*", SearchOption.AllDirectories))
                {
                    string name = Path.GetFileName(file) ?? string.Empty;
                    if (name.StartsWith("~$", StringComparison.Ordinal))
                    {
                        continue;
                    }
                    // 本程序自己打包出来的 zip / 临时文件不算报告内容，避免打包输出在报告文件夹里时把人工签名的内容改掉
                    string ext = Path.GetExtension(name).ToLowerInvariant();
                    if (ext == ".zip" || ext == ".part" || ext == ".tmp")
                    {
                        continue;
                    }
                    string fullFile = Path.GetFullPath(file);
                    if (!fullFile.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
                        && !fullFile.StartsWith(root + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    string rel = fullFile.Substring(prefix.Length).Replace('\\', '/').ToLowerInvariant();
                    FileInfo info = new FileInfo(fullFile);
                    lines.Add(rel + "|" + info.Length.ToString(System.Globalization.CultureInfo.InvariantCulture)
                              + "|" + info.LastWriteTimeUtc.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture));
                }
                lines.Sort(StringComparer.Ordinal);
                if (lines.Count == 0)
                {
                    return string.Empty;
                }
                using (SHA256 sha = SHA256.Create())
                {
                    byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(string.Join("\n", lines)));
                    return BitConverter.ToString(hash).Replace("-", string.Empty).ToLowerInvariant();
                }
            }
            catch (Exception ex)
            {
                Log.Warn("计算报告文件夹签名失败（{0}）：{1}", folder, ex.Message);
                return string.Empty;
            }
        }

        /// <summary>找该报告文件夹当前内容对应的人工判定记录；没有或内容已变返回 null。</summary>
        public static OrtReportManualPassEntry Find(string folder, string storePath = null)
        {
            string norm = NormalizeFolder(folder);
            if (norm.Length == 0)
            {
                return null;
            }
            string signature = ComputeSignature(norm);
            if (signature.Length == 0)
            {
                return null;
            }
            foreach (OrtReportManualPassEntry entry in Load(ResolvePath(storePath)))
            {
                if (entry == null || string.IsNullOrWhiteSpace(entry.Folder))
                {
                    continue;
                }
                if (string.Equals(NormalizeFolder(entry.Folder), norm, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(entry.Signature, signature, StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }
            return null;
        }

        /// <summary>登记人工判定 PASS（同一报告文件夹只保留最新一条）。</summary>
        public static void MarkPassed(string folder, IEnumerable<string> waivedIssues, string passedBy, string reason = null,
            string storePath = null)
        {
            string norm = NormalizeFolder(folder);
            string signature = ComputeSignature(norm);
            if (norm.Length == 0 || signature.Length == 0)
            {
                throw new InvalidOperationException("报告文件夹不存在或里面没有文件，无法登记人工判定 PASS");
            }
            string path = ResolvePath(storePath);
            lock (Gate)
            {
                List<OrtReportManualPassEntry> list = Load(path);
                list.RemoveAll(e => e == null || string.Equals(NormalizeFolder(e.Folder), norm, StringComparison.OrdinalIgnoreCase));
                list.Add(new OrtReportManualPassEntry
                {
                    Folder = norm,
                    Signature = signature,
                    PassedBy = (passedBy ?? string.Empty).Trim(),
                    PassedAt = DateTime.Now,
                    Reason = (reason ?? string.Empty).Trim(),
                    WaivedIssues = (waivedIssues ?? Enumerable.Empty<string>()).Where(s => !string.IsNullOrWhiteSpace(s)).ToList(),
                });
                Save(path, list);
            }
        }

        /// <summary>取消该报告文件夹的人工判定（找不找得到都安全返回）。</summary>
        public static bool Remove(string folder, string storePath = null)
        {
            string norm = NormalizeFolder(folder);
            if (norm.Length == 0)
            {
                return false;
            }
            string path = ResolvePath(storePath);
            lock (Gate)
            {
                List<OrtReportManualPassEntry> list = Load(path);
                int removed = list.RemoveAll(e => e == null || string.Equals(NormalizeFolder(e.Folder), norm, StringComparison.OrdinalIgnoreCase));
                if (removed > 0)
                {
                    Save(path, list);
                }
                return removed > 0;
            }
        }

        /// <summary>把人工判定应用到一次自动检查结果上：自动已通过则不动；否则忽略当前问题并记为人工通过。</summary>
        public static void ApplyTo(OrtReportCheckResult result, string storePath = null)
        {
            if (result == null || string.IsNullOrWhiteSpace(result.Folder) || result.Issues.Count == 0)
            {
                return;
            }
            try
            {
                OrtReportManualPassEntry entry = Find(result.Folder, storePath);
                if (entry == null)
                {
                    return;
                }
                result.WaivedIssues.AddRange(result.Issues);
                result.Issues.Clear();
                result.ManualPass = true;
                result.ManualPassNote = "人工判定 PASS"
                    + (string.IsNullOrWhiteSpace(entry.PassedBy) ? "" : "（" + entry.PassedBy + "）")
                    + (entry.PassedAt == default(DateTime) ? "" : " " + entry.PassedAt.ToString("yyyy-MM-dd HH:mm"));
                // 人工判 PASS 后整体测试结果按 PASS 处理（报告 FAIL 栏位数据仍保留在明细里供核对）
                result.TestResult = "PASS";
                result.Ok = true;
            }
            catch (Exception ex)
            {
                Log.Warn("应用人工判定 PASS 失败（{0}）：{1}", result.Folder, ex.Message);
            }
        }

        private static List<OrtReportManualPassEntry> Load(string path)
        {
            try
            {
                if (!File.Exists(path))
                {
                    return new List<OrtReportManualPassEntry>();
                }
                string json = File.ReadAllText(path, Encoding.UTF8);
                if (string.IsNullOrWhiteSpace(json))
                {
                    return new List<OrtReportManualPassEntry>();
                }
                return JsonConvert.DeserializeObject<List<OrtReportManualPassEntry>>(json)
                       ?? new List<OrtReportManualPassEntry>();
            }
            catch (Exception ex)
            {
                Log.Warn("读取人工判定 PASS 记录失败（{0}）：{1}", path, ex.Message);
                return new List<OrtReportManualPassEntry>();
            }
        }

        private static void Save(string path, List<OrtReportManualPassEntry> list)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }
            string text = JsonConvert.SerializeObject(list, Formatting.Indented);
            string tmp = path + ".tmp";
            File.WriteAllText(tmp, text, new UTF8Encoding(false));
            for (int attempt = 1; ; attempt++)
            {
                try
                {
                    File.Copy(tmp, path, true);
                    break;
                }
                catch (IOException) when (attempt < 3)
                {
                    System.Threading.Thread.Sleep(120 * attempt);
                }
            }
            try
            {
                File.Delete(tmp);
            }
            catch
            {
                // 临时文件清理失败不影响记录
            }
        }
    }
}
