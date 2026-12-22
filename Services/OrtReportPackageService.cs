using NLog;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;

namespace ORT一键报告.Services
{
    /// <summary>
    /// ORT 报告「打包 / 上传清单 / 清单续接」服务。
    /// 由 Python 工具 UploadTools\check.py 移植而来（不含 argparse main）：负责把用户给的路径展开成报告文件夹、
    /// 把检查通过的报告文件夹打成 zip、读/合并/补全上传清单（json / csv / xlsx）、写上传清单
    /// （xlsx / UTF-8 BOM 的 csv / 给自动化工具用的 json），以及读「已完成清单」判断哪些报告已经传过。
    /// 只做文件与清单层面的工作，Excel 主表的解析交给 <see cref="OrtReportExcelService"/>。
    /// </summary>
    public static class OrtReportPackageService
    {
        private static readonly Logger Log = LogManager.GetCurrentClassLogger();

        /// <summary>Excel 临时锁文件前缀，打包时跳过</summary>
        private const string LockPrefix = "~$";

        /// <summary>上传清单的固定 7 列表头（csv / xlsx / json 共用，第三列之后是老工具沿用下来的标题）</summary>
        private static readonly string[] SummaryHeaders =
        {
            "机种", "报告文件夹", "SN", "开始日期", "结束时间", "压缩包", "状态"
        };

        /// <summary>清单行在内部字典里的标准字段名（与 json 一致）</summary>
        private static readonly string[] ManifestKeys =
        {
            "model", "folder", "sn", "start_date", "end_date", "zip", "status", "note",
            "report_name", "result"
        };

        private static readonly HashSet<string> ManifestKeySet =
            new HashSet<string>(ManifestKeys, StringComparer.Ordinal);

        /// <summary>老工具导出的清单表头别名：中文列名 / 各种写法的英文列名 → 内部字段名</summary>
        private static readonly Dictionary<string, string> ManifestAlias = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            { "机种", "model" },
            { "报告文件夹", "folder" },
            { "报告名称", "folder" },
            { "SN", "sn" },
            { "sn", "sn" },
            { "开始日期", "start_date" },
            { "结束日期", "end_date" },
            // 清单 xlsx/csv 的第 5 列表头写的是「结束时间」（老工具 SUMMARY_HEADERS 就是这么写的），
            // 读回来时也必须认，否则导出的清单再续接会丢掉结束日期。
            { "结束时间", "end_date" },
            { "压缩包", "zip" },
            { "状态", "status" },
            { "备注", "note" },
            { "report_name", "report_name" },
            { "result", "result" },
            { "测试结果", "result" }
        };

        /* ################################  路径展开  ################################ */

        /// <summary>
        /// 用户给的路径展开成报告文件夹列表：自身是报告文件夹就只给自身；否则扫一级子目录，
        /// 含主表（* ORT Test Report*.xlsx）的算报告文件夹；子目录本身没主表但含 Report 子目录的也纳入，
        /// 让它在检查里以 NG 暴露出来。结果去重（路径规范化 + 不区分大小写）并保持输入顺序。
        /// </summary>
        /// <param name="paths">用户挑选的路径（可以是报告文件夹本身，也可以是它们的父目录 / 网络共享目录）</param>
        /// <param name="log">过程日志回调，可为 null</param>
        public static List<string> CollectReports(IEnumerable<string> paths, Action<string> log)
        {
            var output = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (paths == null)
            {
                return output;
            }

            foreach (string raw in paths)
            {
                if (string.IsNullOrWhiteSpace(raw))
                {
                    continue;
                }

                string path;
                try
                {
                    path = Path.GetFullPath(raw.Trim());
                }
                catch (Exception ex)
                {
                    Log.Warn(ex, "展开路径失败: {0}", raw);
                    WriteLog(log, "跳过(路径无效): " + raw);
                    continue;
                }

                if (!Directory.Exists(path))
                {
                    WriteLog(log, "跳过(不是文件夹): " + path);
                    continue;
                }

                var candidates = new List<string>();
                if (HasOrtWorkbook(path))
                {
                    candidates.Add(path);
                }
                else
                {
                    string[] subs;
                    try
                    {
                        subs = Directory.GetDirectories(path);
                    }
                    catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                    {
                        Log.Warn(ex, "无法读取目录: {0}", path);
                        WriteLog(log, "无法读取 " + path + ": " + ex.Message);
                        continue;
                    }

                    Array.Sort(subs, StringComparer.Ordinal);
                    foreach (string sub in subs)
                    {
                        if (HasOrtWorkbook(sub))
                        {
                            candidates.Add(sub);
                            continue;
                        }

                        // 有 Report 子目录却没主表：也纳入，让它以 NG 的形式暴露出来
                        string[] entries;
                        try
                        {
                            entries = Directory.GetFileSystemEntries(sub);
                        }
                        catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                        {
                            Log.Warn(ex, "无法读取目录: {0}", sub);
                            entries = new string[0];
                        }

                        bool hasReportDir = entries.Any(e =>
                            string.Equals(SafeFileName(e).Trim(), "report", StringComparison.OrdinalIgnoreCase));
                        if (hasReportDir)
                        {
                            candidates.Add(sub);
                            WriteLog(log, SafeFileName(sub) + " 里没有主表但有 Report 子目录, 一并检查");
                        }
                    }

                    if (candidates.Count == 0)
                    {
                        WriteLog(log, path + " 里没找到报告文件夹");
                    }
                }

                foreach (string candidate in candidates)
                {
                    string full = candidate;
                    try
                    {
                        full = Path.GetFullPath(candidate);
                    }
                    catch (Exception ex)
                    {
                        Log.Warn(ex, "规范化路径失败: {0}", candidate);
                    }

                    if (!seen.Add(full))
                    {
                        continue;
                    }

                    output.Add(full);
                }
            }

            return output;
        }

        /// <summary>
        /// zip 的落点：outDir 为空时放在报告文件夹的同级；文件名 = 文件夹名 + .zip。
        /// </summary>
        /// <param name="folder">报告文件夹</param>
        /// <param name="outDir">输出目录，可为空</param>
        /// <param name="keepRoot">zip 内是否保留顶层文件夹名（只影响打包方式，不影响落点，保留参数与老工具一致）</param>
        public static string ZipTarget(string folder, string outDir, bool keepRoot)
        {
            if (string.IsNullOrWhiteSpace(folder))
            {
                throw new ArgumentException("报告文件夹不能为空", nameof(folder));
            }

            string full = Path.GetFullPath(folder);
            string name = SafeFileName(full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
            if (name.Length == 0)
            {
                name = "report";
            }

            string dir = string.IsNullOrWhiteSpace(outDir) ? Path.GetDirectoryName(full) : Path.GetFullPath(outDir.Trim());
            return Path.Combine(dir ?? string.Empty, name + ".zip");
        }

        /// <summary>
        /// 把报告文件夹打成 zip。先写 outZip.part，成功后再替换目标文件；跳过 ~$ 开头的 Excel 锁文件；
        /// zip 内路径统一用 /。返回被跳过的文件说明（锁文件给路径，读取失败给「路径 (原因)」）。
        /// flat=true 不保留顶层文件夹名，否则 zip 内是「文件夹名/相对路径」。
        /// 目标已存在且 overwrite=false 时抛 <see cref="IOException"/>。
        /// </summary>
        /// <param name="folder">要打包的报告文件夹</param>
        /// <param name="outZip">目标 zip 路径</param>
        /// <param name="flat">不保留顶层文件夹名</param>
        /// <param name="overwrite">目标已存在时是否覆盖</param>
        public static List<string> ZipFolder(string folder, string outZip, bool flat, bool overwrite)
        {
            if (string.IsNullOrWhiteSpace(folder))
            {
                throw new ArgumentException("报告文件夹不能为空", nameof(folder));
            }

            if (string.IsNullOrWhiteSpace(outZip))
            {
                throw new ArgumentException("目标 zip 路径不能为空", nameof(outZip));
            }

            string folderFull = Path.GetFullPath(folder);
            if (!Directory.Exists(folderFull))
            {
                throw new DirectoryNotFoundException("报告文件夹不存在: " + folderFull);
            }

            string zipFull = Path.GetFullPath(outZip);
            if (File.Exists(zipFull) && !overwrite)
            {
                throw new IOException("已存在且不覆盖: " + zipFull);
            }

            string baseName = SafeFileName(folderFull.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
            if (baseName.Length == 0)
            {
                baseName = "report";
            }

            string parent = Path.GetDirectoryName(zipFull);
            if (!string.IsNullOrEmpty(parent) && !Directory.Exists(parent))
            {
                Directory.CreateDirectory(parent);
            }

            string tmp = zipFull + ".part";
            var skipped = new List<string>();
            try
            {
                using (var stream = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                using (var archive = new ZipArchive(stream, ZipArchiveMode.Create))
                {
                    AddFolderToArchive(archive, folderFull, folderFull, baseName, flat, skipped);
                }
            }
            catch (Exception ex)
            {
                Log.Error(ex, "打包失败: {0} -> {1}", folderFull, zipFull);
                TryDelete(tmp);
                throw;
            }

            try
            {
                if (File.Exists(zipFull))
                {
                    File.Delete(zipFull);
                }

                File.Move(tmp, zipFull);
            }
            catch (Exception ex)
            {
                Log.Error(ex, "替换 zip 失败: {0}", zipFull);
                throw;
            }

            return skipped;
        }

        /* ################################  上传清单  ################################ */

        /// <summary>
        /// 检查结果里通过的，变成清单行；Zip 为空时把同级已存在的同名 zip 记进来。
        /// 续接来的行带上原来的状态 / 备注。按 机种、文件夹名 排序。
        /// </summary>
        /// <param name="results">各报告文件夹的检查结果</param>
        public static List<OrtReportRow> BuildSummary(IEnumerable<OrtReportCheckResult> results)
        {
            var rows = new List<OrtReportRow>();
            if (results == null)
            {
                return rows;
            }

            foreach (OrtReportCheckResult result in results)
            {
                if (result == null || !result.Ok)
                {
                    continue;
                }

                string zip = result.Zip ?? string.Empty;
                if (string.IsNullOrWhiteSpace(zip))
                {
                    zip = GuessZip(result.Folder);
                }

                rows.Add(new OrtReportRow
                {
                    Model = result.Model ?? string.Empty,
                    Folder = result.Name ?? string.Empty,
                    Sn = result.Sn ?? string.Empty,
                    StartDate = result.StartDate ?? string.Empty,
                    EndDate = result.EndDate ?? string.Empty,
                    Zip = zip,
                    Status = string.IsNullOrWhiteSpace(result.Status) ? OrtReportStatus.Pending : result.Status,
                    Note = result.Note ?? string.Empty,
                    ReportName = result.Name ?? string.Empty,
                    TestResult = result.TestResult ?? string.Empty
                });
            }

            return rows
                .OrderBy(r => r.Model ?? string.Empty, StringComparer.Ordinal)
                .ThenBy(r => r.Folder ?? string.Empty, StringComparer.Ordinal)
                .ToList();
        }

        /// <summary>
        /// 读一份清单（json：{items:[...]} 或裸数组 / csv：UTF-8 BOM 容错 / xlsx：第一张表首行表头），返回行列表。
        /// folder 为空的行丢掉；文件不存在或读坏了返回空列表。
        /// </summary>
        /// <param name="path">清单文件路径</param>
        public static List<OrtReportRow> LoadManifest(string path)
        {
            var rows = new List<OrtReportRow>();
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                return rows;
            }

            List<Dictionary<string, string>> raw;
            try
            {
                raw = ReadRawRecords(path);
            }
            catch (Exception ex)
            {
                Log.Warn(ex, "读取清单失败: {0}", path);
                return rows;
            }

            foreach (Dictionary<string, string> record in raw)
            {
                var cells = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (string key in ManifestKeys)
                {
                    cells[key] = string.Empty;
                }

                foreach (KeyValuePair<string, string> pair in record)
                {
                    string column = (pair.Key ?? string.Empty).Trim();
                    string field;
                    if (!ManifestAlias.TryGetValue(column, out field))
                    {
                        field = column;
                    }

                    if (!ManifestKeySet.Contains(field) || pair.Value == null)
                    {
                        continue;
                    }

                    cells[field] = pair.Value.Trim();
                }

                if (cells["folder"].Length == 0)
                {
                    continue;
                }

                rows.Add(new OrtReportRow
                {
                    Model = cells["model"],
                    Folder = cells["folder"],
                    Sn = cells["sn"],
                    StartDate = cells["start_date"],
                    EndDate = cells["end_date"],
                    Zip = cells["zip"],
                    Status = cells["status"],
                    Note = cells["note"],
                    ReportName = cells["report_name"].Length > 0 ? cells["report_name"] : cells["folder"],
                    TestResult = cells["result"]
                });
            }

            return rows;
        }

        /// <summary>
        /// 多份清单合并去重：按报告文件夹名（小写）去重，先出现的定位次；后面行的非空值覆盖前面（状态除外）；
        /// 状态取等级高的（已完成 &gt; 失败 &gt; 待上传 &gt; 空，同级用后来的非空值）；
        /// 后来的 zip 文件存在而当前的不存在时替换 zip。最后按 机种、文件夹名 排序。
        /// </summary>
        /// <param name="groups">多份清单的行列表</param>
        public static List<OrtReportRow> MergeRows(params List<OrtReportRow>[] groups)
        {
            var table = new Dictionary<string, OrtReportRow>(StringComparer.OrdinalIgnoreCase);
            var order = new List<string>();
            if (groups == null)
            {
                return new List<OrtReportRow>();
            }

            foreach (List<OrtReportRow> group in groups)
            {
                if (group == null)
                {
                    continue;
                }

                foreach (OrtReportRow source in group)
                {
                    if (source == null)
                    {
                        continue;
                    }

                    OrtReportRow row = CloneRow(source);
                    string key = (row.Folder ?? string.Empty).Trim();
                    if (key.Length == 0)
                    {
                        continue;
                    }

                    OrtReportRow current;
                    if (!table.TryGetValue(key, out current))
                    {
                        table[key] = row;
                        order.Add(key);
                        continue;
                    }

                    if (!string.IsNullOrEmpty(row.Model))
                    {
                        current.Model = row.Model;
                    }

                    if (!string.IsNullOrEmpty(row.Folder))
                    {
                        current.Folder = row.Folder;
                    }

                    if (!string.IsNullOrEmpty(row.Sn))
                    {
                        current.Sn = row.Sn;
                    }

                    if (!string.IsNullOrEmpty(row.StartDate))
                    {
                        current.StartDate = row.StartDate;
                    }

                    if (!string.IsNullOrEmpty(row.EndDate))
                    {
                        current.EndDate = row.EndDate;
                    }

                    if (!string.IsNullOrEmpty(row.Zip))
                    {
                        current.Zip = row.Zip;
                    }

                    if (!string.IsNullOrEmpty(row.Note))
                    {
                        current.Note = row.Note;
                    }
                    if (!string.IsNullOrEmpty(row.ReportName))
                    {
                        current.ReportName = row.ReportName;
                    }
                    if (!string.IsNullOrEmpty(row.TestResult))
                    {
                        current.TestResult = row.TestResult;
                    }

                    if (StatusRank(row.Status) >= StatusRank(current.Status) && !string.IsNullOrWhiteSpace(row.Status))
                    {
                        current.Status = row.Status;
                    }

                    if (!string.IsNullOrEmpty(row.Zip) && File.Exists(row.Zip) && !File.Exists(current.Zip ?? string.Empty))
                    {
                        current.Zip = row.Zip;
                    }
                }
            }

            return order
                .Select(key => table[key])
                .OrderBy(r => r.Model ?? string.Empty, StringComparer.Ordinal)
                .ThenBy(r => r.Folder ?? string.Empty, StringComparer.Ordinal)
                .ToList();
        }

        /// <summary>
        /// 还缺哪些上传要用的字段：缺 sn / start_date / end_date 就报字段名；
        /// zip 为空报 zip，zip 有值但文件不存在报 zip(文件不存在)。
        /// </summary>
        /// <param name="row">清单行</param>
        public static List<string> MissingFields(OrtReportRow row)
        {
            var missing = new List<string>();
            if (row == null)
            {
                return missing;
            }

            if (string.IsNullOrWhiteSpace(row.Sn))
            {
                missing.Add("sn");
            }

            if (string.IsNullOrWhiteSpace(row.StartDate))
            {
                missing.Add("start_date");
            }

            if (string.IsNullOrWhiteSpace(row.EndDate))
            {
                missing.Add("end_date");
            }

            string zip = (row.Zip ?? string.Empty).Trim();
            if (zip.Length == 0)
            {
                missing.Add("zip");
            }
            else if (!File.Exists(zip))
            {
                missing.Add("zip(文件不存在)");
            }

            return missing;
        }

        /// <summary>清单这一行是否已完整（即 <see cref="MissingFields"/> 为空）</summary>
        /// <param name="row">清单行</param>
        public static bool IsComplete(OrtReportRow row)
        {
            return MissingFields(row).Count == 0;
        }

        /* ################################  已完成清单  ################################ */

        /// <summary>
        /// 已完成清单里的报告文件夹名（trim 后小写）。json 从 items 里取 报告文件夹 / folder / name / report_folder 任一字段；
        /// 同时兼容 csv / xlsx（与老工具一致）。文件不存在或坏掉返回空集合，不抛异常。
        /// </summary>
        /// <param name="ledgerPath">已完成清单文件路径</param>
        public static HashSet<string> LoadDoneFolders(string ledgerPath)
        {
            var done = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrWhiteSpace(ledgerPath) || !File.Exists(ledgerPath))
            {
                return done;
            }

            List<Dictionary<string, string>> records;
            try
            {
                records = ReadRawRecords(ledgerPath);
            }
            catch (Exception ex)
            {
                Log.Warn(ex, "读取已完成清单失败: {0}", ledgerPath);
                return done;
            }

            string[] nameKeys = { "报告文件夹", "folder", "name", "report_folder" };
            foreach (Dictionary<string, string> record in records)
            {
                string name = string.Empty;
                foreach (string key in nameKeys)
                {
                    string value;
                    if (record.TryGetValue(key, out value) && !string.IsNullOrWhiteSpace(value))
                    {
                        name = value.Trim();
                        break;
                    }
                }

                if (name.Length > 0)
                {
                    done.Add(name.ToLowerInvariant());
                }
            }

            return done;
        }

        /* ################################  清单续接  ################################ */

        /// <summary>
        /// 续接：只补这条缺的日期 / SN / 压缩包，不重跑校验。以 old 行为基础构造结果（Resumed=true、Ok=true 起步），
        /// 缺字段时读主表，缺压缩包时认同级已有 zip 或按 options.DoZip 补打。
        /// </summary>
        /// <param name="folder">报告文件夹完整路径</param>
        /// <param name="old">旧清单里的那一行</param>
        /// <param name="options">检查/打包参数</param>
        /// <param name="log">过程日志回调，可为 null</param>
        public static OrtReportCheckResult FillMissing(string folder, OrtReportRow old, OrtReportCheckOptions options, Action<string> log)
        {
            if (string.IsNullOrWhiteSpace(folder))
            {
                throw new ArgumentException("报告文件夹不能为空", nameof(folder));
            }

            options = options ?? new OrtReportCheckOptions();
            old = old ?? new OrtReportRow();

            string folderFull = folder;
            try
            {
                folderFull = Path.GetFullPath(folder);
            }
            catch (Exception ex)
            {
                Log.Warn(ex, "规范化路径失败: {0}", folder);
            }

            var result = new OrtReportCheckResult
            {
                Folder = folderFull,
                Name = SafeFileName(folderFull.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)),
                Model = (old.Model ?? string.Empty).Trim(),
                Sn = (old.Sn ?? string.Empty).Trim(),
                StartDate = (old.StartDate ?? string.Empty).Trim(),
                EndDate = (old.EndDate ?? string.Empty).Trim(),
                Zip = (old.Zip ?? string.Empty).Trim(),
                Ok = true,
                Resumed = true,
                Status = string.IsNullOrWhiteSpace(old.Status) ? OrtReportStatus.Pending : old.Status,
                Note = old.Note ?? string.Empty,
                TestResult = old.TestResult ?? string.Empty
            };

            var missing = new List<string>();
            foreach (string field in new[] { "sn", "start_date", "end_date" })
            {
                string value = field == "sn" ? result.Sn : field == "start_date" ? result.StartDate : result.EndDate;
                if (value.Trim().Length == 0)
                {
                    missing.Add(field);
                }
            }

            if (missing.Count > 0 || result.Model.Length == 0)
            {
                OrtReportFolderMeta basics = OrtReportExcelService.ReadBasics(folderFull);
                if (basics == null)
                {
                    result.Ok = false;
                    result.Issues.Add("缺少顶层报告文档（报告文件夹根目录下需要含全部报告概览数据的 Excel）");
                    return result;
                }

                if (result.Model.Length == 0)
                {
                    result.Model = (basics.Model ?? string.Empty).Trim();
                }

                if (result.Sn.Length == 0)
                {
                    result.Sn = (basics.Sn ?? string.Empty).Trim();
                }

                if (result.StartDate.Length == 0)
                {
                    result.StartDate = (basics.StartDate ?? string.Empty).Trim();
                }

                if (result.EndDate.Length == 0)
                {
                    result.EndDate = (basics.EndDate ?? string.Empty).Trim();
                }

                if (string.IsNullOrWhiteSpace(result.TestDate))
                {
                    result.TestDate = (basics.TestDate ?? string.Empty).Trim();
                }

                if (missing.Count > 0)
                {
                    WriteLog(log, "  补: " + string.Join(", ", missing));
                }
            }

            string zip = (result.Zip ?? string.Empty).Trim();
            bool needZip = zip.Length == 0 || !File.Exists(zip);
            if (needZip)
            {
                string target = ZipTarget(folderFull, options.OutDir, options.ZipKeepRoot);
                if (File.Exists(target))
                {
                    // 已经打好包了：不管覆不覆盖，直接用现成的补齐
                    result.Zip = target;
                    WriteLog(log, "  补: 用已有的 zip -> " + target);
                }
                else if (options.DoZip)
                {
                    try
                    {
                        ZipFolder(folderFull, target, flat: !options.ZipKeepRoot, overwrite: options.ZipOverwrite);
                        result.Zip = target;
                        WriteLog(log, "  补: 打包 -> " + target);
                    }
                    catch (IOException)
                    {
                        result.Zip = target;
                        WriteLog(log, "  补: 用已有的 zip(不覆盖) -> " + target);
                    }
                    catch (Exception ex)
                    {
                        Log.Warn(ex, "补打包失败: {0}", folderFull);
                        result.Ok = false;
                        result.Issues.Add("打包失败: " + ex.Message);
                    }
                }
                else
                {
                    result.Zip = string.Empty;
                    result.Ok = false;
                    result.Issues.Add("压缩包不存在，且没有勾选打包");
                }
            }

            if (result.Ok)
            {
                var probe = new OrtReportRow
                {
                    Sn = result.Sn,
                    StartDate = result.StartDate,
                    EndDate = result.EndDate,
                    Zip = result.Zip
                };
                List<string> left = MissingFields(probe);
                if (left.Count > 0)
                {
                    result.Ok = false;
                    result.Issues.Add("仍缺: " + string.Join(", ", left));
                }
            }

            return result;
        }

        /// <summary>
        /// 尽量把清单补全：跳过已完成的、已完整的行；缺字段时从 folderMap 找到报告文件夹读主表补 model/sn/日期；
        /// 缺压缩包时认同级已有 zip 或按 options.DoZip 补打。返回仍需人工补全的行（Note 写成「待人工补全: a, b」）。
        /// </summary>
        /// <param name="rows">清单行（会就地修改）</param>
        /// <param name="folderMap">文件夹名 → 完整路径 的映射（键不区分大小写）</param>
        /// <param name="options">检查/打包参数</param>
        /// <param name="log">过程日志回调，可为 null</param>
        public static List<OrtReportRow> CompleteRows(List<OrtReportRow> rows, IDictionary<string, string> folderMap, OrtReportCheckOptions options, Action<string> log)
        {
            var lack = new List<OrtReportRow>();
            if (rows == null)
            {
                return lack;
            }

            options = options ?? new OrtReportCheckOptions();
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (folderMap != null)
            {
                foreach (KeyValuePair<string, string> pair in folderMap)
                {
                    if (string.IsNullOrWhiteSpace(pair.Key) || string.IsNullOrWhiteSpace(pair.Value))
                    {
                        continue;
                    }

                    map[pair.Key.Trim()] = pair.Value;
                }
            }

            int filled = 0;
            foreach (OrtReportRow row in rows)
            {
                if (row == null)
                {
                    continue;
                }

                if (string.Equals((row.Status ?? string.Empty).Trim(), OrtReportStatus.Done, StringComparison.Ordinal))
                {
                    continue;
                }

                if (MissingFields(row).Count == 0)
                {
                    continue;
                }

                string folder = null;
                map.TryGetValue((row.Folder ?? string.Empty).Trim(), out folder);
                if (!string.IsNullOrEmpty(folder) && Directory.Exists(folder))
                {
                    OrtReportFolderMeta basics = null;
                    try
                    {
                        basics = OrtReportExcelService.ReadBasics(folder);
                    }
                    catch (Exception ex)
                    {
                        Log.Warn(ex, "读取报告信息失败: {0}", folder);
                    }

                    if (basics != null)
                    {
                        if (string.IsNullOrWhiteSpace(row.Model) && !string.IsNullOrWhiteSpace(basics.Model))
                        {
                            row.Model = basics.Model.Trim();
                            filled++;
                            WriteLog(log, "  + " + row.Folder + " 补上 model=" + basics.Model.Trim());
                        }

                        if (string.IsNullOrWhiteSpace(row.Sn) && !string.IsNullOrWhiteSpace(basics.Sn))
                        {
                            row.Sn = basics.Sn.Trim();
                            filled++;
                            WriteLog(log, "  + " + row.Folder + " 补上 sn=" + basics.Sn.Trim());
                        }

                        if (string.IsNullOrWhiteSpace(row.StartDate) && !string.IsNullOrWhiteSpace(basics.StartDate))
                        {
                            row.StartDate = basics.StartDate.Trim();
                            filled++;
                            WriteLog(log, "  + " + row.Folder + " 补上 start_date=" + basics.StartDate.Trim());
                        }

                        if (string.IsNullOrWhiteSpace(row.EndDate) && !string.IsNullOrWhiteSpace(basics.EndDate))
                        {
                            row.EndDate = basics.EndDate.Trim();
                            filled++;
                            WriteLog(log, "  + " + row.Folder + " 补上 end_date=" + basics.EndDate.Trim());
                        }
                    }
                }

                string zip = (row.Zip ?? string.Empty).Trim();
                if (zip.Length == 0 || !File.Exists(zip))
                {
                    string target = string.IsNullOrEmpty(folder)
                        ? string.Empty
                        : ZipTarget(folder, options.OutDir, options.ZipKeepRoot);
                    if (target.Length > 0 && File.Exists(target))
                    {
                        row.Zip = target;
                        filled++;
                        WriteLog(log, "  + " + row.Folder + " 补上压缩包 -> " + target);
                    }
                    else if (target.Length > 0 && options.DoZip)
                    {
                        try
                        {
                            ZipFolder(folder, target, flat: !options.ZipKeepRoot, overwrite: options.ZipOverwrite);
                            row.Zip = target;
                            filled++;
                            WriteLog(log, "  + " + row.Folder + " 补打包 -> " + target);
                        }
                        catch (IOException)
                        {
                            row.Zip = target;
                            filled++;
                        }
                        catch (Exception ex)
                        {
                            Log.Warn(ex, "补打包失败: {0}", folder);
                            WriteLog(log, "  ! " + row.Folder + " 打包失败: " + ex.Message);
                        }
                    }
                }

                List<string> left = MissingFields(row);
                if (left.Count > 0)
                {
                    row.Note = "待人工补全: " + string.Join(", ", left);
                    lack.Add(row);
                }
                else if ((row.Note ?? string.Empty).StartsWith("待人工补全", StringComparison.Ordinal))
                {
                    row.Note = string.Empty;
                }
            }

            if (filled > 0)
            {
                WriteLog(log, "清单补全: 共补 " + filled + " 处");
            }

            return lack;
        }

        /* ################################  写清单  ################################ */

        /// <summary>
        /// 写上传清单 xlsx：工作表「上传清单」，首行加粗表头，7 列固定；
        /// 开始/结束日期列是纯数字就写数值（日期两列数字格式 0，避免 Excel 文本警告）；冻结首行。
        /// </summary>
        /// <param name="rows">清单行</param>
        /// <param name="path">目标 xlsx 路径（目录不存在会自动创建）</param>
        public static void WriteSummaryXlsx(IEnumerable<OrtReportRow> rows, string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                throw new ArgumentException("清单路径不能为空", nameof(path));
            }

            string full = Path.GetFullPath(path);
            string dir = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            IWorkbook workbook = new XSSFWorkbook();
            try
            {
                ISheet sheet = workbook.CreateSheet("上传清单");

                ICellStyle headerStyle = workbook.CreateCellStyle();
                IFont headerFont = workbook.CreateFont();
                headerFont.IsBold = true;
                headerFont.FontHeightInPoints = 11;
                headerStyle.SetFont(headerFont);

                ICellStyle numberStyle = workbook.CreateCellStyle();
                numberStyle.DataFormat = workbook.CreateDataFormat().GetFormat("0");

                IRow headerRow = sheet.CreateRow(0);
                for (int i = 0; i < SummaryHeaders.Length; i++)
                {
                    ICell cell = headerRow.CreateCell(i);
                    cell.SetCellValue(SummaryHeaders[i]);
                    cell.CellStyle = headerStyle;
                }

                int rowIndex = 1;
                if (rows != null)
                {
                    foreach (OrtReportRow row in rows)
                    {
                        if (row == null)
                        {
                            continue;
                        }

                        IRow sheetRow = sheet.CreateRow(rowIndex);
                        SetTextCell(sheetRow, 0, row.Model);
                        SetTextCell(sheetRow, 1, row.Folder);
                        SetTextCell(sheetRow, 2, row.Sn);
                        SetDateCell(sheetRow, 3, row.StartDate, numberStyle);
                        SetDateCell(sheetRow, 4, row.EndDate, numberStyle);
                        SetTextCell(sheetRow, 5, row.Zip);
                        SetTextCell(sheetRow, 6, string.IsNullOrWhiteSpace(row.Status) ? string.Empty : row.Status);
                        rowIndex++;
                    }
                }

                int[] widths = { 22, 52, 22, 14, 14, 58, 10 };
                for (int i = 0; i < widths.Length; i++)
                {
                    sheet.SetColumnWidth(i, widths[i] * 256);
                }

                sheet.CreateFreezePane(0, 1);

                using (var stream = new FileStream(full, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    workbook.Write(stream);
                }
            }
            finally
            {
                try
                {
                    workbook.Close();
                }
                catch (Exception ex)
                {
                    Log.Debug(ex, "关闭工作簿失败: {0}", full);
                }
            }
        }

        /// <summary>
        /// 写上传清单 csv：UTF-8 带 BOM（Excel 双击不乱码），逗号分隔，7 列与 xlsx 相同；日期保持 yyyyMMdd 文本。
        /// </summary>
        /// <param name="rows">清单行</param>
        /// <param name="path">目标 csv 路径（目录不存在会自动创建）</param>
        public static void WriteSummaryCsv(IEnumerable<OrtReportRow> rows, string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                throw new ArgumentException("清单路径不能为空", nameof(path));
            }

            string full = Path.GetFullPath(path);
            string dir = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            using (var writer = new StreamWriter(full, false, new UTF8Encoding(true)))
            {
                writer.NewLine = "\r\n";
                writer.WriteLine(string.Join(",", SummaryHeaders.Select(EscapeCsv)));
                if (rows != null)
                {
                    foreach (OrtReportRow row in rows)
                    {
                        if (row == null)
                        {
                            continue;
                        }

                        string[] cells =
                        {
                            row.Model ?? string.Empty,
                            row.Folder ?? string.Empty,
                            row.Sn ?? string.Empty,
                            row.StartDate ?? string.Empty,
                            row.EndDate ?? string.Empty,
                            row.Zip ?? string.Empty,
                            string.IsNullOrWhiteSpace(row.Status) ? string.Empty : row.Status
                        };
                        writer.WriteLine(string.Join(",", cells.Select(EscapeCsv)));
                    }
                }
            }
        }

        /// <summary>
        /// 写上传清单 json（自动化工具直接加载这个文件跑上传并回写状态）：
        /// {generated, headers, root, sources, items[{model, folder, sn, start_date, end_date, zip, status, note}]}，
        /// UTF-8 无 BOM、缩进 2、中文不转义；目录不存在先创建。
        /// </summary>
        /// <param name="rows">清单行</param>
        /// <param name="path">目标 json 路径</param>
        /// <param name="root">本次搜索的根目录（写进 root 字段，可为空）</param>
        /// <param name="sources">本次合并的清单来源文件（写进 sources 字段，可为空）</param>
        public static void WriteUploadJson(IEnumerable<OrtReportRow> rows, string path, string root, IEnumerable<string> sources)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                throw new ArgumentException("清单路径不能为空", nameof(path));
            }

            string full = Path.GetFullPath(path);
            string dir = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            var document = new JObject
            {
                ["generated"] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
                ["headers"] = new JArray(SummaryHeaders),
                ["root"] = root ?? string.Empty
            };

            var sourceArray = new JArray();
            if (sources != null)
            {
                foreach (string source in sources)
                {
                    if (!string.IsNullOrWhiteSpace(source))
                    {
                        sourceArray.Add(source);
                    }
                }
            }

            document["sources"] = sourceArray;

            var items = new JArray();
            if (rows != null)
            {
                foreach (OrtReportRow row in rows)
                {
                    if (row == null)
                    {
                        continue;
                    }

                    items.Add(new JObject
                    {
                        ["model"] = row.Model ?? string.Empty,
                        ["folder"] = row.Folder ?? string.Empty,
                        ["sn"] = row.Sn ?? string.Empty,
                        ["start_date"] = row.StartDate ?? string.Empty,
                        ["end_date"] = row.EndDate ?? string.Empty,
                        ["zip"] = row.Zip ?? string.Empty,
                        ["status"] = row.Status ?? string.Empty,
                        ["note"] = row.Note ?? string.Empty,
                        ["report_name"] = row.ReportName ?? string.Empty,
                        ["result"] = row.TestResult ?? string.Empty
                    });
                }
            }

            document["items"] = items;

            string json = document.ToString(Formatting.Indented);
            File.WriteAllText(full, json, new UTF8Encoding(false));
        }

        /// <summary>
        /// 上传成功后把这一条记进「已完成清单」归档（与检查打包工具共用同一份记录）：
        /// 按「报告文件夹 + SN」去重，重复只更新完成时间；顺带写一份同名 csv 方便打开。
        /// 返回是否真的写了（目录不可写等异常吞掉，不影响上传本身）。
        /// </summary>
        /// <param name="ledgerPath">已完成清单的 json 路径</param>
        /// <param name="row">这一条报告（机种 / 文件夹 / SN / 起止日期 / 压缩包）</param>
        /// <param name="zipPath">实际落地在共享上的压缩包路径</param>
        /// <param name="source">来源标记：auto（自动上传）/ manual（手工标记）</param>
        public static bool AppendDoneRecord(string ledgerPath, OrtReportRow row, string zipPath, string source = "auto")
        {
            if (string.IsNullOrWhiteSpace(ledgerPath) || row == null || string.IsNullOrWhiteSpace(row.Folder))
            {
                return false;
            }

            try
            {
                string full = Path.GetFullPath(ledgerPath);
                string dir = Path.GetDirectoryName(full);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                JObject document;
                if (File.Exists(full))
                {
                    try
                    {
                        document = JObject.Parse(File.ReadAllText(full, Encoding.UTF8));
                    }
                    catch (Exception)
                    {
                        // 归档坏了就重开一份，不能让上传本身失败
                        document = new JObject();
                    }
                }
                else
                {
                    document = new JObject();
                }

                var items = document["items"] as JArray ?? new JArray();
                string now = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                string key = (row.Folder ?? string.Empty).Trim().ToLowerInvariant()
                             + "|" + (row.Sn ?? string.Empty).Trim().ToLowerInvariant();
                JObject existing = null;
                foreach (JToken token in items)
                {
                    if (token is not JObject item)
                    {
                        continue;
                    }
                    string itemKey = (item.Value<string>("folder") ?? string.Empty).Trim().ToLowerInvariant()
                                     + "|" + (item.Value<string>("sn") ?? string.Empty).Trim().ToLowerInvariant();
                    if (itemKey == key)
                    {
                        existing = item;
                        break;
                    }
                }

                JObject record = existing ?? new JObject();
                record["model"] = row.Model ?? string.Empty;
                record["folder"] = row.Folder ?? string.Empty;
                record["sn"] = row.Sn ?? string.Empty;
                record["start_date"] = row.StartDate ?? string.Empty;
                record["end_date"] = row.EndDate ?? string.Empty;
                record["zip"] = string.IsNullOrWhiteSpace(zipPath) ? row.Zip ?? string.Empty : zipPath;
                record["status"] = OrtReportStatus.Done;
                record["note"] = row.Note ?? string.Empty;
                record["report_name"] = row.ReportName ?? string.Empty;
                record["result"] = row.TestResult ?? string.Empty;
                record["completed_at"] = now;
                record["source"] = source ?? "auto";
                if (record["first_at"] == null)
                {
                    record["first_at"] = now;
                }
                if (existing == null)
                {
                    items.Add(record);
                }

                document["updated"] = now;
                document["count"] = items.Count;
                document["items"] = items;
                File.WriteAllText(full, document.ToString(Formatting.Indented), new UTF8Encoding(false));
                return true;
            }
            catch (Exception ex)
            {
                LogManager.GetCurrentClassLogger().Warn($"写已完成清单失败（不影响上传结果）：{ex.Message}");
                return false;
            }
        }

        /* ################################  内部实现  ################################ */

        /// <summary>调用界面给的日志回调；回调本身出错也不影响主流程</summary>
        private static void WriteLog(Action<string> log, string message)
        {
            if (log == null)
            {
                return;
            }

            try
            {
                log(message);
            }
            catch (Exception ex)
            {
                Log.Debug(ex, "日志回调失败");
            }
        }

        /// <summary>取文件名（路径末尾没有文件名时返回空串而不是抛异常）</summary>
        private static string SafeFileName(string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return string.Empty;
            }

            try
            {
                return Path.GetFileName(path) ?? string.Empty;
            }
            catch (ArgumentException)
            {
                return string.Empty;
            }
        }

        /// <summary>这个文件夹里有没有 ORT 主表；读不到就当作没有（主表被 Excel 占用时也能继续扫别的）</summary>
        private static bool HasOrtWorkbook(string folder)
        {
            try
            {
                return !string.IsNullOrWhiteSpace(OrtReportExcelService.LocateOrtWorkbook(folder));
            }
            catch (Exception ex)
            {
                Log.Warn(ex, "查找 ORT 主表失败: {0}", folder);
                return false;
            }
        }

        /// <summary>没打包时，若同级已有同名 zip 就把它记进清单（不存在返回空串）</summary>
        private static string GuessZip(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder))
            {
                return string.Empty;
            }

            try
            {
                string path = ZipTarget(folder, null, true);
                return File.Exists(path) ? path : string.Empty;
            }
            catch (Exception ex)
            {
                Log.Debug(ex, "猜测 zip 位置失败: {0}", folder);
                return string.Empty;
            }
        }

        /// <summary>递归把一个目录下的文件写进 zip：目录与文件都排序，锁文件跳过，单个文件读失败只记账不整包失败</summary>
        private static void AddFolderToArchive(ZipArchive archive, string root, string current, string baseName, bool flat, List<string> skipped)
        {
            string[] files;
            try
            {
                files = Directory.GetFiles(current);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Log.Warn(ex, "读取目录失败: {0}", current);
                files = new string[0];
            }

            Array.Sort(files, StringComparer.Ordinal);
            foreach (string full in files)
            {
                string name = SafeFileName(full);
                if (name.StartsWith(LockPrefix, StringComparison.Ordinal))
                {
                    skipped.Add(full);
                    continue;
                }

                string relative = full.Substring(root.Length)
                    .TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                    .Replace('\\', '/');
                string entryName = flat ? relative : baseName + "/" + relative;

                try
                {
                    using (var source = new FileStream(full, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    {
                        ZipArchiveEntry entry = archive.CreateEntry(entryName, CompressionLevel.Optimal);
                        DateTime modified = File.GetLastWriteTime(full);
                        if (modified.Year >= 1980)
                        {
                            entry.LastWriteTime = modified;
                        }

                        using (Stream destination = entry.Open())
                        {
                            source.CopyTo(destination);
                        }
                    }
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    skipped.Add(full + " (" + ex.Message + ")");
                    Log.Warn("跳过 {0}: {1}", relative, ex.Message);
                }
            }

            string[] dirs;
            try
            {
                dirs = Directory.GetDirectories(current);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Log.Warn(ex, "读取子目录失败: {0}", current);
                dirs = new string[0];
            }

            Array.Sort(dirs, StringComparer.Ordinal);
            foreach (string dir in dirs)
            {
                AddFolderToArchive(archive, root, dir, baseName, flat, skipped);
            }
        }

        /// <summary>删掉残留的 .part 文件（失败只记日志，不盖住原来的异常）</summary>
        private static void TryDelete(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch (Exception ex)
            {
                Log.Warn(ex, "删除临时文件失败: {0}", path);
            }
        }

        /// <summary>清单字段的空白清理版本（null → 空串，两端去空白，与老工具一致）</summary>
        private static string Clean(string value)
        {
            return string.IsNullOrEmpty(value) ? string.Empty : value.Trim();
        }

        /// <summary>
        /// 复制一行清单（用于合并时避免互相污染）；null → 空行，所有字段 trim。
        /// 注意 <see cref="OrtReportStatus.Pending"/> 只作为空状态的兜底，不在这里补。
        /// </summary>
        private static OrtReportRow CloneRow(OrtReportRow source)
        {
            return new OrtReportRow
            {
                Model = Clean(source.Model),
                Folder = Clean(source.Folder),
                Sn = Clean(source.Sn),
                StartDate = Clean(source.StartDate),
                EndDate = Clean(source.EndDate),
                Zip = Clean(source.Zip),
                Status = Clean(source.Status),
                Note = Clean(source.Note),
                ReportName = Clean(source.ReportName),
                TestResult = Clean(source.TestResult)
            };
        }

        /// <summary>状态等级：已完成 3 &gt; 失败 2 &gt; 待上传 1 &gt; 空 0（未知状态按 0）</summary>
        private static int StatusRank(string status)
        {
            switch ((status ?? string.Empty).Trim())
            {
                case OrtReportStatus.Done:
                    return 3;
                case OrtReportStatus.Fail:
                    return 2;
                case OrtReportStatus.Pending:
                    return 1;
                default:
                    return 0;
            }
        }

        /// <summary>按扩展名读清单/已完成清单的原始记录（表头 → 值），读不出来抛异常由调用方决定怎么处理</summary>
        private static List<Dictionary<string, string>> ReadRawRecords(string path)
        {
            string extension = (Path.GetExtension(path) ?? string.Empty).ToLowerInvariant();
            if (extension == ".json")
            {
                return ReadJsonRecords(path);
            }

            if (extension == ".csv" || extension == ".txt")
            {
                return ReadCsvRecords(path);
            }

            if (extension == ".xlsx" || extension == ".xlsm" || extension == ".xls")
            {
                return ReadXlsxRecords(path);
            }

            return new List<Dictionary<string, string>>();
        }

        /// <summary>读 json 清单：{items:[...]} 或裸数组</summary>
        private static List<Dictionary<string, string>> ReadJsonRecords(string path)
        {
            var records = new List<Dictionary<string, string>>();
            string text = File.ReadAllText(path, Encoding.UTF8);
            JToken token = JToken.Parse(text);
            JToken items = token is JObject ? ((JObject)token)["items"] : token;
            if (!(items is JArray))
            {
                return records;
            }

            foreach (JToken item in (JArray)items)
            {
                var record = new Dictionary<string, string>(StringComparer.Ordinal);
                if (item is JObject)
                {
                    foreach (JProperty property in ((JObject)item).Properties())
                    {
                        if (property.Value == null || property.Value.Type == JTokenType.Null)
                        {
                            continue;
                        }

                        record[property.Name] = property.Value.Type == JTokenType.String
                            ? (string)property.Value
                            : property.Value.ToString();
                    }
                }

                records.Add(record);
            }

            return records;
        }

        /// <summary>读 csv 清单：UTF-8 BOM 容错，支持引号包裹与逗号、双引号转义</summary>
        private static List<Dictionary<string, string>> ReadCsvRecords(string path)
        {
            var records = new List<Dictionary<string, string>>();
            string text = File.ReadAllText(path, Encoding.UTF8);
            if (text.Length > 0 && text[0] == '\ufeff')
            {
                text = text.Substring(1);
            }

            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            if (lines.Length == 0)
            {
                return records;
            }

            List<string> headers = SplitCsvLine(lines[0]);
            for (int i = 1; i < lines.Length; i++)
            {
                if (lines[i].Trim().Length == 0)
                {
                    continue;
                }

                List<string> cells = SplitCsvLine(lines[i]);
                var record = new Dictionary<string, string>(StringComparer.Ordinal);
                for (int c = 0; c < headers.Count && c < cells.Count; c++)
                {
                    record[headers[c].Trim()] = cells[c];
                }

                records.Add(record);
            }

            return records;
        }

        /// <summary>拆一行 csv（按 RFC 4180：引号包裹里的逗号/换行不拆，"" 表示一个引号）</summary>
        private static List<string> SplitCsvLine(string line)
        {
            var cells = new List<string>();
            var buffer = new StringBuilder();
            bool inQuotes = false;
            for (int i = 0; i < line.Length; i++)
            {
                char ch = line[i];
                if (inQuotes)
                {
                    if (ch == '"')
                    {
                        if (i + 1 < line.Length && line[i + 1] == '"')
                        {
                            buffer.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        buffer.Append(ch);
                    }
                }
                else if (ch == '"')
                {
                    inQuotes = true;
                }
                else if (ch == ',')
                {
                    cells.Add(buffer.ToString());
                    buffer.Length = 0;
                }
                else
                {
                    buffer.Append(ch);
                }
            }

            cells.Add(buffer.ToString());
            return cells;
        }

        /// <summary>读 xlsx / xls 清单：第一张表首行当表头（xlsx 用 XSSF，老 .xls 用 HSSF）</summary>
        private static List<Dictionary<string, string>> ReadXlsxRecords(string path)
        {
            var records = new List<Dictionary<string, string>>();
            byte[] bytes = File.ReadAllBytes(path);

            IWorkbook workbook;
            try
            {
                workbook = new XSSFWorkbook(new MemoryStream(bytes));
            }
            catch (Exception ex)
            {
                Log.Debug(ex, "按 xlsx 打开失败，改用 xls 引擎: {0}", path);
                workbook = new HSSFWorkbook(new MemoryStream(bytes));
            }

            try
            {
                if (workbook.NumberOfSheets == 0)
                {
                    return records;
                }

                ISheet sheet = workbook.GetSheetAt(0);
                IRow header = sheet.GetRow(0);
                if (header == null)
                {
                    return records;
                }

                var headers = new List<string>();
                for (int c = 0; c < header.LastCellNum; c++)
                {
                    headers.Add((ReadCellText(header.GetCell(c)) ?? string.Empty).Trim());
                }

                int lastRow = sheet.LastRowNum;
                for (int r = 1; r <= lastRow; r++)
                {
                    IRow row = sheet.GetRow(r);
                    if (row == null)
                    {
                        continue;
                    }

                    var record = new Dictionary<string, string>(StringComparer.Ordinal);
                    bool hasValue = false;
                    for (int c = 0; c < headers.Count; c++)
                    {
                        string value = ReadCellText(row.GetCell(c));
                        if (!string.IsNullOrEmpty(value))
                        {
                            hasValue = true;
                        }

                        record[headers[c]] = value ?? string.Empty;
                    }

                    if (hasValue)
                    {
                        records.Add(record);
                    }
                }
            }
            finally
            {
                try
                {
                    workbook.Close();
                }
                catch (Exception ex)
                {
                    Log.Debug(ex, "关闭工作簿失败: {0}", path);
                }
            }

            return records;
        }

        /// <summary>把单元格读成文本：空返回 null；数字按整数/日期处理，避免 20260101 变成 20260101.0</summary>
        private static string ReadCellText(ICell cell)
        {
            if (cell == null)
            {
                return null;
            }

            switch (cell.CellType)
            {
                case CellType.Blank:
                    return null;
                case CellType.String:
                    return cell.StringCellValue ?? string.Empty;
                case CellType.Boolean:
                    return cell.BooleanCellValue ? "TRUE" : "FALSE";
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell))
                    {
                        try
                        {
                            DateTime? dateValue = cell.DateCellValue;
                            if (dateValue.HasValue)
                            {
                                return dateValue.Value.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
                            }
                        }
                        catch (Exception)
                        {
                            // 不是真正的日期值，退回按数字读
                        }
                    }

                    double number = cell.NumericCellValue;
                    if (Math.Abs(number - Math.Round(number)) < 1e-9)
                    {
                        return ((long)Math.Round(number)).ToString(CultureInfo.InvariantCulture);
                    }

                    return number.ToString("0.##########", CultureInfo.InvariantCulture);
                default:
                    return cell.ToString() ?? string.Empty;
            }
        }

        /// <summary>
        /// 「20260101」→ 20260101，其它原样返回（写 xlsx 时日期列用数字，不报文本警告）。
        /// 返回 long 表示要按数字写，返回 string 表示按文本写。
        /// </summary>
        private static object AsNumber(string text)
        {
            string value = (text ?? string.Empty).Trim();
            if (value.Length == 0)
            {
                return string.Empty;
            }

            long parsed;
            if (value.All(char.IsDigit) && long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out parsed))
            {
                return parsed;
            }

            return value;
        }

        /// <summary>写一个文本单元格（null → 空串）</summary>
        private static void SetTextCell(IRow row, int index, string value)
        {
            row.CreateCell(index).SetCellValue(value ?? string.Empty);
        }

        /// <summary>写日期列：纯数字按数值写并套 0 格式，否则按文本写</summary>
        private static void SetDateCell(IRow row, int index, string value, ICellStyle numberStyle)
        {
            object converted = AsNumber(value);
            ICell cell = row.CreateCell(index);
            if (converted is long)
            {
                cell.SetCellValue((double)(long)converted);
            }
            else
            {
                cell.SetCellValue(converted as string ?? string.Empty);
            }

            cell.CellStyle = numberStyle;
        }

        /// <summary>csv 字段转义：含逗号/引号/换行时加引号，内部引号翻倍</summary>
        private static string EscapeCsv(string value)
        {
            string text = value ?? string.Empty;
            bool needQuote = text.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0;
            if (!needQuote)
            {
                return text;
            }

            return "\"" + text.Replace("\"", "\"\"") + "\"";
        }
    }
}
