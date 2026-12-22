using System;
using System.IO;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 检查完成情况窗口里「报告文件」超链接用：把检查结果里只记录的「报告文件名」还原成实际文件路径。
    /// 报告文件通常在报告文件夹的 Report 子目录（不区分大小写）；也兼容直接放在报告文件夹、或给了绝对路径的情况。
    /// </summary>
    public static class OrtReportFileLocator
    {
        public static string Resolve(string reportFolder, string reportFile)
        {
            string file = (reportFile ?? "").Trim();
            if (file.Length == 0)
            {
                return null;
            }
            try
            {
                if (Path.IsPathRooted(file))
                {
                    return File.Exists(file) ? file : null;
                }
                string folder = (reportFolder ?? "").Trim();
                if (folder.Length == 0 || !Directory.Exists(folder))
                {
                    return null;
                }
                string direct = Path.Combine(folder, file);
                if (File.Exists(direct))
                {
                    return direct;
                }
                foreach (string dir in Directory.GetDirectories(folder))
                {
                    if (string.Equals(Path.GetFileName(dir).Trim(), "report", StringComparison.OrdinalIgnoreCase))
                    {
                        string inReport = Path.Combine(dir, file);
                        if (File.Exists(inReport))
                        {
                            return inReport;
                        }
                    }
                }
                // 老报告的子目录名称可能不规范：按文件名在整个报告文件夹下兜底找一次
                string name = Path.GetFileName(file);
                if (!string.IsNullOrWhiteSpace(name))
                {
                    foreach (string found in Directory.EnumerateFiles(folder, name, SearchOption.AllDirectories))
                    {
                        return found;
                    }
                }
            }
            catch
            {
                // 路径非法/文件夹没权限：交由调用方提示找不到文件
            }
            return null;
        }
    }
}
