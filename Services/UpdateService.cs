using Newtonsoft.Json.Linq;
using NLog;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;

namespace ORT一键报告.Services
{
    /// <summary>从共享发布目录下载并校验更新包，退出后交给本机更新器覆盖程序文件。</summary>
    public static class UpdateService
    {
        public const string PublishDirectory = @"\\bnt56\品保部\ORT實驗資料\21. ORT Programs\7. ORTSYS";
        private const string ManifestName = "latest.json";
        private const string PackagePrefix = "ORT实验室管理系统_";
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private static readonly object Gate = new();
        private static Task<bool> _runningCheck;

        public static Task<bool> CheckAndPromptAsync(Window owner, bool manual)
        {
            lock (Gate)
            {
                if (_runningCheck != null && !_runningCheck.IsCompleted) return _runningCheck;
                _runningCheck = CheckCoreAsync(owner, manual);
                return _runningCheck;
            }
        }

        private static async Task<bool> CheckCoreAsync(Window owner, bool manual)
        {
            string stageRoot = null;
            bool helperStarted = false;
            bool accepted = false;
            WindowUpdateProgress progressWindow = null;
            bool ownerWasEnabled = true;
            try
            {
                string manifestPath = Path.Combine(PublishDirectory, ManifestName);
                if (!await Task.Run(() => File.Exists(manifestPath)).ConfigureAwait(true))
                {
                    if (manual) Show(owner, "共享发布目录中没有可用的更新清单。", "检查更新", MessageBoxImage.Warning);
                    return false;
                }
                string json = await Task.Run(() => File.ReadAllText(manifestPath)).ConfigureAwait(true);
                JObject manifest = JObject.Parse(json);
                if ((int?)manifest["schema"] != 1) throw new InvalidDataException("更新清单格式不受支持。");
                string versionText = (string)manifest["version"];
                string packageName = (string)manifest["file"];
                string sha256 = ((string)manifest["sha256"] ?? "").Trim();
                long expectedSize = (long?)manifest["size"] ?? 0;
                if (!Version.TryParse(versionText, out Version remote) || remote.Build < 0 || remote.Revision < 0)
                    throw new InvalidDataException("清单中的版本号不是四段数字。");
                if (string.IsNullOrWhiteSpace(packageName) || Path.GetFileName(packageName) != packageName
                    || !packageName.StartsWith(PackagePrefix, StringComparison.OrdinalIgnoreCase)
                    || !packageName.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("清单中的更新包文件名无效。");
                if (sha256.Length != 64 || sha256.Any(c => !Uri.IsHexDigit(c))) throw new InvalidDataException("清单中的 SHA-256 无效。");
                string packageVersionText = Path.GetFileNameWithoutExtension(packageName).Substring(PackagePrefix.Length).Split('_')[0];
                if (!string.Equals(packageVersionText, Format(remote), StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("更新包文件名与清单版本不一致。");

                Version current = Assembly.GetEntryAssembly()?.GetName().Version ?? new Version(0, 0, 0, 0);
                if (remote <= current)
                {
                    if (manual) Show(owner, $"目前已是最新版本（{Format(current)}）。", "检查更新", MessageBoxImage.Information);
                    return false;
                }

                // 先检查安装环境，再询问是否更新；避免用户同意后又因安装位置不支持而白下载。
                string installed = ResolveLocalInstallDirectory();
                string exeName = Path.GetFileName(Assembly.GetEntryAssembly()?.Location ?? "ORT实验室管理系统.exe");

                // 关键：在下载之前先问清楚。用户点「否」时不会创建下载目录、不会复制更新包。
                string prompt = $"发现新版本：{Format(remote)}\n目前版本：{Format(current)}\n更新包大小：{FormatBytes(expectedSize)}（{expectedSize:N0} 字节）\n\n"
                    + "是否现在下载并更新？\n下载、校验和解压完成后会自动关闭程序并安装更新；安装完成后会再询问是否立即重启。\n"
                    + "请先保存正在编辑的内容。";
                MessageBoxResult answer = MessageBox.Show(owner, prompt, "发现更新", MessageBoxButton.YesNo,
                    MessageBoxImage.Question, MessageBoxResult.No);
                if (answer != MessageBoxResult.Yes)
                {
                    return false;
                }
                accepted = true;

                string source = Path.Combine(PublishDirectory, packageName);
                stageRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "ORT实验室管理系统", "update", Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(stageRoot);
                string localZip = Path.Combine(stageRoot, packageName);
                string preparedDir = Path.Combine(stageRoot, "prepared");

                progressWindow = new WindowUpdateProgress(Format(current), Format(remote)) { Owner = owner };
                if (owner != null)
                {
                    ownerWasEnabled = owner.IsEnabled;
                    owner.IsEnabled = false;
                }
                progressWindow.Show();
                IProgress<UpdateProgressInfo> progress = new Progress<UpdateProgressInfo>(info => progressWindow.Apply(info));
                progress.Report(new UpdateProgressInfo
                {
                    Status = "正在下载更新包…",
                    DownloadPercent = 0,
                    DownloadText = "0%　" + FormatBytes(expectedSize),
                    ExtractPercent = 0,
                    ExtractText = "等待下载完成…",
                });
                await Task.Yield();

                await DownloadFileAsync(source, localZip, expectedSize, progress).ConfigureAwait(true);
                if (expectedSize <= 0 || new FileInfo(localZip).Length != expectedSize)
                    throw new InvalidDataException("更新包大小与清单不一致，文件可能尚未复制完成。");

                progress.Report(new UpdateProgressInfo
                {
                    Status = "下载完成，正在校验更新包…",
                    DownloadPercent = 100,
                    DownloadText = FormatBytes(expectedSize) + " / " + FormatBytes(expectedSize) + "（100%）",
                });
                string actualHash = await Task.Run(() => ComputeSha256(localZip)).ConfigureAwait(true);
                if (!string.Equals(actualHash, sha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("下载的更新包校验失败，文件可能尚未复制完成。");

                progress.Report(new UpdateProgressInfo
                {
                    Status = "校验通过，正在解压更新包…",
                    ExtractPercent = 0,
                    ExtractText = "准备解压…",
                });
                await ExtractPreparedAsync(localZip, preparedDir, exeName, Format(remote), progress).ConfigureAwait(true);
                progress.Report(new UpdateProgressInfo
                {
                    Status = "更新包解压完成，正在准备安装更新…",
                    ExtractPercent = 100,
                    ExtractText = "解压完成（100%）",
                });

                // 独立更新器仍从 zip 中取；安装时直接使用刚解压并核对过版本的 prepared 目录，
                // 不再让后台 PowerShell 重新解压一遍（进度条反映的就是实际解压过程）。
                string installedUpdater = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "ORT实验室管理系统", "updater", "apply-update.ps1");
                Directory.CreateDirectory(Path.GetDirectoryName(installedUpdater));
                ExtractUpdater(localZip, installedUpdater);

                ProcessStartInfo start = new()
                {
                    FileName = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe"),
                    Arguments = "-NoProfile -Sta -ExecutionPolicy Bypass -File " + Quote(installedUpdater)
                        + " -ProcessId " + Process.GetCurrentProcess().Id
                        + " -ZipPath " + Quote(localZip)
                        + " -InstallDir " + Quote(installed)
                        + " -ExeName " + Quote(exeName)
                        + " -ExpectedVersion " + Quote(Format(remote))
                        + " -ExpectedHash " + Quote(sha256)
                        + " -PreparedDir " + Quote(preparedDir),
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    WorkingDirectory = stageRoot
                };
                Process.Start(start);
                helperStarted = true;
                Logger.Info($"已准备更新：{Format(current)} → {Format(remote)}，更新包 SHA-256 校验通过，已解压到 {preparedDir}");
                if (owner != null)
                {
                    owner.IsEnabled = ownerWasEnabled;
                }
                progressWindow.CloseForUpdate();
                progressWindow = null;
                Application.Current?.Shutdown();
                return true;
            }
            catch (Exception ex)
            {
                Logger.Warn(ex, "检查共享目录更新失败");
                if (progressWindow != null)
                {
                    if (owner != null && !helperStarted)
                    {
                        owner.IsEnabled = ownerWasEnabled;
                    }
                    progressWindow.CloseForUpdate();
                    progressWindow = null;
                }
                if (manual || accepted) Show(owner, (accepted ? "更新失败：\n" : "检查更新失败：\n") + ex.Message,
                    "检查更新", MessageBoxImage.Warning);
                return false;
            }
            finally
            {
                if (progressWindow != null)
                {
                    if (owner != null && !helperStarted)
                    {
                        owner.IsEnabled = ownerWasEnabled;
                    }
                    progressWindow.CloseForUpdate();
                }
                if (!helperStarted && stageRoot != null) TryDeleteDirectory(stageRoot);
            }
        }

        private static string ResolveLocalInstallDirectory()
        {
            string installed = Path.GetFullPath(AppDomain.CurrentDomain.BaseDirectory);
            if (string.Equals(installed.TrimEnd('\\'), Path.GetPathRoot(installed).TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请将程序放在独立的程序文件夹内，不能直接安装在磁盘根目录。");
            if (installed.StartsWith("\\\\", StringComparison.Ordinal))
                throw new InvalidOperationException("自动更新只支持安装在本机磁盘的程序副本；当前程序位于 UNC 共享路径，请先复制到本机文件夹。");
            DriveInfo drive = new(Path.GetPathRoot(installed));
            if (drive.DriveType == DriveType.Network)
                throw new InvalidOperationException("自动更新只支持本机磁盘上的程序副本；当前程序位于映射网络磁盘，避免更新时影响其他电脑，请先复制到本机文件夹。");
            return installed.TrimEnd('\\');
        }

        private static Task DownloadFileAsync(string source, string destination, long expectedSize,
            IProgress<UpdateProgressInfo> progress)
        {
            return Task.Run(() =>
            {
                using FileStream input = new(source, FileMode.Open, FileAccess.Read, FileShare.Read);
                using FileStream output = new(destination, FileMode.Create, FileAccess.Write, FileShare.None);
                byte[] buffer = new byte[128 * 1024];
                long total = expectedSize > 0 ? expectedSize : input.Length;
                long done = 0;
                long lastReported = -1;
                int read;
                while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
                {
                    output.Write(buffer, 0, read);
                    done += read;
                    if (done - lastReported >= 64 * 1024 || done >= total)
                    {
                        lastReported = done;
                        ReportDownload(progress, done, total);
                    }
                }
                output.Flush();
                if (done != total)
                {
                    ReportDownload(progress, done, total);
                }
            });
        }

        private static void ReportDownload(IProgress<UpdateProgressInfo> progress, long done, long total)
        {
            double percent = total > 0 ? Math.Min(100.0, done * 100.0 / total) : 0;
            progress?.Report(new UpdateProgressInfo
            {
                DownloadPercent = percent,
                DownloadText = FormatBytes(done) + " / " + FormatBytes(total) + "（" + percent.ToString("0.0") + "%）",
            });
        }

        /// <summary>
        /// 按更新器同样的路径/白名单规则，把更新包解压到 stage\prepared（去掉 zip 顶层目录，保留相对路径），
        /// 并报告解压进度；完成后核对主程序版本与清单一致。任何异常都会由调用方清理整个 stageRoot。
        /// </summary>
        private static Task ExtractPreparedAsync(string zipPath, string preparedDir, string exeName,
            string expectedVersion, IProgress<UpdateProgressInfo> progress)
        {
            return Task.Run(() =>
            {
                Directory.CreateDirectory(preparedDir);
                string preparedRoot = preparedDir.TrimEnd('\\') + "\\";
                using ZipArchive archive = ZipFile.OpenRead(zipPath);
                if (archive.Entries.Count > 20000) throw new InvalidDataException("更新包内文件数量过多。");
                string root = null;
                long total = 0;
                HashSet<string> seen = new(StringComparer.OrdinalIgnoreCase);
                List<(ZipArchiveEntry Entry, string Relative)> files = new();
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    string name = entry.FullName.Replace('/', '\\');
                    string[] parts = name.Split('\\');
                    if (name.StartsWith("\\") || name.IndexOf(':') >= 0
                        || parts.Any(p => p == "." || p == "..") || parts.Length < 2)
                        throw new InvalidDataException("更新包路径无效：" + name);
                    if (root == null)
                    {
                        root = parts[0];
                    }
                    else if (!string.Equals(root, parts[0], StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidDataException("更新包必须只有一个顶层目录。");
                    }
                    if (name.EndsWith("\\"))
                    {
                        continue;   // 目录项
                    }
                    string relative = name.Substring(root.Length + 1);
                    if (!IsAllowedUpdateRelativePath(relative))
                        throw new InvalidDataException("更新包包含不允许的文件：" + relative);
                    if (!seen.Add(relative))
                        throw new InvalidDataException("更新包包含重复文件：" + relative);
                    string dest = Path.GetFullPath(Path.Combine(preparedDir, relative));
                    if (!dest.StartsWith(preparedRoot, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("更新包路径越界：" + relative);
                    total += entry.Length;
                    if (total > 2L * 1024 * 1024 * 1024) throw new InvalidDataException("更新包解压后过大。");
                    files.Add((entry, relative));
                }

                long done = 0;
                int filesDone = 0;
                foreach ((ZipArchiveEntry entry, string relative) in files)
                {
                    string dest = Path.GetFullPath(Path.Combine(preparedDir, relative));
                    string parent = Path.GetDirectoryName(dest);
                    if (!string.IsNullOrEmpty(parent)) Directory.CreateDirectory(parent);
                    using (Stream input = entry.Open())
                    using (FileStream output = new(dest, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        byte[] buffer = new byte[128 * 1024];
                        int read;
                        while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
                        {
                            output.Write(buffer, 0, read);
                            done += read;
                            ReportExtract(progress, done, total, filesDone, files.Count);
                        }
                    }
                    filesDone++;
                    ReportExtract(progress, done, total, filesDone, files.Count);
                }

                string exePath = Path.Combine(preparedDir, exeName);
                if (!File.Exists(exePath)) throw new InvalidDataException("更新包中找不到主程序。");
                string stagedVersion = FileVersionInfo.GetVersionInfo(exePath).FileVersion;
                if (!string.Equals(stagedVersion, expectedVersion, StringComparison.Ordinal))
                    throw new InvalidDataException($"更新包主程序版本（{stagedVersion}）与清单版本不一致。");
            });
        }

        private static void ReportExtract(IProgress<UpdateProgressInfo> progress, long done, long total,
            int filesDone, int totalFiles)
        {
            double percent = total > 0 ? Math.Min(100.0, done * 100.0 / total) : 0;
            progress?.Report(new UpdateProgressInfo
            {
                ExtractPercent = percent,
                ExtractText = FormatBytes(done) + " / " + FormatBytes(total)
                    + "（" + percent.ToString("0.0") + "%）　" + filesDone + " / " + totalFiles + " 个文件",
            });
        }

        /// <summary>与 tools/apply-update.ps1 的 Test-ProgramFile 保持一致：只允许程序文件与指定子目录。</summary>
        private static bool IsAllowedUpdateRelativePath(string relative)
        {
            string[] parts = relative.Split('\\');
            if (parts.Length > 1)
            {
                string top = parts[0];
                if (top != "Templates" && top != "SapBridge" && top != "x64" && top != "x86"
                    && top != "en" && top != "zh-CN" && top != "zh-TW" && top != "runtimes")
                    return false;
                if (Regex.IsMatch(relative, @"\.(db|sqlite|pfx|log)(-|$)", RegexOptions.IgnoreCase)) return false;
                if (Regex.IsMatch(relative, @"(^|[\\/])(Data|logs|Backups)([\\/]|$)", RegexOptions.IgnoreCase)) return false;
                return true;
            }
            return Regex.IsMatch(relative, @"\.(exe|dll)$|\.exe\.config$", RegexOptions.IgnoreCase)
                || relative == "NLog.config" || relative == "apply-update.ps1" || relative == "更新日志.md";
        }

        private static void Show(Window owner, string text, string title, MessageBoxImage icon)
        {
            if (owner != null) MessageBox.Show(owner, text, title, MessageBoxButton.OK, icon);
            else MessageBox.Show(text, title, MessageBoxButton.OK, icon);
        }

        private static string FormatBytes(long bytes)
        {
            if (bytes <= 0) return "0 B";
            if (bytes < 1024) return bytes + " B";
            if (bytes < 1024 * 1024) return (bytes / 1024.0).ToString("0.0") + " KB";
            return (bytes / (1024.0 * 1024.0)).ToString("0.00") + " MB";
        }

        private static string ComputeSha256(string path)
        {
            using SHA256 sha = SHA256.Create();
            using FileStream input = File.OpenRead(path);
            return BitConverter.ToString(sha.ComputeHash(input)).Replace("-", "");
        }

        private static void ExtractUpdater(string zipPath, string target)
        {
            using ZipArchive archive = ZipFile.OpenRead(zipPath);
            ZipArchiveEntry entry = archive.Entries.FirstOrDefault(e =>
                string.Equals(Path.GetFileName(e.FullName), "apply-update.ps1", StringComparison.OrdinalIgnoreCase));
            if (entry == null) throw new InvalidDataException("更新包中找不到独立更新器。");
            string temp = target + ".tmp";
            using (Stream source = entry.Open())
            using (FileStream destination = File.Create(temp)) source.CopyTo(destination);
            File.Copy(temp, target, true);
            File.Delete(temp);
        }

        private static string Format(Version version) => version.ToString(4);
        private static string Quote(string value) => "\"" + (value ?? "").Replace("\"", "\\\"") + "\"";
        private static void TryDeleteDirectory(string path) { try { if (Directory.Exists(path)) Directory.Delete(path, true); } catch { } }
    }
}
