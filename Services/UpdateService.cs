using Newtonsoft.Json.Linq;
using NLog;
using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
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

                string source = Path.Combine(PublishDirectory, packageName);
                stageRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "ORT实验室管理系统", "update", Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(stageRoot);
                string localZip = Path.Combine(stageRoot, packageName);
                await Task.Run(() => File.Copy(source, localZip, true)).ConfigureAwait(true);
                if (expectedSize <= 0 || new FileInfo(localZip).Length != expectedSize)
                    throw new InvalidDataException("更新包大小与清单不一致，文件可能尚未复制完成。");
                string actualHash = await Task.Run(() => ComputeSha256(localZip)).ConfigureAwait(true);
                if (!string.Equals(actualHash, sha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("下载的更新包校验失败，文件可能尚未复制完成。");

                MessageBoxResult answer = MessageBox.Show(owner,
                    $"发现新版本：{Format(remote)}\n目前版本：{Format(current)}\n\n已下载并校验更新包。请先保存正在编辑的内容。\n现在关闭程序并安装更新吗？完成后会提示是否重启。",
                    "发现更新", MessageBoxButton.YesNo, MessageBoxImage.Information);
                if (answer != MessageBoxResult.Yes)
                {
                    TryDeleteDirectory(stageRoot);
                    return false;
                }
                accepted = true;

                string installed = Path.GetFullPath(AppDomain.CurrentDomain.BaseDirectory);
                if (string.Equals(installed.TrimEnd('\\'), Path.GetPathRoot(installed).TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("请将程序放在独立的程序文件夹内，不能直接安装在磁盘根目录。");
                if (installed.StartsWith("\\\\", StringComparison.Ordinal))
                    throw new InvalidOperationException("自动更新只支持安装在本机磁盘的程序副本；当前程序位于 UNC 共享路径，请先复制到本机文件夹。");
                DriveInfo drive = new(Path.GetPathRoot(installed));
                if (drive.DriveType == DriveType.Network)
                    throw new InvalidOperationException("自动更新只支持本机磁盘上的程序副本；当前程序位于映射网络磁盘，避免更新时影响其他电脑，请先复制到本机文件夹。");
                installed = installed.TrimEnd('\\');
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
                        + " -ExeName " + Quote(Path.GetFileName(Assembly.GetEntryAssembly()?.Location ?? "ORT实验室管理系统.exe"))
                        + " -ExpectedVersion " + Quote(Format(remote))
                        + " -ExpectedHash " + Quote(sha256),
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    WorkingDirectory = stageRoot
                };
                Process.Start(start);
                helperStarted = true;
                Logger.Info($"已准备更新：{Format(current)} → {Format(remote)}，更新包 SHA-256 校验通过");
                Application.Current?.Shutdown();
                return true;
            }
            catch (Exception ex)
            {
                Logger.Warn(ex, "检查共享目录更新失败");
                if (manual || accepted) Show(owner, "检查更新失败：\n" + ex.Message, "检查更新", MessageBoxImage.Warning);
                return false;
            }
            finally
            {
                if (!helperStarted && stageRoot != null) TryDeleteDirectory(stageRoot);
            }
        }

        private static void Show(Window owner, string text, string title, MessageBoxImage icon)
        {
            if (owner != null) MessageBox.Show(owner, text, title, MessageBoxButton.OK, icon);
            else MessageBox.Show(text, title, MessageBoxButton.OK, icon);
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
