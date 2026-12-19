using Newtonsoft.Json;
using NLog;
using ORT一键报告.Models;
using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace ORT一键报告.Services.Sap
{
    /// <summary>
    /// SAP和BAP 个人数据库账号凭据的读写与加解密（每人一份，靠 Windows 用户隔离）。
    /// 查表/写表用的共用账号在 <see cref="SapAdminCredentialStore"/> 里，由管理员配置。
    /// 文件：%LocalAppData%\ORT实验室管理系统\sap.json（与登录 cookie 同一个目录，互不覆盖）；
    /// 改名前的旧文件 mes.json、sim44.json 仍会依序兜底读取，下次保存时自动写到新文件。
    /// 加密：DPAPI CurrentUser —— 换 Windows 用户、拷到别的电脑都解不开，正是我们要的。
    /// </summary>
    public static class SapCredentialStore
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private static readonly object Gate = new();

        /// <summary>公司要求：密码每 90 天变更一次</summary>
        public const int PasswordValidDays = 90;

        private static readonly string AppFolderName =
            Attribute.GetCustomAttribute(typeof(SapCredentialStore).Assembly,
                typeof(System.Reflection.AssemblyProductAttribute)) is System.Reflection.AssemblyProductAttribute p
                && !string.IsNullOrWhiteSpace(p.Product)
                ? p.Product
                : typeof(SapCredentialStore).Assembly.GetName().Name;

        private static string FolderPath => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), AppFolderName);

        /// <summary>凭据文件路径</summary>
        public static string FilePath => Path.Combine(FolderPath, "sap.json");

        /// <summary>改名前的旧文件（上一版 mes.json、更早的 sim44.json；读不到 sap.json 时依序兜底）</summary>
        private static string[] LegacyFilePaths => new[]
        {
            Path.Combine(FolderPath, "mes.json"),
            Path.Combine(FolderPath, "sim44.json"),
        };

        /// <summary>读取时优先新的 sap.json，没有再依序找旧文件</summary>
        private static string ResolveReadPath()
        {
            if (File.Exists(FilePath))
            {
                return FilePath;
            }
            foreach (string legacy in LegacyFilePaths)
            {
                if (File.Exists(legacy))
                {
                    return legacy;
                }
            }
            return null;
        }

        /// <summary>读取凭据（不存在或读坏都返回 null）</summary>
        public static SapCredential Read()
        {
            lock (Gate)
            {
                try
                {
                    string path = ResolveReadPath();
                    if (path == null)
                    {
                        return null;
                    }
                    string text = File.ReadAllText(path);
                    return string.IsNullOrWhiteSpace(text)
                        ? null
                        : JsonConvert.DeserializeObject<SapCredential>(text);
                }
                catch (Exception ex)
                {
                    Logger.Warn($"读取 SAP和BAP 凭据失败（按无凭据处理）：{ex.Message}");
                    return null;
                }
            }
        }

        /// <summary>保存凭据（密码在这里加密）</summary>
        public static void Save(string username, string plainPassword, DateTime? lastChangedAt, DateTime? lastLoginAt)
        {
            lock (Gate)
            {
                try
                {
                    SapCredential existing = ReadNoLock();
                    SapCredential cred = new()
                    {
                        Username = username,
                        PasswordEnc = string.IsNullOrEmpty(plainPassword) ? existing?.PasswordEnc : Encrypt(plainPassword),
                        LastChangedAt = lastChangedAt ?? existing?.LastChangedAt,
                        LastLoginAt = lastLoginAt ?? existing?.LastLoginAt,
                    };
                    WriteNoLock(cred);
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "保存 SAP和BAP 凭据失败");
                }
            }
        }

        /// <summary>只更新「上次登录时间」（不动密码）</summary>
        public static void Touch(string username, DateTime lastLoginAt)
        {
            lock (Gate)
            {
                SapCredential cred = ReadNoLock();
                if (cred == null || !string.Equals(cred.Username, username, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }
                cred.LastLoginAt = lastLoginAt;
                WriteNoLock(cred);
            }
        }

        /// <summary>记录改密成功后的时间（90 天从这里重新算）</summary>
        public static void MarkPasswordChanged(string username, string newPassword, DateTime changedAt)
        {
            lock (Gate)
            {
                SapCredential cred = ReadNoLock() ?? new SapCredential();
                cred.Username = username;
                cred.PasswordEnc = Encrypt(newPassword);
                cred.LastChangedAt = changedAt;
                cred.LastLoginAt = DateTime.Now;
                WriteNoLock(cred);
            }
        }

        /// <summary>清除凭据（忘记密码/换账号时）</summary>
        public static void Clear()
        {
            lock (Gate)
            {
                try
                {
                    foreach (string path in new[] { FilePath }.Concat(LegacyFilePaths))
                    {
                        if (File.Exists(path))
                        {
                            File.Delete(path);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Logger.Warn($"删除 SAP和BAP 凭据失败：{ex.Message}");
                }
            }
        }

        /// <summary>解密密码；失败返回 null（换机器/换 Windows 用户就是这种情况）</summary>
        public static string DecryptPassword(string passwordEnc)
        {
            if (string.IsNullOrWhiteSpace(passwordEnc))
            {
                return null;
            }
            try
            {
                byte[] cipher = Convert.FromBase64String(passwordEnc);
                byte[] plain = ProtectedData.Unprotect(cipher, null, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(plain);
            }
            catch (Exception ex)
            {
                Logger.Warn($"解密 SAP和BAP 密码失败（可能换了 Windows 用户或电脑）：{ex.Message}");
                return null;
            }
        }

        /// <summary>90 天到期的计算：返回剩余天数（负数表示已经超期）</summary>
        public static int? DaysUntilExpiry(DateTime? lastChangedAt)
        {
            if (lastChangedAt == null)
            {
                return null;
            }
            return PasswordValidDays - (int)(DateTime.Today - lastChangedAt.Value.Date).TotalDays;
        }

        private static string Encrypt(string plain)
        {
            byte[] plainBytes = Encoding.UTF8.GetBytes(plain ?? "");
            byte[] cipher = ProtectedData.Protect(plainBytes, null, DataProtectionScope.CurrentUser);
            return Convert.ToBase64String(cipher);
        }

        private static SapCredential ReadNoLock()
        {
            try
            {
                string path = ResolveReadPath();
                if (path == null)
                {
                    return null;
                }
                string text = File.ReadAllText(path);
                return string.IsNullOrWhiteSpace(text) ? null : JsonConvert.DeserializeObject<SapCredential>(text);
            }
            catch
            {
                return null;
            }
        }

        private static void WriteNoLock(SapCredential cred)
        {
            string dir = Path.GetDirectoryName(FilePath);
            if (!string.IsNullOrEmpty(dir))
            {
                Directory.CreateDirectory(dir);
            }
            File.WriteAllText(FilePath, JsonConvert.SerializeObject(cred, Formatting.Indented));
        }
    }
}
