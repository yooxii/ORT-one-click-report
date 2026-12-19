using Newtonsoft.Json;
using NLog;
using ORT一键报告.Models;
using System;
using System.IO;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;

namespace ORT一键报告.Services.Sap
{
    /// <summary>
    /// SAP和BAP「读写共用账号」的唯一存储：本机所有 Windows 用户共用，只有管理员能改。
    ///
    /// 位置：%ProgramData%\ORT实验室管理系统\sap-admin.json（上一版的 mes-admin.json 仍会兜底读取）
    /// 目录/文件 ACL：Administrators、SYSTEM 完全控制；Users 只读。
    /// 密码：DPAPI LocalMachine 加密——同一台电脑上普通用户通过本程序也能使用这个共用账号，
    /// 配置文件不含明文密码；管理员更换后立即对本机所有用户生效。
    ///
    /// 这里的“管理员”指以管理员身份运行（已提升权限）的 Windows 账户，
    /// 不是本程序里的管理员角色。普通用户点「管理员配置共用账号…」会触发 UAC。
    /// </summary>
    public static class SapAdminCredentialStore
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private static readonly object Gate = new();
        private const string FileName = "sap-admin.json";
        private const string LegacyFileName = "mes-admin.json";

        private static readonly string AppFolderName =
            Attribute.GetCustomAttribute(typeof(SapAdminCredentialStore).Assembly,
                typeof(System.Reflection.AssemblyProductAttribute)) is System.Reflection.AssemblyProductAttribute p
                && !string.IsNullOrWhiteSpace(p.Product)
                ? p.Product
                : typeof(SapAdminCredentialStore).Assembly.GetName().Name;

        /// <summary>所有用户共用配置的目录（管理员可写，普通用户只读）</summary>
        public static string DirectoryPath => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), AppFolderName);

        /// <summary>管理员配置的共用账号文件</summary>
        public static string FilePath => Path.Combine(DirectoryPath, FileName);

        /// <summary>改名前的旧文件（读不到 sap-admin.json 时兜底）</summary>
        private static string LegacyFilePath => Path.Combine(DirectoryPath, LegacyFileName);

        /// <summary>读取时优先新的 sap-admin.json，没有再找旧的 mes-admin.json</summary>
        private static string ResolveReadPath()
        {
            if (File.Exists(FilePath))
            {
                return FilePath;
            }
            return File.Exists(LegacyFilePath) ? LegacyFilePath : null;
        }

        /// <summary>当前进程是否以提升权限的管理员身份运行</summary>
        public static bool IsElevatedAdministrator()
        {
            try
            {
                using WindowsIdentity identity = WindowsIdentity.GetCurrent();
                return new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator);
            }
            catch (Exception ex)
            {
                Logger.Warn($"检查管理员身份失败：{ex.Message}");
                return false;
            }
        }

        /// <summary>读取管理员配置的共用账号；未配置/读不到/读坏返回 null（不会抛异常）</summary>
        public static SapAdminCredential Read()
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
                        : JsonConvert.DeserializeObject<SapAdminCredential>(text);
                }
                catch (Exception ex)
                {
                    Logger.Warn($"读取管理员共用账号配置失败（按未配置处理）：{ex.Message}");
                    return null;
                }
            }
        }

        /// <summary>
        /// 管理员保存/更换共用账号。plainPassword 为空表示沿用已保存的密码（仅限账号没变）；
        /// 首次配置或更换账号必须输入密码。调用前必须是提升权限的管理员。
        /// </summary>
        public static void Save(string businessUser, string plainPassword)
        {
            lock (Gate)
            {
                if (!IsElevatedAdministrator())
                {
                    throw new UnauthorizedAccessException("共用账号只能由管理员配置（需要以管理员身份运行）。");
                }
                string user = (businessUser ?? "").Trim();
                if (string.IsNullOrEmpty(user))
                {
                    throw new ArgumentException("请填写共用账号。");
                }
                SapAdminCredential existing = ReadNoLock();
                string encrypted;
                if (!string.IsNullOrEmpty(plainPassword))
                {
                    encrypted = EncryptForMachine(plainPassword);
                }
                else if (existing != null
                         && string.Equals(existing.BusinessUser?.Trim(), user, StringComparison.OrdinalIgnoreCase)
                         && !string.IsNullOrEmpty(existing.BusinessPasswordEnc))
                {
                    encrypted = existing.BusinessPasswordEnc;
                }
                else
                {
                    throw new ArgumentException("首次配置或更换共用账号时必须输入密码。");
                }
                string verify;
                try
                {
                    verify = DecryptForMachine(encrypted);
                }
                catch (CryptographicException)
                {
                    verify = null;
                }
                if (string.IsNullOrEmpty(verify))
                {
                    throw new InvalidOperationException("已保存的共用账号密码无法读取，请重新输入密码。");
                }
                SapAdminCredential cred = new()
                {
                    BusinessUser = user,
                    BusinessPasswordEnc = encrypted,
                    SavedAt = DateTime.Now,
                    SavedBy = Environment.UserName,
                };
                WriteNoLock(cred);
                Logger.Info($"SAP和BAP 管理员共用账号已保存：{user}（{cred.SavedAt:yyyy-MM-dd HH:mm:ss}）");
            }
        }

        /// <summary>解密管理员配置的共用账号密码；失败返回 null</summary>
        public static string DecryptPassword(string passwordEnc)
        {
            try
            {
                return DecryptForMachine(passwordEnc);
            }
            catch (Exception ex)
            {
                Logger.Warn($"解密共用账号密码失败（可能换了电脑）：{ex.Message}");
                return null;
            }
        }

        private static string EncryptForMachine(string plain)
        {
            byte[] plainBytes = Encoding.UTF8.GetBytes(plain ?? "");
            byte[] cipher = ProtectedData.Protect(plainBytes, null, DataProtectionScope.LocalMachine);
            return Convert.ToBase64String(cipher);
        }

        private static string DecryptForMachine(string passwordEnc)
        {
            if (string.IsNullOrWhiteSpace(passwordEnc))
            {
                return null;
            }
            byte[] cipher = Convert.FromBase64String(passwordEnc);
            byte[] plain = ProtectedData.Unprotect(cipher, null, DataProtectionScope.LocalMachine);
            return Encoding.UTF8.GetString(plain);
        }

        private static SapAdminCredential ReadNoLock()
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
                    : JsonConvert.DeserializeObject<SapAdminCredential>(text);
            }
            catch
            {
                return null;
            }
        }

        private static void WriteNoLock(SapAdminCredential cred)
        {
            Directory.CreateDirectory(DirectoryPath);
            ApplyDirectoryAcl();
            File.WriteAllText(FilePath, JsonConvert.SerializeObject(cred, Formatting.Indented));
            ApplyFileAcl();
        }

        /// <summary>
        /// 目录只允许管理员和系统修改，普通用户只读。这样普通用户只能通过本程序使用共用账号，
        /// 不能把配置改成自己的账号/密码。文件内容本身另有 DPAPI LocalMachine 加密。
        /// </summary>
        private static void ApplyDirectoryAcl()
        {
            DirectorySecurity security = new();
            security.SetAccessRuleProtection(true, false);
            const InheritanceFlags inherit = InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit;
            security.AddAccessRule(new FileSystemAccessRule(
                new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null),
                FileSystemRights.FullControl, inherit, PropagationFlags.None, AccessControlType.Allow));
            security.AddAccessRule(new FileSystemAccessRule(
                new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null),
                FileSystemRights.FullControl, inherit, PropagationFlags.None, AccessControlType.Allow));
            security.AddAccessRule(new FileSystemAccessRule(
                new SecurityIdentifier(WellKnownSidType.BuiltinUsersSid, null),
                FileSystemRights.ReadAndExecute | FileSystemRights.Read,
                inherit, PropagationFlags.None, AccessControlType.Allow));
            Directory.SetAccessControl(DirectoryPath, security);
        }

        private static void ApplyFileAcl()
        {
            FileSecurity security = new();
            security.SetAccessRuleProtection(true, false);
            security.AddAccessRule(new FileSystemAccessRule(
                new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null),
                FileSystemRights.FullControl, AccessControlType.Allow));
            security.AddAccessRule(new FileSystemAccessRule(
                new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null),
                FileSystemRights.FullControl, AccessControlType.Allow));
            security.AddAccessRule(new FileSystemAccessRule(
                new SecurityIdentifier(WellKnownSidType.BuiltinUsersSid, null),
                FileSystemRights.Read, AccessControlType.Allow));
            File.SetAccessControl(FilePath, security);
        }
    }
}
