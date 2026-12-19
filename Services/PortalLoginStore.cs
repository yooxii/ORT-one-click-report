using Newtonsoft.Json;
using NLog;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 登录窗口「已保存的账号」里的一项：只存在当前 Windows 用户的本机目录，
    /// 不写进共享的网络数据库（那是全公司/多台电脑共用的，不能再存个人密码）。
    /// </summary>
    public sealed class SavedPortalLogin
    {
        /// <summary>公司平台账号（工号）</summary>
        public string Account { get; set; } = "";

        /// <summary>平台返回的姓名（下拉框显示用）</summary>
        public string DisplayName { get; set; } = "";

        /// <summary>平台密码：DPAPI CurrentUser 加密后的 Base64（只有本机本 Windows 用户能解）</summary>
        public string PasswordEnc { get; set; } = "";

        /// <summary>最近一次成功登录时间</summary>
        public DateTime? LastLoginAt { get; set; }
    }

    /// <summary>
    /// 公司平台账号的「已保存账号」清单（含加密密码）：只存当前 Windows 用户的本机目录
    /// %LocalAppData%\ORT实验室管理系统\portal-logins.json。
    ///
    /// 为什么不再放共享数据库：ORT 系统放在网络共享目录后，多台电脑共用同一个业务库；
    /// 以前把 PasswordEnc 和最近登录列表放在共享的 portal_accounts 表里，换台电脑/换个人
    /// 登录也能看到别人「已保存的账号」，甚至以为可直接登录。现在：
    /// - 账号清单与密码只写本机、当前 Windows 用户（DPAPI CurrentUser，换电脑/换用户都解不开）；
    /// - 新电脑或别的 Windows 用户打开登录窗口时列表为空，必须自己输入平台账号和密码；
    /// - 共享业务库里只保留部门账号登记（工号/姓名/身份）与最近登录时间，不再写入密码。
    /// </summary>
    public static class PortalLoginStore
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private static readonly object Gate = new();

        private static readonly string AppFolderName =
            Attribute.GetCustomAttribute(typeof(PortalLoginStore).Assembly,
                typeof(System.Reflection.AssemblyProductAttribute)) is System.Reflection.AssemblyProductAttribute p
                && !string.IsNullOrWhiteSpace(p.Product)
                ? p.Product
                : typeof(PortalLoginStore).Assembly.GetName().Name;

        /// <summary>本机保存的账号清单位置（当前 Windows 用户）</summary>
        public static string FilePath => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), AppFolderName, "portal-logins.json");

        /// <summary>读取本机保存的全部账号（没有/损坏返回空清单）</summary>
        public static List<SavedPortalLogin> ReadAll(string filePath = null)
        {
            lock (Gate)
            {
                return ReadNoLock(filePath ?? FilePath);
            }
        }

        /// <summary>取某账号在本机保存的密码明文；没有/解不开返回 null</summary>
        public static string GetPassword(string account, string filePath = null)
        {
            string key = (account ?? "").Trim();
            if (key.Length == 0)
            {
                return null;
            }
            lock (Gate)
            {
                SavedPortalLogin entry = ReadNoLock(filePath ?? FilePath)
                    .FirstOrDefault(a => string.Equals(a.Account, key, StringComparison.OrdinalIgnoreCase));
                if (entry == null || string.IsNullOrWhiteSpace(entry.PasswordEnc))
                {
                    return null;
                }
                try
                {
                    byte[] cipher = Convert.FromBase64String(entry.PasswordEnc);
                    byte[] plain = ProtectedData.Unprotect(cipher, null, DataProtectionScope.CurrentUser);
                    return Encoding.UTF8.GetString(plain);
                }
                catch (Exception ex)
                {
                    Logger.Warn($"解密本机保存的平台账号密码失败（可能换了 Windows 用户或电脑）：{ex.Message}");
                    return null;
                }
            }
        }

        /// <summary>保存或更新一个账号（密码 DPAPI CurrentUser 加密后写本机文件）</summary>
        public static void Save(string account, string displayName, string plainPassword, DateTime? lastLoginAt,
            string filePath = null)
        {
            string key = (account ?? "").Trim();
            if (key.Length == 0)
            {
                return;
            }
            lock (Gate)
            {
                try
                {
                    string path = filePath ?? FilePath;
                    List<SavedPortalLogin> list = ReadNoLock(path);
                    SavedPortalLogin existing = list.FirstOrDefault(a =>
                        string.Equals(a.Account, key, StringComparison.OrdinalIgnoreCase));
                    if (existing == null)
                    {
                        existing = new SavedPortalLogin { Account = key };
                        list.Add(existing);
                    }
                    existing.DisplayName = (displayName ?? "").Trim();
                    if (!string.IsNullOrEmpty(plainPassword))
                    {
                        existing.PasswordEnc = Encrypt(plainPassword);
                    }
                    existing.LastLoginAt = lastLoginAt ?? DateTime.Now;
                    // 只保留最近 20 个账号，避免清单无限增长
                    List<SavedPortalLogin> keep = list
                        .OrderByDescending(a => a.LastLoginAt ?? DateTime.MinValue)
                        .Take(20)
                        .ToList();
                    WriteNoLock(path, keep);
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "保存本机平台账号登录信息失败");
                }
            }
        }

        /// <summary>删除本机保存的某个账号</summary>
        public static void Remove(string account, string filePath = null)
        {
            string key = (account ?? "").Trim();
            if (key.Length == 0)
            {
                return;
            }
            lock (Gate)
            {
                try
                {
                    string path = filePath ?? FilePath;
                    List<SavedPortalLogin> list = ReadNoLock(path)
                        .Where(a => !string.Equals(a.Account, key, StringComparison.OrdinalIgnoreCase))
                        .ToList();
                    WriteNoLock(path, list);
                }
                catch (Exception ex)
                {
                    Logger.Warn($"删除本机保存的平台账号失败：{ex.Message}");
                }
            }
        }

        private static List<SavedPortalLogin> ReadNoLock(string path)
        {
            try
            {
                if (!File.Exists(path))
                {
                    return new List<SavedPortalLogin>();
                }
                string text = File.ReadAllText(path);
                if (string.IsNullOrWhiteSpace(text))
                {
                    return new List<SavedPortalLogin>();
                }
                return JsonConvert.DeserializeObject<List<SavedPortalLogin>>(text) ?? new List<SavedPortalLogin>();
            }
            catch (Exception ex)
            {
                Logger.Warn($"读取本机保存的平台账号清单失败（按空处理）：{ex.Message}");
                return new List<SavedPortalLogin>();
            }
        }

        private static void WriteNoLock(string path, List<SavedPortalLogin> list)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir))
            {
                Directory.CreateDirectory(dir);
            }
            File.WriteAllText(path, JsonConvert.SerializeObject(list, Formatting.Indented));
        }

        private static string Encrypt(string plain)
        {
            byte[] plainBytes = Encoding.UTF8.GetBytes(plain ?? "");
            byte[] cipher = ProtectedData.Protect(plainBytes, null, DataProtectionScope.CurrentUser);
            return Convert.ToBase64String(cipher);
        }
    }
}
