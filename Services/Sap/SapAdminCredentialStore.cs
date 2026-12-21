using FreeSql;
using Newtonsoft.Json;
using NLog;
using ORT一键报告.Models;
using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;

namespace ORT一键报告.Services.Sap
{
    /// <summary>
    /// SAP和BAP「读写共用账号」的唯一存储：保存在程序的共享数据库（ort_plans.db 的 sap_admin_credential 表），
    /// 所有连同一个数据文件夹的电脑共用同一份配置；只有管理员（已提升权限的 Windows 账户）能修改。
    ///
    /// 密码：AES 加密后存数据库（带 "aes1:" 前缀，数据库里不含明文），各电脑用同一把程序内建密钥解密，
    /// 所以管理员在一台电脑保存后，其他电脑不用重新配置就能直接使用。
    ///
    /// 旧版兼容：升级前存在本机 %ProgramData%\ORT实验室管理系统\sap-admin.json（或更早的 mes-admin.json）
    /// 的配置仍会作为兜底读取；管理员在新版里保存一次后即写入共享数据库。
    /// </summary>
    public static class SapAdminCredentialStore
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private static readonly object Gate = new();
        private const string FileName = "sap-admin.json";
        private const string LegacyFileName = "mes-admin.json";
        private const string DbCipherPrefix = "aes1:";
        private const string DbKeyMaterial = "ORT一键报告/SAP和BAP共享查表账号/v1";

        /// <summary>存储共用账号的数据库表名</summary>
        public const string TableName = "sap_admin_credential";

        private static readonly string AppFolderName =
            Attribute.GetCustomAttribute(typeof(SapAdminCredentialStore).Assembly,
                typeof(System.Reflection.AssemblyProductAttribute)) is System.Reflection.AssemblyProductAttribute p
                && !string.IsNullOrWhiteSpace(p.Product)
                ? p.Product
                : typeof(SapAdminCredentialStore).Assembly.GetName().Name;

        /// <summary>旧版 ProgramData 共用配置目录（只用于兼容读取旧配置）</summary>
        public static string LegacyDirectoryPath => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), AppFolderName);

        /// <summary>旧版共用账号文件（sap-admin.json，只读兜底）</summary>
        public static string LegacyFilePath => Path.Combine(LegacyDirectoryPath, FileName);

        /// <summary>改名前的旧文件（mes-admin.json，读不到 sap-admin.json 时兜底）</summary>
        private static string LegacyMesFilePath => Path.Combine(LegacyDirectoryPath, LegacyFileName);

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

        /// <summary>只有管理员权限才能修改共用账号</summary>
        internal static void EnsureAdministrator(bool isElevated)
        {
            if (!isElevated)
            {
                throw new UnauthorizedAccessException("共用账号只能由管理员配置（需要以管理员身份运行）。");
            }
        }

        /// <summary>
        /// 读取管理员配置的共用账号：优先共享数据库；数据库里还没有时，兜底读取本机旧的 ProgramData 配置。
        /// 未配置/读不到/读坏返回 null（不会抛异常）。
        /// </summary>
        public static SapAdminCredential Read()
        {
            lock (Gate)
            {
                IFreeSql orm = null;
                try
                {
                    orm = TryGetDatabase()?.FreeSql;
                    SapAdminCredential fromDb = ReadFromDatabase(orm);
                    if (fromDb != null && !string.IsNullOrWhiteSpace(fromDb.BusinessUser))
                    {
                        return fromDb;
                    }
                }
                catch (Exception ex)
                {
                    Logger.Warn($"读取数据库里的共用账号失败（按未配置处理）：{ex.Message}");
                }
                SapAdminCredential legacy = ReadLegacyLocalNoLock();
                if (legacy != null && orm != null && !string.IsNullOrWhiteSpace(legacy.BusinessUser))
                {
                    // 首次升级：共享数据库里还没有共用账号，但本机旧版 ProgramData 里有管理员配好的，
                    // 自动把它转成新的加密格式写进共享数据库，其他电脑随即也能用；只有 Save 才需要管理员权限。
                    try
                    {
                        SapAdminCredential existingNow = ReadFromDatabase(orm);
                        if (existingNow != null && !string.IsNullOrWhiteSpace(existingNow.BusinessUser))
                        {
                            return existingNow;
                        }
                        string plain = DecryptPassword(legacy.BusinessPasswordEnc);
                        if (!string.IsNullOrEmpty(plain))
                        {
                            string encrypted = EncryptForDatabase(plain);
                            UpsertRow(orm, new SapAdminCredentialRow
                            {
                                Id = SapAdminCredentialRow.SingletonId,
                                BusinessUser = legacy.BusinessUser.Trim(),
                                BusinessPasswordEnc = encrypted,
                                SavedAt = legacy.SavedAt ?? DateTime.Now,
                                SavedBy = string.IsNullOrWhiteSpace(legacy.SavedBy) ? Environment.UserName : legacy.SavedBy,
                            });
                            Logger.Info($"已把本机旧版共用账号配置自动迁入共享数据库：{legacy.BusinessUser.Trim()}");
                            return new SapAdminCredential
                            {
                                BusinessUser = legacy.BusinessUser.Trim(),
                                BusinessPasswordEnc = encrypted,
                                SavedAt = legacy.SavedAt ?? DateTime.Now,
                                SavedBy = legacy.SavedBy,
                            };
                        }
                    }
                    catch (Exception ex)
                    {
                        Logger.Warn($"旧版本机共用账号自动迁入共享数据库失败（继续用旧配置兜底）：{ex.Message}");
                    }
                }
                return legacy;
            }
        }

        /// <summary>从共享数据库读共用账号（内部方法，方便测试/复用）；没有配置返回 null</summary>
        internal static SapAdminCredential ReadFromDatabase(IFreeSql orm)
        {
            if (orm == null)
            {
                return null;
            }
            SapAdminCredentialRow row = orm.Select<SapAdminCredentialRow>()
                .Where(r => r.Id == SapAdminCredentialRow.SingletonId)
                .First();
            if (row == null || string.IsNullOrWhiteSpace(row.BusinessUser))
            {
                return null;
            }
            return new SapAdminCredential
            {
                BusinessUser = row.BusinessUser,
                BusinessPasswordEnc = row.BusinessPasswordEnc,
                SavedAt = row.SavedAt,
                SavedBy = row.SavedBy,
            };
        }

        /// <summary>
        /// 管理员保存/更换共用账号到共享数据库。plainPassword 为空表示沿用已保存的密码（仅限账号没变）；
        /// 首次配置或更换账号必须输入密码。调用前必须是提升权限的管理员。
        /// </summary>
        public static void Save(string businessUser, string plainPassword)
        {
            lock (Gate)
            {
                EnsureAdministrator(IsElevatedAdministrator());
                string user = (businessUser ?? "").Trim();
                if (string.IsNullOrEmpty(user))
                {
                    throw new ArgumentException("请填写共用账号。");
                }
                DatabaseService db = TryGetDatabase();
                IFreeSql orm = db?.FreeSql;
                if (orm == null)
                {
                    throw new InvalidOperationException("无法访问程序数据库，共用账号未保存。请确认数据文件夹可用后重试。");
                }

                SapAdminCredential existing = ReadFromDatabase(orm) ?? ReadLegacyLocalNoLock();
                string encrypted;
                if (!string.IsNullOrEmpty(plainPassword))
                {
                    encrypted = EncryptForDatabase(plainPassword);
                }
                else if (existing != null
                         && string.Equals(existing.BusinessUser?.Trim(), user, StringComparison.OrdinalIgnoreCase)
                         && !string.IsNullOrEmpty(existing.BusinessPasswordEnc))
                {
                    // 账号没变且密码留空：沿用旧密码（旧版 DPAPI 密文会在这里转成数据库用的 AES 密文）
                    string existingPlain = DecryptPassword(existing.BusinessPasswordEnc);
                    if (string.IsNullOrEmpty(existingPlain))
                    {
                        throw new InvalidOperationException("已保存的共用账号密码无法读取，请重新输入密码。");
                    }
                    encrypted = EncryptForDatabase(existingPlain);
                }
                else
                {
                    throw new ArgumentException("首次配置或更换共用账号时必须输入密码。");
                }

                string verify = DecryptPassword(encrypted);
                if (string.IsNullOrEmpty(verify))
                {
                    throw new InvalidOperationException("共用账号密码加密失败，请重试。");
                }

                UpsertRow(orm, new SapAdminCredentialRow
                {
                    Id = SapAdminCredentialRow.SingletonId,
                    BusinessUser = user,
                    BusinessPasswordEnc = encrypted,
                    SavedAt = DateTime.Now,
                    SavedBy = Environment.UserName,
                });
                DeleteLegacyLocalFilesNoLock();
                Logger.Info($"SAP和BAP 管理员共用账号已保存到共享数据库：{user}（{DateTime.Now:yyyy-MM-dd HH:mm:ss}）");
            }
        }

        /// <summary>加密并写入数据库（内部方法，方便测试；正式保存入口 Save 另有管理员权限校验）</summary>
        internal static void SaveToDatabase(IFreeSql orm, string businessUser, string plainPassword)
        {
            if (orm == null)
            {
                throw new ArgumentNullException(nameof(orm));
            }
            string user = (businessUser ?? "").Trim();
            if (string.IsNullOrEmpty(user))
            {
                throw new ArgumentException("请填写共用账号。");
            }
            UpsertRow(orm, new SapAdminCredentialRow
            {
                Id = SapAdminCredentialRow.SingletonId,
                BusinessUser = user,
                BusinessPasswordEnc = EncryptForDatabase(plainPassword ?? ""),
                SavedAt = DateTime.Now,
                SavedBy = Environment.UserName,
            });
        }

        private static void UpsertRow(IFreeSql orm, SapAdminCredentialRow row)
        {
            int affected = orm.Update<SapAdminCredentialRow>()
                .SetSource(row)
                .Where(r => r.Id == SapAdminCredentialRow.SingletonId)
                .ExecuteAffrows();
            if (affected > 0)
            {
                return;
            }
            try
            {
                orm.Insert(row).ExecuteAffrows();
            }
            catch
            {
                // 并发首次写入：另一个进程刚插入同一主键，改为更新
                affected = orm.Update<SapAdminCredentialRow>()
                    .SetSource(row)
                    .Where(r => r.Id == SapAdminCredentialRow.SingletonId)
                    .ExecuteAffrows();
                if (affected == 0)
                {
                    throw;
                }
            }
        }

        /// <summary>解密管理员配置的共用账号密码（支持数据库 AES 密文与旧版 DPAPI 密文）；失败返回 null</summary>
        public static string DecryptPassword(string passwordEnc)
        {
            if (string.IsNullOrWhiteSpace(passwordEnc))
            {
                return null;
            }
            try
            {
                if (passwordEnc.StartsWith(DbCipherPrefix, StringComparison.Ordinal))
                {
                    return DecryptFromDatabase(passwordEnc);
                }
                return DecryptForMachine(passwordEnc);
            }
            catch (Exception ex)
            {
                Logger.Warn($"解密共用账号密码失败（配置损坏或旧的机器密钥不匹配）：{ex.Message}");
                return null;
            }
        }

        private static DatabaseService TryGetDatabase()
        {
            try
            {
                return App.ServiceProvider?.GetService(typeof(DatabaseService)) as DatabaseService;
            }
            catch
            {
                return null;
            }
        }

        private static SapAdminCredential ReadLegacyLocalNoLock()
        {
            try
            {
                string path = File.Exists(LegacyFilePath)
                    ? LegacyFilePath
                    : (File.Exists(LegacyMesFilePath) ? LegacyMesFilePath : null);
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
                Logger.Warn($"读取旧版本机共用账号配置失败（忽略）：{ex.Message}");
                return null;
            }
        }

        private static void DeleteLegacyLocalFilesNoLock()
        {
            foreach (string path in new[] { LegacyFilePath, LegacyMesFilePath })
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
                    Logger.Debug($"删除旧版本机共用账号文件失败（不影响数据库配置）：{ex.Message}");
                }
            }
        }

        private static byte[] BuildDbKey()
        {
            using SHA256 sha = SHA256.Create();
            return sha.ComputeHash(Encoding.UTF8.GetBytes(DbKeyMaterial));
        }

        private static readonly byte[] DbKey = BuildDbKey();

        /// <summary>AES-256-CBC 加密，结果带 "aes1:" 前缀（IV 附在密文前面）</summary>
        internal static string EncryptForDatabase(string plain)
        {
            byte[] plainBytes = Encoding.UTF8.GetBytes(plain ?? "");
            using Aes aes = Aes.Create();
            aes.KeySize = 256;
            aes.Mode = CipherMode.CBC;
            aes.Padding = PaddingMode.PKCS7;
            aes.Key = DbKey;
            aes.GenerateIV();
            using ICryptoTransform encryptor = aes.CreateEncryptor();
            byte[] cipher = encryptor.TransformFinalBlock(plainBytes, 0, plainBytes.Length);
            byte[] combined = new byte[aes.IV.Length + cipher.Length];
            Buffer.BlockCopy(aes.IV, 0, combined, 0, aes.IV.Length);
            Buffer.BlockCopy(cipher, 0, combined, aes.IV.Length, cipher.Length);
            return DbCipherPrefix + Convert.ToBase64String(combined);
        }

        private static string DecryptFromDatabase(string passwordEnc)
        {
            string payload = passwordEnc.Substring(DbCipherPrefix.Length);
            byte[] combined = Convert.FromBase64String(payload);
            if (combined.Length <= 16)
            {
                throw new CryptographicException("密文长度不正确");
            }
            byte[] iv = new byte[16];
            byte[] cipher = new byte[combined.Length - 16];
            Buffer.BlockCopy(combined, 0, iv, 0, 16);
            Buffer.BlockCopy(combined, 16, cipher, 0, cipher.Length);
            using Aes aes = Aes.Create();
            aes.KeySize = 256;
            aes.Mode = CipherMode.CBC;
            aes.Padding = PaddingMode.PKCS7;
            aes.Key = DbKey;
            aes.IV = iv;
            using ICryptoTransform decryptor = aes.CreateDecryptor();
            byte[] plain = decryptor.TransformFinalBlock(cipher, 0, cipher.Length);
            return Encoding.UTF8.GetString(plain);
        }

        /// <summary>旧版（本机 DPAPI LocalMachine）加密，仅用于生成兼容旧格式的测试数据，不再用于写配置</summary>
        private static string EncryptForMachine(string plain)
        {
            byte[] plainBytes = Encoding.UTF8.GetBytes(plain ?? "");
            byte[] cipher = ProtectedData.Protect(plainBytes, null, DataProtectionScope.LocalMachine);
            return Convert.ToBase64String(cipher);
        }

        /// <summary>旧版（本机 DPAPI LocalMachine）解密，只用于兼容读取旧版 ProgramData 配置</summary>
        private static string DecryptForMachine(string passwordEnc)
        {
            byte[] cipher = Convert.FromBase64String(passwordEnc);
            byte[] plain = ProtectedData.Unprotect(cipher, null, DataProtectionScope.LocalMachine);
            return Encoding.UTF8.GetString(plain);
        }
    }
}
