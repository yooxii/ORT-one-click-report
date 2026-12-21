using FreeSql;
using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services.Sap;
using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// SIM44 回线工令相关规则的测试：
    /// 1) 数据库密码「每 90 天变更」的到期计算；
    /// 2) 密码 DPAPI 加解密往返（不落盘，只测算法本身）；
    /// 3) 工令行与桥接程序之间的 JSON 往返。
    /// </summary>
    [TestFixture]
    public class SapCredentialTests
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibrary(string lpFileName);

        /// <summary>
        /// run-tests.ps1 把程序集按字节加载，System.Data.SQLite 找不到自己旁边的 x64/x86\SQLite.Interop.dll；
        /// 先把对应位数的 Interop 预加载进本进程，数据库相关测试才能建临时的内存/文件 SQLite 库。
        /// </summary>
        private static void EnsureSqliteInteropLoaded()
        {
            string arch = Environment.Is64BitProcess ? "x64" : "x86";
            foreach (string root in new[] { AppDomain.CurrentDomain.BaseDirectory, Environment.CurrentDirectory })
            {
                if (string.IsNullOrEmpty(root))
                {
                    continue;
                }
                string candidate = Path.Combine(root, arch, "SQLite.Interop.dll");
                if (File.Exists(candidate))
                {
                    LoadLibrary(candidate);
                    return;
                }
            }
        }

        [Test]
        public void 到期计算_今天改密还剩满额天数()
        {
            Assert.That(SapCredentialStore.DaysUntilExpiry(DateTime.Today),
                Is.EqualTo(SapCredentialStore.PasswordValidDays));
        }

        [Test]
        public void 到期计算_按天数递减_超期给负数()
        {
            Assert.That(SapCredentialStore.DaysUntilExpiry(DateTime.Today.AddDays(-89)), Is.EqualTo(1));
            Assert.That(SapCredentialStore.DaysUntilExpiry(DateTime.Today.AddDays(-90)), Is.EqualTo(0));
            Assert.That(SapCredentialStore.DaysUntilExpiry(DateTime.Today.AddDays(-91)), Is.EqualTo(-1));
        }

        [Test]
        public void 到期计算_不知道上次改密时间时不给结论()
        {
            Assert.That(SapCredentialStore.DaysUntilExpiry(null), Is.Null);
        }

        [Test]
        public void 到期计算_忽略时分秒只按日期算()
        {
            DateTime changed = DateTime.Today.AddDays(-10).AddHours(23).AddMinutes(59);
            Assert.That(SapCredentialStore.DaysUntilExpiry(changed),
                Is.EqualTo(SapCredentialStore.PasswordValidDays - 10));
        }

        [Test]
        public void 密码加密_能解回原文_且密文里看不到明文()
        {
            MethodInfo encrypt = typeof(SapCredentialStore).GetMethod("Encrypt",
                BindingFlags.NonPublic | BindingFlags.Static);
            Assert.That(encrypt, Is.Not.Null, "找不到 DPAPI 加密方法");

            const string plain = "P@ssw0rd-测试-123";
            string cipher = (string)encrypt.Invoke(null, [plain]);
            Assert.That(cipher, Is.Not.Null.And.Not.Empty);
            Assert.That(cipher, Does.Not.Contain("P@ssw0rd"));

            string decrypted = SapCredentialStore.DecryptPassword(cipher);
            Assert.That(decrypted, Is.EqualTo(plain));
        }

        [Test]
        public void 密码解密_空值或坏数据返回空而不是抛异常()
        {
            Assert.That(SapCredentialStore.DecryptPassword(null), Is.Null);
            Assert.That(SapCredentialStore.DecryptPassword(""), Is.Null);
            Assert.That(SapCredentialStore.DecryptPassword("这不是Base64"), Is.Null);
        }

        [Test]
        public void 管理员共用密码_数据库加密能解回原文_且密文里看不到明文()
        {
            const string plain = "Shared-P@ss-测试-456";
            string cipher = SapAdminCredentialStore.EncryptForDatabase(plain);
            Assert.That(cipher, Does.StartWith("aes1:"));
            Assert.That(cipher, Does.Not.Contain("Shared-P@ss"));
            Assert.That(cipher, Does.Not.Contain("测试"));
            Assert.That(SapAdminCredentialStore.EncryptForDatabase(plain), Is.Not.EqualTo(cipher), "每次加密应使用不同 IV");

            string decrypted = SapAdminCredentialStore.DecryptPassword(cipher);
            Assert.That(decrypted, Is.EqualTo(plain));
        }

        [Test]
        public void 旧版DPAPI密文仍可解密以兼容旧配置()
        {
            MethodInfo encrypt = typeof(SapAdminCredentialStore).GetMethod("EncryptForMachine",
                BindingFlags.NonPublic | BindingFlags.Static);
            Assert.That(encrypt, Is.Not.Null, "找不到旧版本机加密方法");
            string cipher = (string)encrypt.Invoke(null, new object[] { "Legacy-P@ss" });
            Assert.That(SapAdminCredentialStore.DecryptPassword(cipher), Is.EqualTo("Legacy-P@ss"));
        }

        [Test]
        public void 管理员共用账号_保存到共享数据库并可由另一客户端读取解密()
        {
            EnsureSqliteInteropLoaded();
            string path = Path.Combine(Path.GetTempPath(), "ort-sap-admin-" + Guid.NewGuid().ToString("N") + ".db");
            string conn = "Data Source=" + path + ";Pooling=false;";
            IFreeSql orm1 = new FreeSqlBuilder().UseConnectionString(DataType.Sqlite, conn).Build();
            try
            {
                orm1.CodeFirst.SyncStructure<SapAdminCredentialRow>();
                Assert.That(SapAdminCredentialStore.ReadFromDatabase(orm1), Is.Null);

                SapAdminCredentialStore.SaveToDatabase(orm1, "APITECH", "P@ss-测试-123");
                SapAdminCredential saved = SapAdminCredentialStore.ReadFromDatabase(orm1);
                Assert.That(saved.BusinessUser, Is.EqualTo("APITECH"));
                Assert.That(saved.BusinessPasswordEnc, Does.StartWith("aes1:"));
                Assert.That(SapAdminCredentialStore.DecryptPassword(saved.BusinessPasswordEnc),
                    Is.EqualTo("P@ss-测试-123"));

                // 模拟另一台电脑/另一个连接读同一个共享数据库
                using (IFreeSql orm2 = new FreeSqlBuilder().UseConnectionString(DataType.Sqlite, conn).Build())
                {
                    SapAdminCredential other = SapAdminCredentialStore.ReadFromDatabase(orm2);
                    Assert.That(other, Is.Not.Null);
                    Assert.That(other.BusinessUser, Is.EqualTo("APITECH"));
                    Assert.That(SapAdminCredentialStore.DecryptPassword(other.BusinessPasswordEnc),
                        Is.EqualTo("P@ss-测试-123"));
                }

                // 再次保存是更新同一行，不会多出多行
                SapAdminCredentialStore.SaveToDatabase(orm1, "APITECH2", "new-Pass-456");
                Assert.That(orm1.Select<SapAdminCredentialRow>().Count(), Is.EqualTo(1));
                SapAdminCredential updated = SapAdminCredentialStore.ReadFromDatabase(orm1);
                Assert.That(updated.BusinessUser, Is.EqualTo("APITECH2"));
                Assert.That(SapAdminCredentialStore.DecryptPassword(updated.BusinessPasswordEnc),
                    Is.EqualTo("new-Pass-456"));
            }
            finally
            {
                orm1.Dispose();
                try { File.Delete(path); } catch { }
            }
        }

        [Test]
        public void 管理员共用账号_没有管理员权限不能修改()
        {
            Assert.Throws<UnauthorizedAccessException>(() => SapAdminCredentialStore.EnsureAdministrator(false));
            Assert.DoesNotThrow(() => SapAdminCredentialStore.EnsureAdministrator(true));
        }

        [Test]
        public void 个人凭据_读旧版文件时忽略残留的共用账号字段()
        {
            SapCredential cred = Newtonsoft.Json.JsonConvert.DeserializeObject<SapCredential>(
                "{\"Username\":\"22400616\",\"PasswordEnc\":\"abc\",\"BusinessUser\":\"old-shared\",\"BusinessPasswordEnc\":\"xyz\"}");
            Assert.That(cred, Is.Not.Null);
            Assert.That(cred.Username, Is.EqualTo("22400616"));
            Assert.That(typeof(SapCredential).GetProperty("BusinessUser"), Is.Null,
                "共用账号不应再存在个人凭据里");
        }

        [Test]
        public void 工令行_JSON往返不丢字段()
        {
            Sim44Row row = new()
            {
                MoNo = "RTAH2026110001",
                LineNo = "A01",
                LineName = "A線",
                StartDate = "2026/11/27",
                PartNo = "123-4567-89",
                MoQty = "120",
                RmaNo = "RMA0001",
                RmaSeq = "1",
            };
            Sim44Row back = Sim44Row.FromJson(row.ToJson());
            Assert.That(back.MoNo, Is.EqualTo(row.MoNo));
            Assert.That(back.LineNo, Is.EqualTo(row.LineNo));
            Assert.That(back.LineName, Is.EqualTo(row.LineName));
            Assert.That(back.StartDate, Is.EqualTo(row.StartDate));
            Assert.That(back.PartNo, Is.EqualTo(row.PartNo));
            Assert.That(back.MoQty, Is.EqualTo(row.MoQty));
            Assert.That(back.RmaNo, Is.EqualTo(row.RmaNo));
            Assert.That(back.RmaSeq, Is.EqualTo(row.RmaSeq));
        }

        [Test]
        public void 工令行_缺字段时按空串处理()
        {
            Sim44Row back = Sim44Row.FromJson(new Newtonsoft.Json.Linq.JObject());
            Assert.That(back.MoNo, Is.Empty);
            Assert.That(back.MoQty, Is.Empty);
            Assert.That(back.StartDate, Is.Empty);
        }

        [Test]
        public void 内部命名_凭据文件与桥接程序改叫SAP_共用账号存在共享数据库()
        {
            Assert.That(SapCredentialStore.FilePath, Does.EndWith("sap.json"));
            Assert.That(SapAdminCredentialStore.LegacyFilePath, Does.EndWith("sap-admin.json"));
            Assert.That(SapAdminCredentialStore.TableName, Is.EqualTo("sap_admin_credential"));
            Assert.That(SapBridgeClient.BridgeFileName, Is.EqualTo("SapBridge.exe"));
        }
    }
}
