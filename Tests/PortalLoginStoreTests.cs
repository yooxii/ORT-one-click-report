using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using System;
using System.Collections.Generic;
using System.IO;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 登录窗口「已保存的账号」必须只存在本机、当前 Windows 用户目录：
    /// 写入的密码用 DPAPI CurrentUser 加密，不能明文落盘；多个账号按最近登录排序；
    /// 取不到/解不开时返回空，不能把别人的账号或共享库里的旧密文当成本机保存密码。
    /// </summary>
    [TestFixture]
    public class PortalLoginStoreTests
    {
        private string _dir;
        private string _file;

        [SetUp]
        public void SetUp()
        {
            _dir = Path.Combine(Path.GetTempPath(), "ort-portal-login-test-" + Guid.NewGuid().ToString("N"));
            _file = Path.Combine(_dir, "portal-logins.json");
        }

        [TearDown]
        public void TearDown()
        {
            try
            {
                if (Directory.Exists(_dir))
                {
                    Directory.Delete(_dir, true);
                }
            }
            catch
            {
                // 测试清理失败不影响结果
            }
        }

        [Test]
        public void 保存后能读回账号并能解密密码_但文件里没有明文()
        {
            PortalLoginStore.Save("22400616", "Lucas Li(B 李志斌)", "P@ssw0rd-测试-123", new DateTime(2026, 12, 19, 11, 0, 0), _file);

            List<SavedPortalLogin> list = PortalLoginStore.ReadAll(_file);
            Assert.That(list.Count, Is.EqualTo(1));
            Assert.That(list[0].Account, Is.EqualTo("22400616"));
            Assert.That(list[0].DisplayName, Is.EqualTo("Lucas Li(B 李志斌)"));
            Assert.That(list[0].PasswordEnc, Is.Not.Empty);
            Assert.That(PortalLoginStore.GetPassword("22400616", _file), Is.EqualTo("P@ssw0rd-测试-123"));
            Assert.That(PortalLoginStore.GetPassword("22400616".ToLowerInvariant() + "x", _file), Is.Null);

            string raw = File.ReadAllText(_file);
            Assert.That(raw, Does.Not.Contain("P@ssw0rd"));
            Assert.That(raw, Does.Not.Contain("测试-123"));
        }

        [Test]
        public void 再次保存同一账号_更新姓名并排到最前_不会重复()
        {
            PortalLoginStore.Save("A001", "甲", "pw-a", new DateTime(2026, 12, 1), _file);
            PortalLoginStore.Save("B002", "乙", "pw-b", new DateTime(2026, 12, 2), _file);
            PortalLoginStore.Save("A001", "甲（新）", "pw-a2", new DateTime(2026, 12, 19), _file);

            List<SavedPortalLogin> list = PortalLoginStore.ReadAll(_file);
            Assert.That(list.Count, Is.EqualTo(2));
            Assert.That(list[0].Account, Is.EqualTo("A001"));
            Assert.That(list[0].DisplayName, Is.EqualTo("甲（新）"));
            Assert.That(PortalLoginStore.GetPassword("A001", _file), Is.EqualTo("pw-a2"));
            Assert.That(PortalLoginStore.GetPassword("B002", _file), Is.EqualTo("pw-b"));
        }

        [Test]
        public void 保存时密码留空_沿用原来的密码()
        {
            PortalLoginStore.Save("A001", "甲", "pw-a", new DateTime(2026, 12, 1), _file);
            PortalLoginStore.Save("A001", "甲改", "", new DateTime(2026, 12, 19), _file);

            Assert.That(PortalLoginStore.GetPassword("A001", _file), Is.EqualTo("pw-a"));
            Assert.That(PortalLoginStore.ReadAll(_file)[0].DisplayName, Is.EqualTo("甲改"));
        }

        [Test]
        public void 删除账号后取不到密码()
        {
            PortalLoginStore.Save("A001", "甲", "pw-a", DateTime.Now, _file);
            PortalLoginStore.Save("B002", "乙", "pw-b", DateTime.Now, _file);
            PortalLoginStore.Remove("A001", _file);

            Assert.That(PortalLoginStore.ReadAll(_file).Count, Is.EqualTo(1));
            Assert.That(PortalLoginStore.GetPassword("A001", _file), Is.Null);
            Assert.That(PortalLoginStore.GetPassword("B002", _file), Is.EqualTo("pw-b"));
        }

        [Test]
        public void 读取不存在或损坏的文件_按空清单处理不抛异常()
        {
            Assert.That(PortalLoginStore.ReadAll(_file), Is.Empty);
            Assert.That(PortalLoginStore.GetPassword("A001", _file), Is.Null);
            Directory.CreateDirectory(_dir);
            File.WriteAllText(_file, "{not valid json");
            Assert.That(PortalLoginStore.ReadAll(_file), Is.Empty);
        }

        [Test]
        public void 旧共享库里的密文不会被当作本机保存密码()
        {
            // 即使旧库行里还带 PasswordEnc，新的取密码方法也只认本机保存清单
            PortalAccount legacy = new() { Account = "legacy-not-saved-on-this-pc", PasswordEnc = Convert.ToBase64String(new byte[] { 1, 2, 3 }) };
            Assert.That(PortalAccountService.GetStoredPassword(legacy), Is.Null);
        }
    }
}
