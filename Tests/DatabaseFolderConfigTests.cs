using Newtonsoft.Json;
using NUnit.Framework;
using ORT一键报告.Models;

namespace ORT一键报告.Tests
{
    /// <summary>安装程序配置的数据目录 / 数据库目录（本机 local_settings.json 的向后兼容读取）。</summary>
    [TestFixture]
    public class DatabaseFolderConfigTests
    {
        [Test]
        public void 本机设置_可单独读取数据库目录()
        {
            string json = "{\"DataFolder\":\"D:\\\\ORT数据\",\"DatabaseFolder\":\"E:\\\\ORT数据库\"}";
            LocalSettings settings = JsonConvert.DeserializeObject<LocalSettings>(json);
            Assert.That(settings.DataFolder, Is.EqualTo(@"D:\ORT数据"));
            Assert.That(settings.DatabaseFolder, Is.EqualTo(@"E:\ORT数据库"));
        }

        [Test]
        public void 旧版本机设置_没有数据库目录时为空_表示沿用数据目录()
        {
            string json = "{\"DataFolder\":\"D:\\\\ORT数据\"}";
            LocalSettings settings = JsonConvert.DeserializeObject<LocalSettings>(json);
            Assert.That(settings.DataFolder, Is.EqualTo(@"D:\ORT数据"));
            Assert.That(settings.DatabaseFolder, Is.Null);
        }
    }
}
