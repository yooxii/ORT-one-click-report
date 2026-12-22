using NUnit.Framework;
using ORT一键报告.Services;
using System;
using System.IO;

namespace ORT一键报告.Tests
{
    /// <summary>完成情况窗口「报告文件」超链接的路径定位：Report 子目录（不分大小写）、直接放文件夹、缺失情况。</summary>
    [TestFixture]
    public class OrtReportFileLocatorTests
    {
        private string _root;

        [SetUp]
        public void SetUp()
        {
            _root = Path.Combine(Path.GetTempPath(), "ort-report-link-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_root);
        }

        [TearDown]
        public void TearDown()
        {
            try { Directory.Delete(_root, true); } catch { }
        }

        private string Write(string relative)
        {
            string path = Path.Combine(_root, relative);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllText(path, "x");
            return path;
        }

        [Test]
        public void Report子目录里的报告文件_可以定位()
        {
            string path = Write(Path.Combine("Report", "2.1 Conducted EMI Measurement.xlsx"));
            Assert.That(OrtReportFileLocator.Resolve(_root, "2.1 Conducted EMI Measurement.xlsx"), Is.EqualTo(path));
        }

        [Test]
        public void Report子目录名称大小写和空格不同_也能定位()
        {
            string path = Write(Path.Combine(" Report", "1.2 Burn In Test.xlsx"));
            Assert.That(OrtReportFileLocator.Resolve(_root, "1.2 Burn In Test.xlsx"), Is.EqualTo(path));
        }

        [Test]
        public void 报告文件直接放在报告文件夹里_也能定位()
        {
            string path = Write("cover.pdf");
            Assert.That(OrtReportFileLocator.Resolve(_root, "cover.pdf"), Is.EqualTo(path));
        }

        [Test]
        public void 给的是绝对路径_存在才返回()
        {
            string path = Write("abs.xlsx");
            Assert.That(OrtReportFileLocator.Resolve("", path), Is.EqualTo(path));
            Assert.That(OrtReportFileLocator.Resolve(_root, "不存在.xlsx"), Is.Null);
        }

        [Test]
        public void 空文件名或文件夹不存在_返回空()
        {
            Assert.That(OrtReportFileLocator.Resolve(_root, ""), Is.Null);
            Assert.That(OrtReportFileLocator.Resolve(_root, "  "), Is.Null);
            Assert.That(OrtReportFileLocator.Resolve(Path.Combine(_root, "missing"), "a.xlsx"), Is.Null);
        }
    }
}
