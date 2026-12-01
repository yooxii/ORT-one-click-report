using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using System.IO;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 报告上传窗口的纯逻辑（不连库）：报告名建议、版本递增、落地路径拼法。
    /// </summary>
    [TestFixture]
    public class OrtUploadRulesTests
    {
        [Test]
        public void 报告名_优先用压缩包文件名()
        {
            string zip = Path.Combine("C:", "reports", "FSJ016-EL0G ORT Test Report (WK2607)_RT260213.zip");
            Assert.That(OrtUploadService.SuggestFileName(null, zip),
                Is.EqualTo("FSJ016-EL0G ORT Test Report (WK2607)_RT260213"));
        }

        [Test]
        public void 报告名_没有压缩包时沿用记录里已有的()
        {
            var record = new OrtReportRecord { FileName = "已有报告名" };
            Assert.That(OrtUploadService.SuggestFileName(record, null), Is.EqualTo("已有报告名"));
            Assert.That(OrtUploadService.SuggestFileName(record, ""), Is.EqualTo("已有报告名"));
        }

        [Test]
        public void 报告版本_没上传过从A01开始_上传过递增()
        {
            Assert.That(OrtUploadService.SuggestVersion(null), Is.EqualTo("A01"));
            Assert.That(OrtUploadService.SuggestVersion(new OrtReportRecord()), Is.EqualTo("A01"));
            Assert.That(OrtUploadService.SuggestVersion(new OrtReportRecord { FileVer = "A01" }), Is.EqualTo("A02"));
            Assert.That(OrtUploadService.SuggestVersion(new OrtReportRecord { FileVer = "A09" }), Is.EqualTo("A10"));
        }

        [Test]
        public void 落地路径_共享根加报告名()
        {
            string root = Path.Combine("\\\\server", "share", "ORT");
            string target = OrtUploadService.TargetPath(root, "FSJ016 ORT Test Report");
            Assert.That(target, Is.EqualTo(Path.Combine(root, "FSJ016 ORT Test Report.zip")));
        }

        [Test]
        public void 落地路径_报告名已带后缀不重复加()
        {
            string root = @"D:\ort";
            Assert.That(OrtUploadService.TargetPath(root, "报告.zip"), Is.EqualTo(Path.Combine(root, "报告.zip")));
            Assert.That(OrtUploadService.TargetPath(root, "报告.ZIP"), Is.EqualTo(Path.Combine(root, "报告.zip")));
        }

        [Test]
        public void 落地路径_共享根或报告名为空时返回空串()
        {
            Assert.That(OrtUploadService.TargetPath(null, "报告"), Is.Empty);
            Assert.That(OrtUploadService.TargetPath("   ", "报告"), Is.Empty);
            Assert.That(OrtUploadService.TargetPath(@"D:\ort", "  "), Is.Empty);
        }
    }
}
