using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Utils;
using System;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 报告两层校验的结论 → 计划表两个状态列的映射（对应「OK 即 Close、NG 即 Ongoing」）。
    /// 纯规则，不碰 Excel、不碰数据库。
    /// </summary>
    [TestFixture]
    public class ReportVerdictRulesTests
    {
        [Test]
        public void 判定通过_状况写Close()
        {
            Assert.That(ReportVerdictRules.PlanStatusOf(true), Is.EqualTo("Close"));
        }

        [Test]
        public void 判定不通过_状况写Ongoing()
        {
            Assert.That(ReportVerdictRules.PlanStatusOf(false), Is.EqualTo("Ongoing"));
        }

        [Test]
        public void 判定的状况值都在计划表允许的取值里()
        {
            Assert.That(Array.IndexOf(PlanValidation.ValidStatuses, ReportVerdictRules.PlanStatusClosed), Is.GreaterThanOrEqualTo(0));
            Assert.That(Array.IndexOf(PlanValidation.ValidStatuses, ReportVerdictRules.PlanStatusOngoing), Is.GreaterThanOrEqualTo(0));
        }

        [Test]
        public void 判定的报告状态值都是合法取值()
        {
            Assert.That(ReportStatusKind.IsValid(ReportVerdictRules.ReportStatusOf(true)), Is.True);
            Assert.That(ReportStatusKind.IsValid(ReportVerdictRules.ReportStatusOf(false)), Is.True);
        }

        [Test]
        public void 判定通过_报告状态为已完成()
        {
            Assert.That(ReportVerdictRules.ReportStatusOf(true), Is.EqualTo(ReportStatusKind.Complete));
        }

        [Test]
        public void 判定不通过_报告状态为进行中()
        {
            Assert.That(ReportVerdictRules.ReportStatusOf(false), Is.EqualTo(ReportStatusKind.InProgress));
        }

        [Test]
        public void 判定通过_说明里带测试项目数()
        {
            var result = new OrtReportCheckResult { Ok = true };
            result.Items.Add(new OrtReportTestItem { Name = "Thermal Shock Test" });
            result.Items.Add(new OrtReportTestItem { Name = "Burn In Test" });
            string note = ReportVerdictRules.NoteFor(result);
            Assert.That(note, Does.Contain("2"));
            Assert.That(note, Does.Contain("两层校验通过"));
        }

        [Test]
        public void 判定不通过_说明把两层原因拼起来()
        {
            var result = new OrtReportCheckResult { Ok = false };
            result.Issues.Add("第一层 TestStatus 1.1 Thermal Shock Test (第10行): TOTAL 为空");
            result.Issues.Add("第二层 缺少报告文件: 2.1 Conducted EMI Measurement");
            string note = ReportVerdictRules.NoteFor(result);
            Assert.That(note, Does.Contain("TOTAL 为空"));
            Assert.That(note, Does.Contain("缺少报告文件"));
            Assert.That(note, Does.Contain("；"));
        }

        [Test]
        public void 判定不通过但没有任何原因_也给一句兜底说明()
        {
            var result = new OrtReportCheckResult { Ok = false };
            Assert.That(ReportVerdictRules.NoteFor(result), Is.EqualTo("两层校验未通过"));
        }

        [Test]
        public void 说明太长会被截断并加省略号()
        {
            var result = new OrtReportCheckResult { Ok = false };
            for (int i = 0; i < 40; i++)
            {
                result.Issues.Add("第二层 缺少报告文件: 1." + i + " 很长的测试项目名称用来把说明撑长");
            }
            string note = ReportVerdictRules.NoteFor(result);
            Assert.That(note.Length, Is.LessThanOrEqualTo(461));
            Assert.That(note, Does.EndWith("…"));
        }

        [Test]
        public void 空结果_说明为空串()
        {
            Assert.That(ReportVerdictRules.NoteFor(null), Is.Empty);
        }

        [Test]
        public void TestStatus列标题_FAIL不能被FAILED或百分比说明列误命中()
        {
            // 真实模板：H5 = UNITS UNTESTED (FAILED IN PRIOR TESTS)，J5 = % OF FAIL，真正的列标题是 G6 = FAIL
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch("FAIL", "FAIL"), Is.True);
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch(" fail ", "FAIL"), Is.True);
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch("FAIL COUNT", "FAIL"), Is.True);
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch("UNITS UNTESTED\n(FAILED IN PRIOR TESTS)", "FAIL"), Is.False);
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch("% OF\nFAIL", "FAIL"), Is.False);
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch("FAILED", "FAIL"), Is.False);
        }

        [Test]
        public void TestStatus列标题_TOTAL只认整格或TOTAL开头()
        {
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch("TOTAL", "TOTAL"), Is.True);
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch("TOTAL\nUNITS", "TOTAL"), Is.True);
            Assert.That(OrtReportExcelService.IsStatusHeaderMatch("SUBTOTAL", "TOTAL"), Is.False);
        }
    }
}
