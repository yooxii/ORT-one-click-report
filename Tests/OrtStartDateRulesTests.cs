using NUnit.Framework;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ORT一键报告.Tests
{
    /// <summary>报告开始日期与计划开始日期：可晚一点（允许范围内），但绝不能早于计划开始日期。</summary>
    [TestFixture]
    public class OrtStartDateRulesTests
    {
        [Test]
        public void 同一天或晚在允许范围内_通过_且晚的天数有说明()
        {
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "20260115", 3, out string same), Is.True);
            Assert.That(same, Is.Empty);
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "20260116", 3, out string one), Is.True);
            Assert.That(one, Does.Contain("晚 1 天").And.Contain("允许范围内"));
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "2026/01/18", 3, out string three), Is.True);
            Assert.That(three, Does.Contain("晚 3 天"));
        }

        [Test]
        public void 早于计划开始日期_一天都不允许()
        {
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "20260114", 3, out string reason), Is.False);
            Assert.That(reason, Does.Contain("早于计划开始日 20260115").And.Contain("不允许早于计划开始日期"));
            // 即使是 0 天容差，同一天仍允许
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "20260115", 0, out _), Is.True);
        }

        [Test]
        public void 晚于计划开始日期超出允许天数_不通过()
        {
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "20260119", 3, out string reason), Is.False);
            Assert.That(reason, Does.Contain("晚 4 天").And.Contain("超过允许的 3 天"));
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "20260116", 0, out string zero), Is.False);
            Assert.That(zero, Does.Contain("超过允许的 0 天"));
        }

        [Test]
        public void 日期缺失或无法识别_不通过并说明()
        {
            Assert.That(OrtStartDateRules.IsReportStartAllowed("", "20260116", 3, out string a), Is.False);
            Assert.That(a, Does.Contain("计划开始日期"));
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "", 3, out string b), Is.False);
            Assert.That(b, Does.Contain("报告开始日期"));
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "20260116", -5, out string c), Is.False);
            Assert.That(c, Does.Contain("超过允许的 0 天"), "负的容差按 0 处理");
            Assert.That(OrtStartDateRules.IsReportStartAllowed("20260115", "20260115", -5, out _), Is.True,
                "负的容差按 0 处理，同一天仍允许");
        }

        [Test]
        public void 上传匹配_允许eLab记录比报告开始日早一点_不允许比报告晚()
        {
            var rows = new List<OrtReportRecord>
            {
                new OrtReportRecord { PartNo = "MODEL-A", StartDate = "20260115" },
            };
            Assert.That(OrtElabMatchRules.UploadMatches(rows, "MODEL-A", "20260116", 3), Has.Count.EqualTo(1));
            Assert.That(OrtElabMatchRules.UploadMatches(rows, "MODEL-A", "20260118", 3), Has.Count.EqualTo(1));
            Assert.That(OrtElabMatchRules.UploadMatches(rows, "MODEL-A", "20260119", 3), Is.Empty, "差 4 天超过允许");
            Assert.That(OrtElabMatchRules.UploadMatches(rows, "MODEL-A", "20260115", 3), Has.Count.EqualTo(1));
            Assert.That(OrtElabMatchRules.UploadMatches(rows, "MODEL-A", "20260114", 3), Is.Empty,
                "eLab 记录比报告开始日晚 = 报告早于计划，不允许");
        }

        [Test]
        public void 计划状态匹配_只有工令条码不中时按允许范围退回机种加开始日期()
        {
            var plan = new Plan { Id = 7, ModelName = "MODEL-A", StartDate = new DateTime(2026, 1, 15) };
            var rows = new List<OrtReportRecord>
            {
                new OrtReportRecord
                {
                    RowId = "R1", PartNo = "MODEL-A", StartDate = "20260116",
                    FileName = "Report-A", FilePath = "Report-A.zip"
                },
            };
            OrtElabStatusResult matched = OrtElabMatchRules.EvaluatePlanStatus(plan, null, rows, toleranceDays: 3);
            Assert.That(matched.Uploaded, Is.True);
            Assert.That(matched.Basis, Is.EqualTo("机种+开始日期"));
            Assert.That(matched.Record.StartDate, Is.EqualTo("20260116"));

            OrtElabStatusResult strict = OrtElabMatchRules.EvaluatePlanStatus(plan, null, rows, toleranceDays: 0);
            Assert.That(strict.Uploaded, Is.False);
            Assert.That(strict.Note, Does.Contain("未查到匹配记录"));

            var earlier = new List<OrtReportRecord>
            {
                new OrtReportRecord { RowId = "R2", PartNo = "MODEL-A", StartDate = "20260114", FileName = "a", FilePath = "a.zip" },
            };
            Assert.That(OrtElabMatchRules.EvaluatePlanStatus(plan, null, earlier, toleranceDays: 3).Uploaded, Is.False,
                "eLab 记录早于计划开始日期不匹配");
        }
    }
}
