using NUnit.Framework;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;

namespace ORT一键报告.Tests
{
    /// <summary>eLab 报告状态判定：强匹配/机种+开始日期没命中时，用报告文件名里的工令兜底（唯一才采用）。</summary>
    [TestFixture]
    public class ElabStatusJobFallbackTests
    {
        private static Plan CreatePlan() => new Plan
        {
            Id = 364,
            JobNo = "RT260142",
            ModelName = "FSL020-00AG",
            StartDate = new DateTime(2026, 1, 30),
            EndDate = new DateTime(2026, 2, 8),
            TestItem = "ORT Rel Test For MP Stage",
        };

        private static OrtReportRecord Row(string file, string start = "20260130", string rowId = "ROW1") => new OrtReportRecord
        {
            RowId = rowId,
            PartNo = "FSL020-00AG",
            MoNo = "AH00L20A0058P07041",
            BarCode = "A01260404642500AGBFSL020",
            StartDate = start,
            EndDate = "20260210",
            FileName = file,
            FilePath = file + ".zip",
            FileVer = "A01",
        };

        [Test]
        public void 日期对不上时_报告文件名包含当前工令_仍识别为已上传()
        {
            // 日期明显超出容差（2026-02-10），机种+日期和领退强匹配都没有依据，只能靠文件名里的 RT260142
            Plan plan = CreatePlan();
            var rows = new[] { Row("FSL020-00AG ORT Test Report (WK2604)_RT260142", "20260210") };

            OrtElabStatusResult result = OrtElabMatchRules.EvaluatePlanStatus(plan, null, rows, toleranceDays: 0);

            Assert.That(result.Uploaded, Is.True);
            Assert.That(result.Status, Is.EqualTo(ReportStatusKind.Complete));
            Assert.That(result.Basis, Is.EqualTo("报告文件名工令"));
            Assert.That(result.Record.RowId, Is.EqualTo("ROW1"));
        }

        [Test]
        public void 工令必须完整匹配_不能被更长编号或前缀误配()
        {
            Plan plan = CreatePlan();
            var rows = new[]
            {
                Row("FSL020-00AG ORT Test Report (WK2604)_RT2601420", "20260210", "ROW2"),
                Row("FSL020-00AG ORT Test Report (WK2604)_XRT260142", "20260210", "ROW3"),
            };

            OrtElabStatusResult result = OrtElabMatchRules.EvaluatePlanStatus(plan, null, rows, toleranceDays: 0);

            Assert.That(result.Uploaded, Is.False);
            Assert.That(result.Note, Is.EqualTo("eLab 未查到匹配记录"));
        }

        [Test]
        public void 文件名含同一工令的多条记录_不唯一时不采用()
        {
            Plan plan = CreatePlan();
            var rows = new[]
            {
                Row("FSL020-00AG ORT Test Report (WK2604)_RT260142", "20260210", "ROW1"),
                Row("FSL020-00AG ORT Test Report (WK2605)_RT260142", "20260310", "ROW2"),
            };

            OrtElabStatusResult result = OrtElabMatchRules.EvaluatePlanStatus(plan, null, rows, toleranceDays: 0);

            Assert.That(result.Uploaded, Is.False);
            Assert.That(result.Note, Does.Contain("RT260142").And.Contain("无法唯一匹配"));
        }

        [Test]
        public void 日期正常命中时仍优先用机种加开始日期()
        {
            Plan plan = CreatePlan();
            var rows = new[] { Row("FSL020-00AG ORT Test Report (WK2604)_RT260142", "20260130") };

            OrtElabStatusResult result = OrtElabMatchRules.EvaluatePlanStatus(plan, null, rows, toleranceDays: 3);

            Assert.That(result.Uploaded, Is.True);
            Assert.That(result.Basis, Is.EqualTo("机种+开始日期"));
        }
    }
}
