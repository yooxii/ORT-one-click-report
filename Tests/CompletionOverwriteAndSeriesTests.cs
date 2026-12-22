using NUnit.Framework;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ORT一键报告.Tests
{
    /// <summary>计划表右键「筛选同机种系列」：机种去掉首尾空白后的前 6 个字符相同的算同一系列。</summary>
    [TestFixture]
    public class PlanModelSeriesTests
    {
        [Test]
        public void 前六个字符相同的机种算同一系列_不区分大小写()
        {
            Assert.That(OrtPlanPairRules.ModelSeriesKey("FSJ015-EL2G"), Is.EqualTo("FSJ015"));
            Assert.That(OrtPlanPairRules.ModelSeriesKey("  fsj015-other  "), Is.EqualTo("fsj015"));
            Assert.That(OrtPlanPairRules.SameModelSeries("FSJ015-EL2G", "fsj015-AB12"), Is.True);
            Assert.That(OrtPlanPairRules.SameModelSeries("FSJ015-EL2G", "FSJ016-EL2G"), Is.False);
            Assert.That(OrtPlanPairRules.SameModelSeries("FSJ015-EL2G", "FSJ01"), Is.False);
        }

        [Test]
        public void 短机种_空机种_不会误算同系列()
        {
            Assert.That(OrtPlanPairRules.ModelSeriesKey("ABC"), Is.EqualTo("ABC"));
            Assert.That(OrtPlanPairRules.SameModelSeries("ABC", "abc"), Is.True);
            Assert.That(OrtPlanPairRules.SameModelSeries("", ""), Is.False);
            Assert.That(OrtPlanPairRules.SameModelSeries("   ", "ABC"), Is.False);
        }
    }

    /// <summary>打开「检查完成情况」时判断 eLab 是否已有压缩包：用于把按钮换成「覆盖上传」。</summary>
    [TestFixture]
    public class OrtReportCompletionElabRulesTests
    {
        private static Plan Plan(long id, string model, int day) => new Plan
        {
            Id = id,
            ModelName = model,
            StartDate = new DateTime(2026, 12, day),
        };

        private static Requisition Req(string model, string workOrder, string sn, int day) => new Requisition
        {
            ModelName = model,
            WorkOrder = workOrder,
            SN = sn,
            RequisitionDate = new DateTime(2026, 12, day),
        };

        private static OrtReportRecord Record(string model, string fileName, string fileNameOrPath = null) => new OrtReportRecord
        {
            RowId = "RID1",
            PartNo = model,
            MoNo = "WO1",
            BarCode = "SN1",
            StartDate = "20261201",
            FileName = fileName,
            FilePath = fileNameOrPath ?? fileName,
            FileVer = "A01",
        };

        [Test]
        public void eLab已上传且有压缩包_返回现有记录供覆盖上传()
        {
            var plans = new[] { Plan(1, "FSJ015-EL2G", 1) };
            var reqs = new[] { Req("FSJ015-EL2G", "WO1", "SN1", 1) };
            var rows = new[] { Record("FSJ015-EL2G", "ReportA.zip") };

            Dictionary<long, OrtReportRecord> map = OrtReportCompletionElabRules.UploadedRecords(plans, reqs, rows);

            Assert.That(map.ContainsKey(1), Is.True);
            Assert.That(map[1].FileName, Is.EqualTo("ReportA.zip"));
            Assert.That(map[1].FileVer, Is.EqualTo("A01"));
        }

        [Test]
        public void eLab记录没有FileName或FilePath_不算已有压缩包()
        {
            var plans = new[] { Plan(1, "FSJ015-EL2G", 1) };
            var reqs = new[] { Req("FSJ015-EL2G", "WO1", "SN1", 1) };
            var noName = new[] { new OrtReportRecord { RowId = "R1", PartNo = "FSJ015-EL2G", MoNo = "WO1", BarCode = "SN1", StartDate = "20261201", FileName = "", FilePath = "x.zip" } };
            var noPath = new[] { new OrtReportRecord { RowId = "R2", PartNo = "FSJ015-EL2G", MoNo = "WO1", BarCode = "SN1", StartDate = "20261201", FileName = "x.zip", FilePath = "" } };

            Assert.That(OrtReportCompletionElabRules.UploadedRecords(plans, reqs, noName), Is.Empty);
            Assert.That(OrtReportCompletionElabRules.UploadedRecords(plans, reqs, noPath), Is.Empty);
        }

        [Test]
        public void 工令条码匹配不到时_退回机种加开始日期唯一匹配()
        {
            var plans = new[] { Plan(2, "FSM100-A", 2) };
            var rows = new[]
            {
                new OrtReportRecord { RowId = "R3", PartNo = "FSM100-A", StartDate = "20261202", FileName = "R3.zip", FilePath = "R3.zip", FileVer = "A02" }
            };

            Dictionary<long, OrtReportRecord> map = OrtReportCompletionElabRules.UploadedRecords(plans, Array.Empty<Requisition>(), rows);

            Assert.That(map.ContainsKey(2), Is.True);
            Assert.That(map[2].FileName, Is.EqualTo("R3.zip"));
            Assert.That(map[2].FileVer, Is.EqualTo("A02"));
        }

        [Test]
        public void 同机种同开始日期多条或没有记录_不显示覆盖上传()
        {
            var plans = new[] { Plan(3, "FSM200-B", 3) };
            var rows = new[]
            {
                new OrtReportRecord { RowId = "R4", PartNo = "FSM200-B", StartDate = "20261203", FileName = "R4.zip", FilePath = "R4.zip" },
                new OrtReportRecord { RowId = "R5", PartNo = "FSM200-B", StartDate = "20261203", FileName = "R5.zip", FilePath = "R5.zip" },
            };

            Assert.That(OrtReportCompletionElabRules.UploadedRecords(plans, Array.Empty<Requisition>(), rows), Is.Empty);
            Assert.That(OrtReportCompletionElabRules.UploadedRecords(plans, Array.Empty<Requisition>(), Array.Empty<OrtReportRecord>()), Is.Empty);
        }

        [Test]
        public void 检查不通过_报告状态进行中与状况Ongoing对应()
        {
            Assert.That(ReportVerdictRules.PlanStatusOf(false), Is.EqualTo("Ongoing"));
            Assert.That(ReportVerdictRules.ReportStatusOf(false), Is.EqualTo(ReportStatusKind.InProgress));
            Assert.That(ReportStatusKind.InProgress, Is.EqualTo("进行中"));
        }
    }
}
