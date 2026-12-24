using NUnit.Framework;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 计划↔领退新配对规则：工令 token 精确匹配 + 覆盖率 + 日期评分；
    /// 一条领退可对多条计划；同分/冲突交给人工；人工指定优先。
    /// 用手册图一/图二的 FSP003-EL0G 实际资料做回归。
    /// </summary>
    [TestFixture]
    public class OrtPlanPairingTests
    {
        private static Plan Plan(long id, string jobNo, string remark, string model = "FSP003-EL0G", int year = 2026, int month = 1, int day = 1)
            => new Plan { Id = id, JobNo = jobNo, ModelName = model, Remark = remark, StartDate = new DateTime(year, month, day), TestItem = "ORT", SampleSize = "3" };

        private static Requisition Req(long id, string no, DateTime date, string workOrder, string model = "FSP003-EL0G", string rt = null, string sn = "SN-1")
            => new Requisition { Id = id, RequisitionNo = no, ModelName = model, RequisitionDate = date, WorkOrder = workOrder, ReturnRtOrder = rt, SN = sn };

        private static (List<Plan> plans, List<Requisition> reqs) Fsp003()
        {
            var reqs = new List<Requisition>
            {
                Req(269, "T01260100186", new DateTime(2026, 1, 15), "AH00P0030013P07015", rt: "RTAH2601017"),
                Req(291, "T01260200318", new DateTime(2026, 2, 26), "AH00P0030015P07062", rt: "RTAH2602003"),
                Req(326, "T01260300156", new DateTime(2026, 3, 23), "AH00P0030023P01121", rt: "RTAH260320"),
                Req(342, "T01260400392", new DateTime(2026, 4, 13), "AH00P0030021P01135\nAH00P0030023P01121", rt: "RTAH260410"),
                Req(457, "T01260701905", new DateTime(2026, 7, 27), "AH00P0030024P01301", rt: "RTAH260719"),
                Req(605, "T01261101494", new DateTime(2026, 11, 24), "AH00P0030028P01472\nAH00P0030028P01471", rt: "RTAH261128"),
            };
            var plans = new List<Plan>
            {
                Plan(348, "RT260126", "AH00P0030013P07015", year: 2026, month: 1, day: 15),
                Plan(375, "RT260205", null, year: 2026, month: 2, day: 26),
                Plan(419, "RT260334", "AH00P0030023P01121", year: 2026, month: 3, day: 23),
                Plan(441, "RT260413", "AH00P0030021P01135\nAH00P0030023P01121", year: 2026, month: 4, day: 13),
                Plan(582, "RT260729", "AH00P0030024P01301", year: 2026, month: 7, day: 27),
                Plan(748, "RT261134", "AH00P0030028P01472\nAH00P0030028P01471", year: 2026, month: 11, day: 24),
            };
            return (plans, reqs);
        }

        [Test]
        public void FSP003_共用工令P01121的RT260334与RT260413_各自唯一配对()
        {
            var (plans, reqs) = Fsp003();
            Assert.That(OrtPlanPairing.Resolve(plans.First(p => p.JobNo == "RT260334"), plans, reqs).RequisitionNo,
                Is.EqualTo("T01260300156"));
            Assert.That(OrtPlanPairing.Resolve(plans.First(p => p.JobNo == "RT260413"), plans, reqs).RequisitionNo,
                Is.EqualTo("T01260400392"));
        }

        [Test]
        public void FSP003_其余计划与空备注日期兜底_全部配对正确()
        {
            var (plans, reqs) = Fsp003();
            var expected = new Dictionary<string, string>
            {
                ["RT260126"] = "T01260100186",
                ["RT260205"] = "T01260200318",
                ["RT260334"] = "T01260300156",
                ["RT260413"] = "T01260400392",
                ["RT260729"] = "T01260701905",
                ["RT261134"] = "T01261101494",
            };
            foreach (Plan plan in plans)
            {
                OrtPlanPairingResult result = OrtPlanPairing.Resolve(plan, plans, reqs);
                Assert.That(result.IsResolved, Is.True, plan.JobNo + "：" + result.Reason);
                Assert.That(result.RequisitionNo, Is.EqualTo(expected[plan.JobNo]), plan.JobNo + "：" + result.Reason);
            }
        }

        [Test]
        public void 一条领退可被同批多条计划共用_不再因反向多条而失败()
        {
            var req = Req(1, "REQ-1", new DateTime(2026, 12, 1), "WO-1", model: "M1", sn: "SN-1");
            var p1 = Plan(11, "RT1", "WO-1", model: "M1", month: 12, day: 1);
            p1.TestItem = "Amazon All ORT";
            var p2 = Plan(12, "RT2", "WO-1", model: "M1", month: 12, day: 1);
            p2.TestItem = "For AMZ Burn In";
            var plans = new[] { p1, p2 };
            var reqs = new[] { req };
            Assert.That(OrtPlanPairing.Resolve(p1, plans, reqs).RequisitionNo, Is.EqualTo("REQ-1"));
            Assert.That(OrtPlanPairing.Resolve(p2, plans, reqs).RequisitionNo, Is.EqualTo("REQ-1"));
            Assert.That(OrtPlanPairing.ResolvedPlansForRequisition(req, plans, reqs).Select(p => p.JobNo),
                Is.EquivalentTo(new[] { "RT1", "RT2" }));
        }

        [Test]
        public void 多条计划抢同一领退_更符合日期的计划优先_另一条交给人工()
        {
            var req = Req(1, "REQ-1", new DateTime(2026, 3, 5), "WO-SHARED", model: "M1", sn: "SN-1");
            var early = Plan(11, "RT261", "WO-SHARED", model: "M1", month: 2, day: 27);
            var exact = Plan(12, "RT262", "WO-SHARED", model: "M1", month: 3, day: 5);
            var plans = new[] { early, exact };
            var reqs = new[] { req };
            Assert.That(OrtPlanPairing.Resolve(exact, plans, reqs).State, Is.EqualTo(OrtPlanPairingState.Resolved));
            OrtPlanPairingResult result = OrtPlanPairing.Resolve(early, plans, reqs);
            Assert.That(result.State, Is.EqualTo(OrtPlanPairingState.Conflict));
            Assert.That(result.IsResolved, Is.False);
            Assert.That(result.Reason, Does.Contain("RT262"));
        }

        [Test]
        public void 同分多领退不猜_人工绑定优先且绑定丢失要提示()
        {
            var r1 = Req(1, "REQ-1", new DateTime(2026, 5, 19), "WO-1", model: "M1", sn: "SN-1");
            var r2 = Req(2, "REQ-2", new DateTime(2026, 5, 19), "WO-1", model: "M1", sn: "SN-2");
            var plan = Plan(11, "RT1", "WO-1", model: "M1", month: 5, day: 19);
            var plans = new[] { plan };
            var reqs = new[] { r1, r2 };
            OrtPlanPairingResult ambiguous = OrtPlanPairing.Resolve(plan, plans, reqs);
            Assert.That(ambiguous.State, Is.EqualTo(OrtPlanPairingState.Ambiguous));
            Assert.That(ambiguous.IsResolved, Is.False);
            Assert.That(ambiguous.Candidates.Select(c => c.RequisitionNo), Is.EquivalentTo(new[] { "REQ-1", "REQ-2" }));

            plan.ManualRequisitionId = 2;
            OrtPlanPairingResult manual = OrtPlanPairing.Resolve(plan, plans, reqs);
            Assert.That(manual.IsResolved, Is.True);
            Assert.That(manual.IsManual, Is.True);
            Assert.That(manual.RequisitionNo, Is.EqualTo("REQ-2"));

            plan.ManualRequisitionId = 999;
            OrtPlanPairingResult missing = OrtPlanPairing.Resolve(plan, plans, reqs);
            Assert.That(missing.State, Is.EqualTo(OrtPlanPairingState.ManualMissing));
            Assert.That(missing.Reason, Does.Contain("已不存在"));
        }

        [Test]
        public void 工令按整token精确匹配_不因更长编号或相邻文字误配()
        {
            var req = Req(1, "REQ-1", new DateTime(2026, 5, 19), "AH00P0030023P01121", model: "M1", sn: "SN-1");
            var plan = Plan(11, "RT1", "AH00P0030023P01121X / 工令備註", model: "M1", month: 5, day: 19);
            // 日期同一天仍有兜底候选；把日期改开才能验证 token 不误配
            plan.StartDate = new DateTime(2026, 6, 20);
            var result = OrtPlanPairing.Resolve(plan, new[] { plan }, new[] { req });
            Assert.That(result.State, Is.EqualTo(OrtPlanPairingState.NoCandidate));
        }

        [Test]
        public void 多工令领退按覆盖率消歧_全命中优先于只中一个()
        {
            var rBoth = Req(1, "REQ-BOTH", new DateTime(2026, 4, 13), "AH00P0030021P01135\nAH00P0030023P01121", model: "M1", sn: "SN-1");
            var rOne = Req(2, "REQ-ONE", new DateTime(2026, 4, 13), "AH00P0030023P01121", model: "M1", sn: "SN-2");
            var plan = Plan(11, "RT1", "AH00P0030021P01135\nAH00P0030023P01121", model: "M1", month: 4, day: 13);
            var result = OrtPlanPairing.Resolve(plan, new[] { plan }, new[] { rOne, rBoth });
            Assert.That(result.IsResolved, Is.True);
            Assert.That(result.RequisitionNo, Is.EqualTo("REQ-BOTH"));
            Assert.That(result.Candidates.First(c => c.RequisitionNo == "REQ-BOTH").Score.WorkOrderHits, Is.EqualTo(2));
            Assert.That(result.Candidates.First(c => c.RequisitionNo == "REQ-ONE").Score.WorkOrderHits, Is.EqualTo(1));
        }

        /* --------------------------- eLab 记录分层定位 --------------------------- */

        private static OrtReportRecord Row(string rowId, string mo, string start, string file, string bar = "SN-1", string model = "M1")
            => new OrtReportRecord
            {
                RowId = rowId, PartNo = model, MoNo = mo, BarCode = bar, StartDate = start, FileName = file, FilePath = file + ".zip",
                Result = "PASS", FileVer = "A01",
            };

        [Test]
        public void 一条领退对多条计划_按报告文件名里的计划工令区分eLab记录()
        {
            var req = Req(1, "REQ-1", new DateTime(2026, 12, 1), "WO-1", model: "M1", sn: "SN-1");
            Plan p1 = Plan(11, "RT260101", "WO-1", model: "M1", month: 12, day: 1);
            Plan p2 = Plan(12, "RT260102", "WO-1", model: "M1", month: 12, day: 1);
            var rows = new[]
            {
                Row("R1", "WO-1", "20261201", "Report_RT260101.zip"),
                Row("R2", "WO-1", "20261201", "Report_RT260102.zip"),
            };
            OrtElabResolution r1 = OrtElabMatchRules.ResolveForPlan(p1, req, rows, 0);
            OrtElabResolution r2 = OrtElabMatchRules.ResolveForPlan(p2, req, rows, 0);
            Assert.That(r1.Record?.RowId, Is.EqualTo("R1"));
            Assert.That(r2.Record?.RowId, Is.EqualTo("R2"));
            Assert.That(r1.Ambiguous, Is.False);
            Assert.That(r2.Ambiguous, Is.False);
        }

        [Test]
        public void eLab同工令条码多份_无计划工令时按日期窗口缩窄_同窗口仍多条交人工()
        {
            var req = Req(1, "REQ-1", new DateTime(2026, 12, 1), "WO-1", model: "M1", sn: "SN-1");
            Plan plan = Plan(11, "RT1", "WO-1", model: "M1", month: 12, day: 1);
            var differentDates = new[]
            {
                Row("R1", "WO-1", "20261201", "A.zip"),
                Row("R2", "WO-1", "20261210", "B.zip"),
            };
            OrtElabResolution byDate = OrtElabMatchRules.ResolveForPlan(plan, req, differentDates, 3);
            Assert.That(byDate.Record?.RowId, Is.EqualTo("R1"));
            Assert.That(byDate.Basis, Is.EqualTo("工令+条码+开始日期"));

            var sameWindow = new[]
            {
                Row("R1", "WO-1", "20261201", "A.zip"),
                Row("R2", "WO-1", "20261202", "B.zip"),
            };
            OrtElabResolution ambiguous = OrtElabMatchRules.ResolveForPlan(plan, req, sameWindow, 3);
            Assert.That(ambiguous.Record, Is.Null);
            Assert.That(ambiguous.Ambiguous, Is.True);
            Assert.That(ambiguous.Candidates.Select(r => r.RowId), Is.EquivalentTo(new[] { "R1", "R2" }));
            OrtElabStatusResult status = OrtElabMatchRules.EvaluatePlanStatus(plan, req, sameWindow, 3);
            Assert.That(status.Uploaded, Is.False);
            Assert.That(status.Note, Does.Contain("无法唯一匹配"));
            Assert.That(status.Candidates.Count, Is.EqualTo(2));
        }

        [Test]
        public void eLab人工指定ROWID最高优先_找不到要提示不静默改配()
        {
            var req = Req(1, "REQ-1", new DateTime(2026, 12, 1), "WO-1", model: "M1", sn: "SN-1");
            Plan plan = Plan(11, "RT1", "WO-1", model: "M1", month: 12, day: 1);
            plan.ManualElabRowId = "R2";
            var rows = new[]
            {
                Row("R1", "WO-1", "20261201", "Report_RT1.zip"),
                Row("R2", "WO-OTHER", "20261120", "Manual_pick.zip"),
            };
            OrtElabResolution manual = OrtElabMatchRules.ResolveForPlan(plan, req, rows, 0);
            Assert.That(manual.Record?.RowId, Is.EqualTo("R2"));
            Assert.That(manual.Basis, Is.EqualTo("人工指定 eLab 记录"));

            plan.ManualElabRowId = "R-NOT-EXIST";
            OrtElabResolution missing = OrtElabMatchRules.ResolveForPlan(plan, req, rows, 0);
            Assert.That(missing.Record, Is.Null);
            Assert.That(missing.Note, Does.Contain("人工指定的 eLab 记录"));
            Assert.That(missing.Note, Does.Contain("未在本次查询结果中找到"));
        }

        [Test]
        public void 报告状态与完成情况检查_同领退多计划各自识别自己的报告()
        {
            var req = Req(1, "REQ-1", new DateTime(2026, 12, 1), "WO-1", model: "M1", sn: "SN-1");
            Plan p1 = Plan(11, "RT260101", "WO-1", model: "M1", month: 12, day: 1);
            Plan p2 = Plan(12, "RT260102", "WO-1", model: "M1", month: 12, day: 1);
            var plans = new[] { p1, p2 };
            var reqs = new[] { req };
            var rows = new[]
            {
                Row("R1", "WO-1", "20261201", "Report_RT260101.zip"),
                Row("R2", "WO-1", "20261201", "Report_RT260102.zip"),
            };
            Assert.That(OrtElabMatchRules.EvaluatePlanStatus(p1, req, rows, 0).Record?.RowId, Is.EqualTo("R1"));
            Assert.That(OrtElabMatchRules.EvaluatePlanStatus(p2, req, rows, 0).Record?.RowId, Is.EqualTo("R2"));
            Dictionary<long, OrtReportRecord> map = OrtReportCompletionElabRules.UploadedRecords(plans, reqs, rows, 0);
            Assert.That(map[11].RowId, Is.EqualTo("R1"));
            Assert.That(map[12].RowId, Is.EqualTo("R2"));
        }
    }
}
