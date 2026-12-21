using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ORT一键报告.Tests
{
    [TestFixture]
    public class OrtAutoUploadRulesTests
    {
        private static Plan Plan(long id = 1, string model = "MODEL-A", string start = "2026-05-19",
            string remark = null)
        {
            return new Plan
            {
                Id = id, ModelName = model, JobNo = "RT" + id, Remark = remark,
                StartDate = string.IsNullOrEmpty(start) ? (DateTime?)null : DateTime.Parse(start),
                TestItem = "Burn In", SampleSize = "60"
            };
        }

        private static Requisition Req(long id = 1, string model = "MODEL-A", string date = "2026-05-19",
            string work = "WO-1", string rt = null, string sn = "SN-1")
        {
            return new Requisition
            {
                Id = id, ModelName = model, RequisitionDate = DateTime.Parse(date), WorkOrder = work,
                ReturnRtOrder = rt, SN = sn, OutQty = "999"
            };
        }

        private static OrtReportRecord Elab(string model, string mo, string start, string bar = "SN-1",
            string internalSr = "", string file = "", string path = "")
        {
            return new OrtReportRecord
            {
                RowId = "ROW-" + mo, PartNo = model, MoNo = mo, StartDate = start, BarCode = bar,
                InternalSr = internalSr, FileName = file, FilePath = path, Result = "PASS"
            };
        }

        [Test]
        public void 配对_强匹配优先于同机种同日期的弱匹配()
        {
            Plan plan = Plan(remark: "领用 RT-9 / WORK-9");
            Requisition weak = Req(1, model: "MODEL-A", date: "2026-05-19", work: "OTHER");
            Requisition strong = Req(2, model: "OTHER-MODEL", date: "2026-05-18", work: "WORK-9", rt: "RT-9");
            List<Requisition> hits = OrtPlanPairRules.RequisitionsForPlan(plan, new[] { weak, strong });
            Assert.That(hits.Select(r => r.Id), Is.EquivalentTo(new[] { 2L }));
        }

        [Test]
        public void 配对_没有强匹配时退回机种加日期且可识别多条()
        {
            Plan plan = Plan(remark: "");
            Requisition r1 = Req(1); Requisition r2 = Req(2, work: "WO-2", sn: "SN-2");
            List<Requisition> hits = OrtPlanPairRules.RequisitionsForPlan(plan, new[] { r1, r2 });
            Assert.That(hits.Select(r => r.Id), Is.EquivalentTo(new[] { 1L, 2L }));
            Assert.That(OrtPlanPairRules.PlansForRequisition(r1, new[] { plan, Plan(2) }).Count, Is.EqualTo(2));
        }

        [Test]
        public void eLab强匹配_用工令WorkOrder与条码_条码可以是内控或外控()
        {
            Requisition req = Req(work: "WO-1\r\nWO-2", rt: "RT-1", sn: "SN-1\r\nSN-2");
            // ReturnRtOrder 不是工令，不能用来匹配
            Assert.That(OrtElabMatchRules.StrongMatches(new[] { Elab("MODEL-A", "RT-1", "20260519") }, req), Is.Empty);
            Assert.That(OrtElabMatchRules.StrongMatches(new[] { Elab("MODEL-A", "WO-2", "20260519") }, req),
                Has.Count.EqualTo(1));
            Assert.That(OrtElabMatchRules.StrongMatches(
                new[] { Elab("MODEL-A", "WO-1", "20260519", bar: "", internalSr: "SN-1") }, req),
                Has.Count.EqualTo(1));
        }

        [Test]
        public void 上传匹配_只看机种与开始日期且必须唯一()
        {
            List<OrtReportRecord> rows = new List<OrtReportRecord>
            {
                Elab("MODEL-A", "WO-1", "20260519"),
                Elab("MODEL-A", "WO-2", "20260519"),
                Elab("MODEL-B", "WO-3", "20260519")
            };
            Assert.That(OrtElabMatchRules.UploadMatches(rows, "MODEL-A", "2026/05/19"), Has.Count.EqualTo(2));
            Assert.That(OrtElabMatchRules.UploadMatches(rows, "MODEL-B", "2026-05-19"), Has.Count.EqualTo(1));
            Assert.That(OrtElabMatchRules.UploadMatches(rows, "MODEL-A", "20260520"), Is.Empty);
        }

        [Test]
        public void 报告状态_有记录但没有报告不算已上传()
        {
            Plan plan = Plan();
            Requisition req = Req();
            OrtElabStatusResult pending = OrtElabMatchRules.EvaluatePlanStatus(plan, req,
                new[] { Elab("MODEL-A", "WO-1", "20260519") });
            Assert.That(pending.Status, Is.EqualTo(ReportStatusKind.InProgress));
            Assert.That(pending.Note, Does.Contain("报告未上传"));

            OrtElabStatusResult done = OrtElabMatchRules.EvaluatePlanStatus(plan, req,
                new[] { Elab("MODEL-A", "WO-1", "20260519", file: "Report-A", path: "Report-A.zip") });
            Assert.That(done.Status, Is.EqualTo(ReportStatusKind.Complete));
            Assert.That(done.Basis, Is.EqualTo("工令+条码"));
        }

        [Test]
        public void 报告状态_强匹配不唯一或无条码时可退回机种加开始日期()
        {
            Plan plan = Plan();
            Requisition req = Req();
            List<OrtReportRecord> rows = new List<OrtReportRecord>
            {
                Elab("MODEL-A", "WO-1", "20260519", file: "A", path: "A.zip", bar: "SN-OTHER"),
                Elab("MODEL-A", "WO-9", "20260519", file: "B", path: "B.zip", bar: "SN-OTHER2")
            };
            // 两条记录都匹配弱规则（同机种同日期），应该判进行中
            OrtElabStatusResult weakMany = OrtElabMatchRules.EvaluatePlanStatus(plan, null, rows);
            Assert.That(weakMany.Status, Is.EqualTo(ReportStatusKind.InProgress));
            Assert.That(weakMany.Note, Does.Contain("2 条"));

            OrtElabStatusResult weakOne = OrtElabMatchRules.EvaluatePlanStatus(plan, null, new[] { rows[0] });
            Assert.That(weakOne.Status, Is.EqualTo(ReportStatusKind.Complete));
            Assert.That(weakOne.Basis, Is.EqualTo("机种+开始日期"));
        }

        [Test]
        public void 测试结果_由FAIL数量推_未知不猜()
        {
            Assert.That(ReportVerdictRules.TestResultOf(new[]
            {
                new OrtReportTestItem { FailText = "0" }, new OrtReportTestItem { FailText = "0.0" }
            }), Is.EqualTo("PASS"));
            Assert.That(ReportVerdictRules.TestResultOf(new[]
            {
                new OrtReportTestItem { FailText = "0" }, new OrtReportTestItem { FailText = "1" }
            }), Is.EqualTo("FAIL"));
            Assert.That(ReportVerdictRules.TestResultOf(new[]
            {
                new OrtReportTestItem { FailText = "" }
            }), Is.Empty);
            Assert.That(ReportVerdictRules.TestResultOf(new[]
            {
                new OrtReportTestItem { FailText = "N/A" }
            }), Is.Empty);
            Assert.That(ReportVerdictRules.TestResultOf(new[]
            {
                new OrtReportTestItem { FailText = "0" }, new OrtReportTestItem { FailText = "" }
            }), Is.Empty);
        }

        [Test]
        public void 上传清单_报告名与测试结果可以往返()
        {
            string path = Path.Combine(Path.GetTempPath(), "ort-auto-rules-" + Guid.NewGuid().ToString("N") + ".json");
            try
            {
                OrtReportPackageService.WriteUploadJson(new[]
                {
                    new OrtReportRow
                    {
                        Model = "MODEL-A", Folder = "Folder-A", Sn = "SN-1", StartDate = "20260519",
                        EndDate = "20260601", Zip = @"C:\temp\file.zip", ReportName = "Tool Report Name",
                        TestResult = "FAIL", Status = OrtReportStatus.Pending
                    }
                }, path, "", new string[0]);
                List<OrtReportRow> loaded = OrtReportPackageService.LoadManifest(path);
                Assert.That(loaded, Has.Count.EqualTo(1));
                Assert.That(loaded[0].ReportName, Is.EqualTo("Tool Report Name"));
                Assert.That(loaded[0].TestResult, Is.EqualTo("FAIL"));
                Assert.That(loaded[0].Folder, Is.EqualTo("Folder-A"));
            }
            finally
            {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Test]
        public void 上传预设默认值_测试人员为空且版本A01()
        {
            SapSettings settings = new SapSettings();
            Assert.That(settings.OrtTestUser, Is.Empty);
            Assert.That(settings.OrtReportVersion, Is.EqualTo("A01"));
            Assert.That(settings.OrtPackageOutDir, Is.EqualTo(OrtReportCheckService.DefaultPackageOutDir));
            Assert.That(OrtUploadService.ReportShareRoot, Is.EqualTo(@"\\bnt56\e-lab$\"));
        }

        [Test]
        public void 报告打包输出目录_未设置时用待审核初始报告目录()
        {
            Assert.That(OrtReportCheckService.ResolvePackageOutDir(new SapSettings { OrtPackageOutDir = "" }),
                Is.EqualTo(@"\\bnt56\品保部\ORT實驗資料\2. Reliability Test Report\1. 初始報告 (待審核)"));
            Assert.That(OrtReportCheckService.ResolvePackageOutDir(new SapSettings { OrtPackageOutDir = "   " }),
                Is.EqualTo(OrtReportCheckService.DefaultPackageOutDir));
        }

        [Test]
        public void 报告打包输出目录_有设置时优先用设置()
        {
            string custom = Path.Combine(Path.GetTempPath(), "ort-package-out");
            Assert.That(OrtReportCheckService.ResolvePackageOutDir(new SapSettings { OrtPackageOutDir = "  " + custom + "  " }),
                Is.EqualTo(custom));
        }

        [Test]
        public void 报告完成检查_Report子目录要上提一级()
        {
            string root = Path.Combine(Path.GetTempPath(), "ort-completion-root");
            ReportLink link = new ReportLink { ReportDir = Path.Combine(root, "Report") };
            Assert.That(OrtReportCheckService.ResolveReportFolder(link), Is.EqualTo(root));
            ReportLink rootLink = new ReportLink { ReportDir = root };
            Assert.That(OrtReportCheckService.ResolveReportFolder(rootLink), Is.EqualTo(root));
        }

        [Test]
        public void 报告完成检查_缺文件夹返回未找到且不写库()
        {
            string missing = Path.Combine(Path.GetTempPath(), "ort-completion-missing-" + Guid.NewGuid().ToString("N"));
            var item = OrtReportCheckService.CheckCompletion(
                new Plan { JobNo = "RT-TEST", ModelName = "MODEL-A", TestItem = "Burn In" },
                new ReportLink { ReportDir = Path.Combine(missing, "Report") });
            Assert.That(item.FolderExists, Is.False);
            Assert.That(item.Verdict, Is.EqualTo("未找到文件夹"));
            Assert.That(item.Message, Does.Contain("未找到报告文件夹"));
            Assert.That(item.Result.Ok, Is.False);
        }

        [Test]
        public void SIM621更新人员_优先用SAP和BAP个人工号而不是门户显示名()
        {
            // 门户登录后本程序账号名会是 "Lucas Li(B 李志斌)"（18 个字节），不能写进 VARCHAR2(8) 的 UPD_USER
            Assert.That(OrtRegistrationService.ResolveUpdUser("22400616", "Lucas Li(B 李志斌)", "APITECH"),
                Is.EqualTo("22400616"));
        }

        [Test]
        public void SIM621更新人员_没有个人工号时退到本地登录账号再退到共用账号()
        {
            Assert.That(OrtRegistrationService.ResolveUpdUser("", "22400616", "APITECH"), Is.EqualTo("22400616"));
            Assert.That(OrtRegistrationService.ResolveUpdUser("", "Lucas Li(B 李志斌)", "APITECH"), Is.EqualTo("APITECH"));
            Assert.That(OrtRegistrationService.ResolveUpdUser("", "李志斌", "共用账号太长"), Is.EqualTo(""));
        }
    }
}
