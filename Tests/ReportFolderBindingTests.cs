using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ORT一键报告.Tests
{
    /// <summary>计划表右键「指定目录作为报告文件夹」的校验：机种、工令、Report 子目录、顶层概览文档都要对得上。</summary>
    [TestFixture]
    public class ReportFolderBindingTests
    {
        private static Plan NewPlan(string jobNo, string model) => new Plan { JobNo = jobNo, ModelName = model };

        [Test]
        public void 选择报告根文件夹_机种工令相符_返回Report子目录和概览文件()
        {
            string root = NewTempDir("ort-bind-ok-");
            try
            {
                string folder = Path.Combine(root, "FSH092-4B0G ORT Report (WK2626)_RT260702");
                string report = CreateValidFolder(folder, "FSH092-4B0G ORT Report (WK2626)_RT260702.xlsx");

                ReportLink link = ReportFolderBinding.Resolve(folder, NewPlan("RT260702", "FSH092-4B0G"), out string error);

                Assert.That(error, Is.Null);
                Assert.That(link, Is.Not.Null);
                Assert.That(link.JobNo, Is.EqualTo("RT260702"));
                Assert.That(link.ReportDir, Is.EqualTo(report));
                Assert.That(link.OverviewFile, Is.EqualTo(Path.Combine(folder, "FSH092-4B0G ORT Report (WK2626)_RT260702.xlsx")));
                Assert.That(link.IsManual, Is.True);
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 直接选择Report子目录_也能认出并定位顶层概览文件()
        {
            string root = NewTempDir("ort-bind-sub-");
            try
            {
                string folder = Path.Combine(root, "FSH092-4B0G ORT Report (WK2626)_RT260702");
                string report = CreateValidFolder(folder, "FSH092-4B0G ORT Test Report.xlsx");

                ReportLink link = ReportFolderBinding.Resolve(report, NewPlan("RT260702", "FSH092-4B0G"), out string error);

                Assert.That(error, Is.Null);
                Assert.That(link, Is.Not.Null);
                Assert.That(link.ReportDir, Is.EqualTo(report));
                Assert.That(link.OverviewFile, Is.EqualTo(Path.Combine(folder, "FSH092-4B0G ORT Test Report.xlsx")));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 机种不一致_拒绝指定()
        {
            string root = NewTempDir("ort-bind-model-");
            try
            {
                string folder = Path.Combine(root, "FSH092-4B0G ORT Test Report_RT260702");
                CreateValidFolder(folder, "FSH092-4B0G ORT Test Report.xlsx");

                ReportLink link = ReportFolderBinding.Resolve(folder, NewPlan("RT260702", "FSH092-4B0H"), out string error);

                Assert.That(link, Is.Null);
                Assert.That(error, Does.Contain("机种").And.Contain("FSH092-4B0G").And.Contain("FSH092-4B0H"));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 同机种但工令不一致_拒绝指定()
        {
            string root = NewTempDir("ort-bind-job-");
            try
            {
                string folder = Path.Combine(root, "FSH092-4B0G ORT Test Report (WK2626)_RT260799");
                CreateValidFolder(folder, "FSH092-4B0G ORT Test Report (WK2626)_RT260799.xlsx");

                ReportLink link = ReportFolderBinding.Resolve(folder, NewPlan("RT260702", "FSH092-4B0G"), out string error);

                Assert.That(link, Is.Null);
                Assert.That(error, Does.Contain("工令").And.Contain("RT260799").And.Contain("RT260702"));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 顶层有两份概览文档_拒绝指定并提示保留一份()
        {
            string root = NewTempDir("ort-bind-two-");
            try
            {
                string folder = Path.Combine(root, "FSH092-4B0G ORT Report (WK2626)_RT260702");
                CreateValidFolder(folder, "FSH092-4B0G ORT Test Report (WK2626)_RT260702.xlsx");
                WriteOverview(Path.Combine(folder, "FSH092-4B0G ORT Report (WK2626)_RT260702.xlsx"));

                ReportLink link = ReportFolderBinding.Resolve(folder, NewPlan("RT260702", "FSH092-4B0G"), out string error);

                Assert.That(link, Is.Null);
                Assert.That(error, Does.Contain("多个报告概览文档").And.Contain("请只保留一份"));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 没有Report子目录或没有概览数据_拒绝指定()
        {
            string root = NewTempDir("ort-bind-bad-");
            try
            {
                string noReport = Path.Combine(root, "FSH092-4B0G ORT Test Report_RT260702");
                Directory.CreateDirectory(noReport);
                WriteOverview(Path.Combine(noReport, "FSH092-4B0G ORT Test Report.xlsx"));
                ReportLink link1 = ReportFolderBinding.Resolve(noReport, NewPlan("RT260702", "FSH092-4B0G"), out string error1);
                Assert.That(link1, Is.Null);
                Assert.That(error1, Does.Contain("Report 子文件夹"));

                string noOverview = Path.Combine(root, "FSH092-4B0G ORT Test Report_RT260703");
                Directory.CreateDirectory(Path.Combine(noOverview, "Report"));
                WritePlainWorkbook(Path.Combine(noOverview, "FSH092-4B0G ORT Test Report.xlsx"));
                ReportLink link2 = ReportFolderBinding.Resolve(noOverview, NewPlan("RT260703", "FSH092-4B0G"), out string error2);
                Assert.That(link2, Is.Null);
                Assert.That(error2, Does.Contain("TestStatus").And.Contain("Waterfall"));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 机种一致且名称里没有工令_按机种放行()
        {
            string root = NewTempDir("ort-bind-nojob-");
            try
            {
                string folder = Path.Combine(root, "FSH092-4B0G_report");
                CreateValidFolder(folder, "FSH092-4B0G ORT Report.xlsx");

                ReportLink link = ReportFolderBinding.Resolve(folder, NewPlan("RT260702", "FSH092-4B0G"), out string error);

                Assert.That(error, Is.Null);
                Assert.That(link, Is.Not.Null);
                Assert.That(link.JobNo, Is.EqualTo("RT260702"));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 自动扫描结果与手动指定合并_同工令保留手动_其它工令保留自动()
        {
            List<ReportLink> auto = new()
            {
                new ReportLink { JobNo = "RT260702", ReportDir = @"Z:\auto\RT260702\Report" },
                new ReportLink { JobNo = "RT260703", ReportDir = @"Z:\auto\RT260703\Report" },
            };
            List<ReportLink> manual = new()
            {
                new ReportLink { JobNo = "RT260702", ReportDir = @"Z:\manual\RT260702\Report", IsManual = true },
                new ReportLink { JobNo = "QRT260800", ReportDir = @"Z:\manual\QRT260800\Report", IsManual = true },
            };
            List<ReportLink> merged = ReportFolderBinding.PreferManualLinks(auto, manual);
            Assert.That(merged.Select(l => l.JobNo), Is.EquivalentTo(new[] { "RT260702", "RT260703", "QRT260800" }));
            Assert.That(merged.Single(l => l.JobNo == "RT260702").ReportDir, Is.EqualTo(@"Z:\manual\RT260702\Report"));
            Assert.That(merged.Single(l => l.JobNo == "RT260703").ReportDir, Is.EqualTo(@"Z:\auto\RT260703\Report"));
        }

        private static string CreateValidFolder(string folder, string overviewName)
        {
            string report = Path.Combine(folder, "Report");
            Directory.CreateDirectory(report);
            WriteOverview(Path.Combine(folder, overviewName));
            return report;
        }

        private static string NewTempDir(string prefix)
        {
            string path = Path.Combine(Path.GetTempPath(), prefix + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(path);
            return path;
        }

        private static void TryDelete(string root)
        {
            for (int i = 0; i < 3; i++)
            {
                try
                {
                    if (Directory.Exists(root)) Directory.Delete(root, true);
                    return;
                }
                catch
                {
                    System.Threading.Thread.Sleep(100);
                }
            }
        }

        private static void WriteOverview(string path)
        {
            using IWorkbook wb = new XSSFWorkbook();
            ISheet status = wb.CreateSheet("TestStatus");
            ISheet wf = wb.CreateSheet("Waterfall");
            IRow header = status.CreateRow(0);
            header.CreateCell(1).SetCellValue("SUB NO.");
            header.CreateCell(2).SetCellValue("TEST ITEMS");
            header.CreateCell(3).SetCellValue("UNITS UNDER TEST");
            header.CreateCell(4).SetCellValue("TOTAL");
            header.CreateCell(5).SetCellValue("FAIL");
            IRow row = status.CreateRow(1);
            row.CreateCell(1).SetCellValue("1.1");
            row.CreateCell(2).SetCellValue("Thermal Shock Test");
            row.CreateCell(3).SetCellValue(3);
            row.CreateCell(4).SetCellValue(3);
            row.CreateCell(5).SetCellValue(0);
            IRow wfHeader = wf.CreateRow(0);
            wfHeader.CreateCell(0).SetCellValue("S/N");
            IRow wfData = wf.CreateRow(2);
            wfData.CreateCell(0).SetCellValue("SN001");
            wfData.CreateCell(1).SetCellValue("Thermal Shock Test");
            using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
            wb.Write(fs);
        }

        private static void WritePlainWorkbook(string path)
        {
            using IWorkbook wb = new XSSFWorkbook();
            wb.CreateSheet("Report").CreateRow(0).CreateCell(0).SetCellValue("some report");
            using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
            wb.Write(fs);
        }
    }
}
