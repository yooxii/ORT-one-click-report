using System;
using System.IO;
using System.Linq;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 同一测试项目在 Report 里有多份同名/相似报告：
    /// 先按 TestStatus 对应项目的超链接选；链接缺失/失效才按最后修改日期选最新。
    /// </summary>
    [TestFixture]
    public class OrtReportHyperlinkSelectionTests
    {
        private string _root;

        [SetUp]
        public void SetUp()
        {
            _root = Path.Combine(Path.GetTempPath(), "ort_report_link_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path.Combine(_root, "Report"));
        }

        [TearDown]
        public void TearDown()
        {
            try { if (Directory.Exists(_root)) Directory.Delete(_root, true); } catch { }
        }

        [Test]
        public void TestStatus超链接指向旧文件时_即使有更新时间更新的同名报告也选超链接()
        {
            string oldXls = WriteItemXls("1.2 ORT Burn-In Test Report-RT260638.xls", new DateTime(2026, 7, 10, 12, 0, 0));
            WriteItemXlsx("1.2 ORT Burn-In Test Report.xlsx", new DateTime(2026, 7, 20, 12, 0, 0));
            WriteOverview("Report\\1.2%20ORT%20Burn-In%20Test%20Report-RT260638.xls");

            OrtReportCheckResult result = OrtReportExcelService.Analyze(_root, new OrtReportCheckOptions());
            OrtReportTestItem burnIn = result.Items.Single(i => i.Name == "Burn In Test");
            Assert.That(burnIn.ReportFile, Is.EqualTo(Path.GetFileName(oldXls)));
            Assert.That(burnIn.Status, Is.EqualTo("OK"), burnIn.Reason);
        }

        [Test]
        public void 链接指向另一版时_以链接为准而不是修改日期()
        {
            string oldXlsx = WriteItemXlsx("1.2 ORT Burn-In Test Report.xlsx", new DateTime(2026, 6, 16, 12, 0, 0));
            WriteItemXls("1.2 ORT Burn-In Test Report-RT260638.xls", new DateTime(2026, 7, 20, 12, 0, 0));
            WriteOverview("Report/1.2%20ORT%20Burn-In%20Test%20Report.xlsx");

            OrtReportCheckResult result = OrtReportExcelService.Analyze(_root, new OrtReportCheckOptions());
            Assert.That(result.Items.Single(i => i.Name == "Burn In Test").ReportFile,
                Is.EqualTo(Path.GetFileName(oldXlsx)));
        }

        [Test]
        public void 链接断了时_同名报告选最后修改日期更新的那版()
        {
            WriteItemXlsx("1.2 ORT Burn-In Test Report.xlsx", new DateTime(2026, 6, 16, 12, 0, 0));
            string newest = WriteItemXls("1.2 ORT Burn-In Test Report-RT260638.xls", new DateTime(2026, 7, 10, 12, 0, 0));
            WriteOverview("Report/1.2%20ORT%20Burn-In%20Test%20Report-missing.xls");

            OrtReportCheckResult result = OrtReportExcelService.Analyze(_root, new OrtReportCheckOptions());
            OrtReportTestItem burnIn = result.Items.Single(i => i.Name == "Burn In Test");
            Assert.That(burnIn.ReportFile, Is.EqualTo(Path.GetFileName(newest)));
            Assert.That(burnIn.Status, Is.EqualTo("OK"), burnIn.Reason);
        }

        [Test]
        public void 没有超链接时_同名报告选最后修改日期更新的那版()
        {
            string newestXlsx = WriteItemXlsx("1.2 ORT Burn-In Test Report.xlsx", new DateTime(2026, 7, 10, 12, 0, 0));
            WriteItemXls("1.2 ORT Burn-In Test Report-RT260638.xls", new DateTime(2026, 6, 16, 12, 0, 0));
            WriteOverview(null);

            OrtReportCheckResult result = OrtReportExcelService.Analyze(_root, new OrtReportCheckOptions());
            Assert.That(result.Items.Single(i => i.Name == "Burn In Test").ReportFile,
                Is.EqualTo(Path.GetFileName(newestXlsx)));
        }

        private string WriteItemXlsx(string name, DateTime modified)
        {
            string path = Path.Combine(_root, "Report", name);
            using (IWorkbook wb = new XSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet("Report");
                sheet.CreateRow(5).CreateCell(5).SetCellValue(new DateTime(2026, 7, 3));
                using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
                wb.Write(fs);
            }
            File.SetLastWriteTime(path, modified);
            return path;
        }

        private string WriteItemXls(string name, DateTime modified)
        {
            string path = Path.Combine(_root, "Report", name);
            using (IWorkbook wb = new HSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet("Report");
                sheet.CreateRow(5).CreateCell(5).SetCellValue(new DateTime(2026, 7, 3));
                using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
                wb.Write(fs);
            }
            File.SetLastWriteTime(path, modified);
            return path;
        }

        private void WriteOverview(string burnInHyperlink)
        {
            string path = Path.Combine(_root, "FSC048-4C0G ORT Test Report.xlsx");
            using IWorkbook wb = new XSSFWorkbook();
            wb.CreateSheet("Cover").CreateRow(0).CreateCell(0).SetCellValue("Cover");
            ISheet waterfall = wb.CreateSheet("Waterfall");
            IRow dates = waterfall.CreateRow(0);
            dates.CreateCell(0).SetCellValue("S/N");
            dates.CreateCell(1).SetCellValue(new DateTime(2026, 7, 3));
            IRow data = waterfall.CreateRow(1);
            data.CreateCell(0).SetCellValue("SN001");
            data.CreateCell(1).SetCellValue("Burn In Test");

            ISheet status = wb.CreateSheet("TestStatus");
            IRow header = status.CreateRow(0);
            header.CreateCell(1).SetCellValue("SUB NO.");
            header.CreateCell(2).SetCellValue("TEST ITEMS");
            header.CreateCell(3).SetCellValue("UNITS UNDER TEST");
            header.CreateCell(4).SetCellValue("TOTAL");
            header.CreateCell(5).SetCellValue("FAIL");
            IRow row = status.CreateRow(1);
            row.CreateCell(1).SetCellValue("1.2");
            ICell itemCell = row.CreateCell(2);
            itemCell.SetCellValue("Burn In Test");
            row.CreateCell(3).SetCellValue(3);
            row.CreateCell(4).SetCellValue(3);
            row.CreateCell(5).SetCellValue(0);
            if (!string.IsNullOrEmpty(burnInHyperlink))
            {
                XSSFHyperlink link = new XSSFHyperlink(HyperlinkType.File)
                {
                    Address = burnInHyperlink,
                    FirstRow = 1,
                    LastRow = 1,
                    FirstColumn = 2,
                    LastColumn = 2,
                };
                ((XSSFSheet)status).AddHyperlink(link);
            }
            using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
            wb.Write(fs);
        }
    }
}
