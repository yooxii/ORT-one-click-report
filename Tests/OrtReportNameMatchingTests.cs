using System;
using System.IO;
using System.Linq;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// TestStatus 的项目名称是主依据：与 Waterfall 名称写法不同（ORT Burn-In Test Report / Burn In Test）
    /// 或多了后缀时要能对应；报告文件子编号与 TestStatus 的 Sub 不一致时不能被前缀带偏。
    /// </summary>
    [TestFixture]
    public class OrtReportNameMatchingTests
    {
        private string _root;
        private string _reportDir;

        [SetUp]
        public void SetUp()
        {
            _root = Path.Combine(Path.GetTempPath(), "ort_report_name_" + Guid.NewGuid().ToString("N"));
            _reportDir = Path.Combine(_root, "Report");
            Directory.CreateDirectory(_reportDir);
        }

        [TearDown]
        public void TearDown()
        {
            try { if (Directory.Exists(_root)) Directory.Delete(_root, true); } catch { }
        }

        [Test]
        public void TestStatus与Waterfall项目名写法不同且子编号不一致_仍按项目名匹配()
        {
            WriteItem("1.1 Thermal Shock Test.xlsx", new DateTime(2026, 7, 3));
            WriteItem("1.2 ORT Burn-In Test Report.xlsx", new DateTime(2026, 7, 3));
            WriteItem("2.1 Conducted EMI Measurement.xlsx", new DateTime(2026, 7, 3));
            WriteOverviewCore(
                new[]
                {
                    new[] { "2.1", "Thermal Shock Test" },
                    new[] { "2.2", "ORT Burn-In Test Report" },
                    new[] { "4.1", "Conducted EMI Measurement" },
                },
                new[] { "Thermal Shock Test", "Burn In Test", "Conducted EMI Measurement" });

            OrtReportCheckResult result = OrtReportExcelService.Analyze(_root, new OrtReportCheckOptions());
            Assert.That(result.Issues, Is.Empty, string.Join("；", result.Issues));
            OrtReportTestItem thermal = result.Items.Single(i => i.Name == "Thermal Shock Test");
            OrtReportTestItem burnIn = result.Items.Single(i => i.Name == "ORT Burn-In Test Report");
            Assert.That(thermal.ReportFile, Is.EqualTo("1.1 Thermal Shock Test.xlsx"));
            Assert.That(burnIn.ReportFile, Is.EqualTo("1.2 ORT Burn-In Test Report.xlsx"));
            Assert.That(burnIn.WaterfallDate, Is.EqualTo("2026/07/03"));
            Assert.That(burnIn.Status, Is.EqualTo("OK"), burnIn.Reason);
            Assert.That(result.Items.All(i => i.Status == "OK"), Is.True);
        }

        [Test]
        public void Waterfall项目名多了后缀_按归一化名称的唯一包含关系匹配日期()
        {
            WriteItem("1.2 ORT Burn-In Test Report.xlsx", new DateTime(2026, 7, 3));
            WriteOverviewCore(
                new[] { new[] { "2.2", "ORT Burn-In Test Report" } },
                new[] { "Burn In Test 168H" });

            OrtReportCheckResult result = OrtReportExcelService.Analyze(_root, new OrtReportCheckOptions());
            OrtReportTestItem burnIn = result.Items.Single();
            Assert.That(burnIn.ReportFile, Is.EqualTo("1.2 ORT Burn-In Test Report.xlsx"));
            Assert.That(burnIn.WaterfallDate, Is.EqualTo("2026/07/03"));
            Assert.That(burnIn.Status, Is.EqualTo("OK"), burnIn.Reason);
        }

        private void WriteItem(string name, DateTime f6)
        {
            string path = Path.Combine(_reportDir, name);
            using (IWorkbook wb = new XSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet("Report");
                sheet.CreateRow(5).CreateCell(5).SetCellValue(f6);
                using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
                wb.Write(fs);
            }
        }

        private void WriteOverviewCore(string[][] items, string[] waterfallItems)
        {
            string path = Path.Combine(_root, "FSH018-00AG ORT Test Report.xlsx");
            using IWorkbook wb = new XSSFWorkbook();
            wb.CreateSheet("Cover").CreateRow(0).CreateCell(0).SetCellValue("Cover");
            ISheet waterfall = wb.CreateSheet("Waterfall");
            IRow header = waterfall.CreateRow(0);
            header.CreateCell(0).SetCellValue("S/N");
            for (int i = 0; i < waterfallItems.Length; i++)
            {
                header.CreateCell(i + 1).SetCellValue(new DateTime(2026, 7, 3));
            }
            IRow data = waterfall.CreateRow(1);
            data.CreateCell(0).SetCellValue("SN001");
            for (int i = 0; i < waterfallItems.Length; i++)
            {
                data.CreateCell(i + 1).SetCellValue(waterfallItems[i]);
            }

            ISheet status = wb.CreateSheet("TestStatus");
            IRow h = status.CreateRow(0);
            h.CreateCell(1).SetCellValue("SUB NO.");
            h.CreateCell(2).SetCellValue("TEST ITEMS");
            h.CreateCell(3).SetCellValue("UNITS UNDER TEST");
            h.CreateCell(4).SetCellValue("TOTAL");
            h.CreateCell(5).SetCellValue("FAIL");
            for (int i = 0; i < items.Length; i++)
            {
                IRow row = status.CreateRow(i + 1);
                row.CreateCell(1).SetCellValue(items[i][0]);
                row.CreateCell(2).SetCellValue(items[i][1]);
                row.CreateCell(3).SetCellValue(3);
                row.CreateCell(4).SetCellValue(3);
                row.CreateCell(5).SetCellValue(0);
            }
            using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
            wb.Write(fs);
        }
    }
}
