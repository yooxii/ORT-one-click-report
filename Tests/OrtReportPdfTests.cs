using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using System;
using System.IO;
using System.Linq;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// Burn-In 报告以 PDF 提供时：Report 子目录匹配到 PDF、第二层按有效报告文件放行（不比对 F6），
    /// 其余测试项目仍要求 Excel 报告文件。
    /// </summary>
    [TestFixture]
    public class OrtReportPdfTests
    {
        [TestCase("Burn In Test", true)]
        [TestCase("ORT Burn-In Test", true)]
        [TestCase("BurnIn", true)]
        [TestCase("Thermal Shock Test", false)]
        [TestCase("Conducted EMI Measurement", false)]
        [TestCase("", false)]
        [TestCase(null, false)]
        public void 只有Burn_In项目允许PDF报告(string name, bool expected)
        {
            Assert.That(OrtReportExcelService.IsPdfAllowedReportItem(name), Is.EqualTo(expected));
        }

        [Test]
        public void 检查完成情况_保留计划Id供自动上传使用()
        {
            string missing = Path.Combine(Path.GetTempPath(), "ort-pdf-missing-" + Guid.NewGuid().ToString("N"));
            var item = OrtReportCheckService.CheckCompletion(
                new Plan { Id = 260702, JobNo = "RT260702", ModelName = "FSH092-4C0G", TestItem = "ORT Rel Test For MP Stage" },
                new ReportLink { ReportDir = Path.Combine(missing, "Report") });
            Assert.That(item.PlanId, Is.EqualTo(260702));
        }

        [Test]
        public void Burn_In报告只有PDF且文件有效_两层检查通过且测试结果为PASS()
        {
            string root = Path.Combine(Path.GetTempPath(), "ort-pdf-check-" + Guid.NewGuid().ToString("N"));
            string reportDir = Path.Combine(root, "Report");
            Directory.CreateDirectory(reportDir);
            try
            {
                string mainFile = Path.Combine(root, "FSH092-4C0G ORT Test Report (WK2626)_RT260702.xlsx");
                using (IWorkbook wb = new XSSFWorkbook())
                {
                    wb.CreateSheet("Cover").CreateRow(0).CreateCell(0).SetCellValue("Cover");

                    ISheet waterfall = wb.CreateSheet("Waterfall");
                    waterfall.CreateRow(0).CreateCell(0).SetCellValue("S/N");
                    IRow dates = waterfall.CreateRow(1);
                    dates.CreateCell(1).SetCellValue(new DateTime(2026, 7, 3));
                    dates.CreateCell(2).SetCellValue(new DateTime(2026, 7, 4));
                    dates.CreateCell(3).SetCellValue(new DateTime(2026, 7, 5));
                    IRow data = waterfall.CreateRow(2);
                    data.CreateCell(0).SetCellValue("1GG5G261004");
                    data.CreateCell(1).SetCellValue("Thermal Shock Test");
                    data.CreateCell(2).SetCellValue("Burn In Test");
                    data.CreateCell(3).SetCellValue("Conducted EMI Measurement");

                    ISheet status = wb.CreateSheet("TestStatus");
                    IRow header = status.CreateRow(0);
                    header.CreateCell(1).SetCellValue("SUB NO.");
                    header.CreateCell(2).SetCellValue("TEST ITEMS");
                    header.CreateCell(3).SetCellValue("UNITS UNDER TEST");
                    header.CreateCell(4).SetCellValue("TOTAL");
                    header.CreateCell(5).SetCellValue("FAIL");
                    string[][] rows =
                    {
                        new[] { "1.1", "Thermal Shock Test" },
                        new[] { "1.2", "Burn In Test" },
                        new[] { "2.1", "Conducted EMI Measurement" },
                    };
                    for (int i = 0; i < rows.Length; i++)
                    {
                        IRow row = status.CreateRow(i + 1);
                        row.CreateCell(1).SetCellValue(rows[i][0]);
                        row.CreateCell(2).SetCellValue(rows[i][1]);
                        row.CreateCell(3).SetCellValue(3);
                        row.CreateCell(4).SetCellValue(3);
                        row.CreateCell(5).SetCellValue(0);
                    }
                    using (FileStream fs = new FileStream(mainFile, FileMode.Create, FileAccess.Write))
                    {
                        wb.Write(fs);
                    }
                }

                WriteItemWorkbook(Path.Combine(reportDir, "1.1 Thermal Shock Test.xlsx"), new DateTime(2026, 7, 3));
                File.WriteAllText(Path.Combine(reportDir, "1.2 ORT Burn-In Test Report-RT260702.pdf"),
                    "%PDF-1.4\n1 0 obj\n<<>>\nendobj\n%%EOF\n");
                WriteItemWorkbook(Path.Combine(reportDir, "2.1 Conducted EMI Measurement.xlsx"), new DateTime(2026, 7, 5));

                OrtReportCheckResult result = OrtReportExcelService.Analyze(root, new OrtReportCheckOptions());
                Assert.That(result.Issues, Is.Empty);
                Assert.That(result.Ok, Is.True);
                Assert.That(result.TestResult, Is.EqualTo("PASS"));
                OrtReportTestItem burnIn = result.Items.Single(i => i.Name == "Burn In Test");
                Assert.That(burnIn.Status, Is.EqualTo("OK"));
                Assert.That(burnIn.ReportFile, Does.EndWith(".pdf").IgnoreCase);
                Assert.That(result.Warnings.Any(w => w.Contains("PDF") && w.Contains("Burn")), Is.True);

                // 其他项目只给 PDF 仍应算缺少报告文件（PDF 放宽仅限 Burn-In）
                File.Delete(Path.Combine(reportDir, "2.1 Conducted EMI Measurement.xlsx"));
                File.WriteAllText(Path.Combine(reportDir, "2.1 Conducted EMI Measurement.pdf"),
                    "%PDF-1.4\n%%EOF\n");
                OrtReportCheckResult emiPdf = OrtReportExcelService.Analyze(root, new OrtReportCheckOptions());
                Assert.That(emiPdf.Ok, Is.False);
                Assert.That(emiPdf.Issues.Any(i => i.Contains("2.1 Conducted EMI Measurement")), Is.True);
            }
            finally
            {
                try
                {
                    Directory.Delete(root, true);
                }
                catch
                {
                    // 清理失败不影响断言
                }
            }
        }

        private static void WriteItemWorkbook(string path, DateTime periodStart)
        {
            using (IWorkbook wb = new XSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet("Report");
                sheet.CreateRow(5).CreateCell(5).SetCellValue(periodStart);
                using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write))
                {
                    wb.Write(fs);
                }
            }
        }
    }
}
