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
    /// 「人工判定 PASS」：自动检查因报告日期早于 Waterfall 判 NG，人工放行后检查/打包通过；
    /// 报告文件之后改动则原人工判定自动失效；取消人工判定后恢复自动 NG。
    /// </summary>
    [TestFixture]
    public class OrtManualPassTests
    {
        [Test]
        public void 人工判定_日期早一天NG_人工PASS后可打包_报告改动后失效()
        {
            string root = Path.Combine(Path.GetTempPath(), "ort-manual-pass-" + Guid.NewGuid().ToString("N"));
            string reportDir = Path.Combine(root, "Report");
            string outDir = Path.Combine(root, "out");
            string storePath = Path.Combine(Path.GetTempPath(), "ort-manual-pass-store-" + Guid.NewGuid().ToString("N") + ".json");
            Directory.CreateDirectory(reportDir);
            try
            {
                BuildFixture(root, reportDir);
                var options = new OrtReportCheckOptions { OutDir = outDir, ManualPassStorePath = storePath };

                OrtReportCheckResult before = OrtReportExcelService.Analyze(root, options);
                Assert.That(before.Ok, Is.False);
                Assert.That(before.ManualPass, Is.False);
                Assert.That(before.Issues.Any(i => i.Contains("Burn In Test") && i.Contains("早于 Waterfall")), Is.True);
                Assert.That(OrtReportManualPassStore.Find(root, storePath), Is.Null);

                OrtReportManualPassStore.MarkPassed(root, before.Issues, "测试员A", "早一天是允许的", storePath);
                OrtReportManualPassEntry entry = OrtReportManualPassStore.Find(root, storePath);
                Assert.That(entry, Is.Not.Null);
                Assert.That(entry.PassedBy, Is.EqualTo("测试员A"));
                Assert.That(entry.WaivedIssues.Count, Is.EqualTo(before.Issues.Count));

                OrtReportCheckResult after = OrtReportExcelService.Analyze(root, options);
                Assert.That(after.Ok, Is.True);
                Assert.That(after.ManualPass, Is.True);
                Assert.That(after.Issues, Is.Empty);
                Assert.That(after.WaivedIssues.Count, Is.EqualTo(before.Issues.Count));
                Assert.That(after.TestResult, Is.EqualTo("PASS"));
                Assert.That(after.ManualPassNote, Does.Contain("测试员A"));
                Assert.That(after.Items.Single(i => i.Name == "Burn In Test").Status, Is.EqualTo("NG"),
                    "明细里仍保留自动判定的 NG，方便核对");
                Assert.That(new OrtReportCompletionItem { FolderExists = true, Result = after }.Verdict,
                    Is.EqualTo("人工通过"));

                // 自动上传走 CheckAndPack：人工判定必须让它通过并生成 zip
                OrtReportCheckResult packed = OrtReportCheckService.CheckAndPack(root, options);
                Assert.That(packed.Ok, Is.True);
                Assert.That(packed.ManualPass, Is.True);
                Assert.That(packed.Zip, Is.Not.Null.And.Not.Empty);
                Assert.That(File.Exists(packed.Zip), Is.True);

                // 报告文件改动（例如重新导出 Burn-In 报告）后，人工判定不再适用，回到自动 NG
                string burnIn = Path.Combine(reportDir, "1.2 Burn In Test.xlsx");
                File.SetLastWriteTimeUtc(burnIn, DateTime.UtcNow.AddMinutes(2));
                Assert.That(OrtReportManualPassStore.Find(root, storePath), Is.Null);
                OrtReportCheckResult changed = OrtReportExcelService.Analyze(root, options);
                Assert.That(changed.Ok, Is.False);
                Assert.That(changed.ManualPass, Is.False);
                Assert.That(changed.Issues.Any(i => i.Contains("Burn In Test")), Is.True);

                // 再次人工放行后可以取消：取消后回到自动 NG
                OrtReportManualPassStore.MarkPassed(root, changed.Issues, "测试员A", null, storePath);
                Assert.That(OrtReportExcelService.Analyze(root, options).ManualPass, Is.True);
                Assert.That(OrtReportManualPassStore.Remove(root, storePath), Is.True);
                OrtReportCheckResult reverted = OrtReportExcelService.Analyze(root, options);
                Assert.That(reverted.Ok, Is.False);
                Assert.That(reverted.ManualPass, Is.False);
            }
            finally
            {
                try
                {
                    Directory.Delete(root, true);
                    if (File.Exists(storePath))
                    {
                        File.Delete(storePath);
                    }
                }
                catch
                {
                    // 清理失败不影响断言
                }
            }
        }

        [Test]
        public void 人工判定_自动检查本来就通过时不标人工通过()
        {
            string root = Path.Combine(Path.GetTempPath(), "ort-manual-pass-ok-" + Guid.NewGuid().ToString("N"));
            string reportDir = Path.Combine(root, "Report");
            string storePath = Path.Combine(Path.GetTempPath(), "ort-manual-pass-store-" + Guid.NewGuid().ToString("N") + ".json");
            Directory.CreateDirectory(reportDir);
            try
            {
                BuildFixture(root, reportDir, burnInPeriodEarlier: false);
                // 预先写一条人工判定（签名对应现在能自动通过的版本），Analyze 仍按自动通过显示
                OrtReportManualPassStore.MarkPassed(root, new[] { "旧问题" }, "测试员B", null, storePath);
                var options = new OrtReportCheckOptions { OutDir = Path.Combine(root, "out"), ManualPassStorePath = storePath };
                OrtReportCheckResult result = OrtReportExcelService.Analyze(root, options);
                Assert.That(result.Ok, Is.True);
                Assert.That(result.ManualPass, Is.False);
                Assert.That(result.Issues, Is.Empty);
            }
            finally
            {
                try
                {
                    Directory.Delete(root, true);
                    if (File.Exists(storePath))
                    {
                        File.Delete(storePath);
                    }
                }
                catch
                {
                }
            }
        }

        private static void BuildFixture(string root, string reportDir, bool burnInPeriodEarlier = true)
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
            // Burn-In 的 Waterfall 日期是 7/4；报告 F6 早一天（7/3）→ 自动检查第二层 NG
            WriteItemWorkbook(Path.Combine(reportDir, "1.2 Burn In Test.xlsx"),
                new DateTime(2026, 7, burnInPeriodEarlier ? 3 : 4));
            WriteItemWorkbook(Path.Combine(reportDir, "2.1 Conducted EMI Measurement.xlsx"), new DateTime(2026, 7, 5));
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
