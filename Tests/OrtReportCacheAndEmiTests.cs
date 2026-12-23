using FreeSql;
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
    /// 顶层报告文档改为「在这一层 + 内容含全部报告概览数据」识别（文件名缺词也算），
    /// 多个顶层文档发警告；Conducted Emission Test 与 Conducted EMI Measurement 算同一种 EMI；
    /// 报告检查结果可以保存到数据库并原样读回。
    /// </summary>
    [TestFixture]
    public class OrtReportCacheAndEmiTests
    {
        [Test]
        public void Conducted_Emission_Test_算EMI_顶层文件名缺Test也能检查通过()
        {
            string root = NewTempDir("ort-emi-alias-");
            try
            {
                string main = Path.Combine(root, "FSH092-4B0G ORT Report (WK2626)_RT260702.xlsx");
                WriteOverviewWorkbook(main, "Conducted Emission Test", "Conducted EMI Measurement");
                string reportDir = Path.Combine(root, "Report");
                Directory.CreateDirectory(reportDir);
                WriteItemWorkbook(Path.Combine(reportDir, "1.1 Thermal Shock Test.xlsx"), new DateTime(2026, 7, 3));
                WriteItemWorkbook(Path.Combine(reportDir, "1.2 Burn In Test.xlsx"), new DateTime(2026, 7, 4));
                // 故意不带 2.1 前缀：靠项目名（Conducted Emission Test → Conducted EMI）匹配报告文件
                WriteItemWorkbook(Path.Combine(reportDir, "Conducted Emission Test.xlsx"), new DateTime(2026, 7, 5));

                Assert.That(OrtReportExcelService.ModelOf(main), Is.EqualTo("FSH092-4B0G"));
                Assert.That(OrtReportExcelService.LocateOrtWorkbook(root), Is.EqualTo(main));

                OrtReportCheckResult result = OrtReportExcelService.Analyze(root, new OrtReportCheckOptions());
                Assert.That(result.Issues, Is.Empty);
                Assert.That(result.Ok, Is.True, string.Join(" | ", result.Issues));
                Assert.That(result.Model, Is.EqualTo("FSH092-4B0G"));
                OrtReportTestItem emi = result.Items.Single(i => i.Name == "Conducted EMI Measurement");
                Assert.That(emi.Status, Is.EqualTo("OK"));
                Assert.That(emi.ReportFile, Is.EqualTo("Conducted Emission Test.xlsx"));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 报告根目录有两个顶层概览文档_发出警告且不通过()
        {
            string root = NewTempDir("ort-two-overviews-");
            try
            {
                string main = Path.Combine(root, "FSH092-4B0G ORT Test Report (WK2626)_RT260702.xlsx");
                string extra = Path.Combine(root, "FSH092-4B0G ORT Report (WK2626)_RT260702.xlsx");
                WriteOverviewWorkbook(main, "Conducted Emission Test", "Conducted EMI Measurement");
                WriteOverviewWorkbook(extra, "Conducted Emission Test", "Conducted EMI Measurement");
                string reportDir = Path.Combine(root, "Report");
                Directory.CreateDirectory(reportDir);
                WriteItemWorkbook(Path.Combine(reportDir, "1.1 Thermal Shock Test.xlsx"), new DateTime(2026, 7, 3));
                WriteItemWorkbook(Path.Combine(reportDir, "1.2 Burn In Test.xlsx"), new DateTime(2026, 7, 4));
                WriteItemWorkbook(Path.Combine(reportDir, "2.1 Conducted EMI Measurement.xlsx"), new DateTime(2026, 7, 5));

                string[] overviews = OrtReportExcelService.FindOverviewWorkbooks(root).ToArray();
                Assert.That(overviews.Length, Is.EqualTo(2));
                Assert.That(overviews[0], Is.EqualTo(main), "完全匹配 ORT Test Report 的优先作为主文档");

                OrtReportCheckResult result = OrtReportExcelService.Analyze(root, new OrtReportCheckOptions());
                Assert.That(result.Ok, Is.False);
                Assert.That(result.Issues.Any(i => i.Contains("多个顶层报告文档") && i.Contains("ORT Test Report")
                                                  && i.Contains("ORT Report")), Is.True, string.Join(" | ", result.Issues));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 没有概览数据的普通文件不算顶层文档()
        {
            string root = NewTempDir("ort-non-overview-");
            try
            {
                string main = Path.Combine(root, "FSH092-4B0G ORT Report (WK2626)_RT260702.xlsx");
                WriteOverviewWorkbook(main, "Conducted Emission Test", "Conducted EMI Measurement");
                string reportDir = Path.Combine(root, "Report");
                Directory.CreateDirectory(reportDir);
                WriteItemWorkbook(Path.Combine(reportDir, "1.1 Thermal Shock Test.xlsx"), new DateTime(2026, 7, 3));
                WriteItemWorkbook(Path.Combine(root, "FSH092-4B0G ORT Test Report.xlsx"), new DateTime(2026, 7, 3));

                string[] overviews = OrtReportExcelService.FindOverviewWorkbooks(root).ToArray();
                Assert.That(overviews, Is.EqualTo(new[] { main }));
            }
            finally
            {
                TryDelete(root);
            }
        }

        [Test]
        public void 检查结果保存数据库_可原样读回并覆盖更新()
        {
            string root = NewTempDir("ort-check-store-");
            string dbFile = Path.Combine(root, "check-cache-test.db");
            string folder = Path.Combine(root, "FSH092-4B0G ORT Test Report");
            Directory.CreateDirectory(folder);
            try
            {
                string conn = "Data Source=" + dbFile;
                using IFreeSql orm = new FreeSqlBuilder().UseConnectionString(DataType.Sqlite, conn)
                    .UseAutoSyncStructure(true).Build();
                var result = new OrtReportCheckResult
                {
                    Folder = folder,
                    Name = "FSH092-4B0G ORT Test Report",
                    Model = "FSH092-4B0G",
                    Sn = "SN001",
                    StartDate = "20260703",
                    EndDate = "20260705",
                    Ok = false,
                    TestResult = "FAIL",
                    ManualPass = true,
                    ManualPassNote = "人工判定 PASS",
                };
                result.Issues.Add("第二层 缺少报告文件: 1.1 Thermal Shock Test");
                result.Warnings.Add("检测到 Excel 锁文件");
                result.WaivedIssues.Add("第二层 缺少报告文件: 1.1 Thermal Shock Test");
                result.Items.Add(new OrtReportTestItem
                {
                    Row = 2,
                    Sub = "1.1",
                    Name = "Thermal Shock Test",
                    UnitsText = "3",
                    TotalText = "3",
                    FailText = "0",
                    Status = "NG",
                    Reason = "Report 里缺少该项目文件",
                    ReportFile = "",
                });

                OrtReportCheckStore.Save(result, orm, "测试员A");
                StoredOrtReportCheck loaded = OrtReportCheckStore.Load(folder.ToUpperInvariant() + "\\", orm);
                Assert.That(loaded, Is.Not.Null);
                Assert.That(loaded.Result.Ok, Is.False);
                Assert.That(loaded.Result.Name, Is.EqualTo(result.Name));
                Assert.That(loaded.Result.TestResult, Is.EqualTo("FAIL"));
                Assert.That(loaded.Result.ManualPass, Is.True);
                Assert.That(loaded.Result.Issues, Is.EqualTo(result.Issues));
                Assert.That(loaded.Result.Warnings, Is.EqualTo(result.Warnings));
                Assert.That(loaded.Result.WaivedIssues, Is.EqualTo(result.WaivedIssues));
                Assert.That(loaded.Result.Items.Count, Is.EqualTo(1));
                Assert.That(loaded.Result.Items[0].Name, Is.EqualTo("Thermal Shock Test"));
                Assert.That(loaded.Result.Items[0].Status, Is.EqualTo("NG"));
                Assert.That(loaded.Result.Items[0].Reason, Is.EqualTo("Report 里缺少该项目文件"));
                Assert.That(loaded.CheckedBy, Is.EqualTo("测试员A"));
                Assert.That(loaded.CheckedAt.HasValue, Is.True);
                Assert.That(orm.Select<OrtReportCheckRecord>().Count(), Is.EqualTo(1));

                // 同文件夹再保存一次（例如刷新后通过）：覆盖旧记录，不新增第二行
                var passed = new OrtReportCheckResult { Folder = folder, Name = result.Name, Ok = true, TestResult = "PASS" };
                OrtReportCheckStore.Save(passed, orm, "测试员B");
                StoredOrtReportCheck updated = OrtReportCheckStore.Load(folder, orm);
                Assert.That(updated.Result.Ok, Is.True);
                Assert.That(updated.Result.TestResult, Is.EqualTo("PASS"));
                Assert.That(updated.Result.Issues, Is.Empty);
                Assert.That(updated.Result.Items, Is.Empty);
                Assert.That(updated.CheckedBy, Is.EqualTo("测试员B"));
                Assert.That(orm.Select<OrtReportCheckRecord>().Count(), Is.EqualTo(1));
            }
            finally
            {
                try { if (ormDisposeDbFile(dbFile)) TryDelete(root); } catch { }
            }
        }

        [Test]
        public void 报告开始日期与计划开始日期_晚一点允许_早于计划或超出允许天数不通过()
        {
            string root = NewTempDir("ort-plan-start-");
            try
            {
                string main = Path.Combine(root, "FSH092-4B0G ORT Test Report (WK2626)_RT260702.xlsx");
                WriteOverviewWorkbook(main, "Conducted Emission Test", "Conducted EMI Measurement");
                string reportDir = Path.Combine(root, "Report");
                Directory.CreateDirectory(reportDir);
                WriteItemWorkbook(Path.Combine(reportDir, "1.1 Thermal Shock Test.xlsx"), new DateTime(2026, 7, 3));
                WriteItemWorkbook(Path.Combine(reportDir, "1.2 Burn In Test.xlsx"), new DateTime(2026, 7, 4));
                WriteItemWorkbook(Path.Combine(reportDir, "2.1 Conducted EMI Measurement.xlsx"), new DateTime(2026, 7, 5));

                // 报告开始日（Waterfall 首日）= 2026/07/03；计划 2026/07/02，晚 1 天，允许 3 天 → 通过并有提醒
                OrtReportCheckResult ok = OrtReportExcelService.Analyze(root, new OrtReportCheckOptions
                {
                    PlanStartDate = "20260702",
                    PlanStartGraceDays = 3
                });
                Assert.That(ok.Ok, Is.True, string.Join(" | ", ok.Issues));
                Assert.That(ok.Warnings.Any(w => w.Contains("晚 1 天") && w.Contains("允许范围内")), Is.True);

                // 计划 2026/07/04：报告 07/03 早于计划一天 → 不通过
                OrtReportCheckResult early = OrtReportExcelService.Analyze(root, new OrtReportCheckOptions
                {
                    PlanStartDate = "20260704",
                    PlanStartGraceDays = 3
                });
                Assert.That(early.Ok, Is.False);
                Assert.That(early.Issues.Any(i => i.Contains("早于计划开始日 20260704") && i.Contains("不允许早于计划开始日期")), Is.True,
                    string.Join(" | ", early.Issues));

                // 计划 2026/06/29：报告晚 4 天，超过允许 3 天 → 不通过
                OrtReportCheckResult late = OrtReportExcelService.Analyze(root, new OrtReportCheckOptions
                {
                    PlanStartDate = "20260629",
                    PlanStartGraceDays = 3
                });
                Assert.That(late.Ok, Is.False);
                Assert.That(late.Issues.Any(i => i.Contains("晚 4 天") && i.Contains("超过允许的 3 天")), Is.True,
                    string.Join(" | ", late.Issues));

                // 没有计划开始日（如批量报告检查窗口没有绑定计划）：不做这条校验
                OrtReportCheckResult noPlan = OrtReportExcelService.Analyze(root, new OrtReportCheckOptions());
                Assert.That(noPlan.Ok, Is.True, string.Join(" | ", noPlan.Issues));
            }
            finally
            {
                TryDelete(root);
            }
        }

        private static bool ormDisposeDbFile(string dbFile)
        {
            try { System.Data.SQLite.SQLiteConnection.ClearAllPools(); } catch { }
            return true;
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

        private static void WriteOverviewWorkbook(string path, string waterfallName, string statusName)
        {
            using IWorkbook wb = new XSSFWorkbook();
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
            data.CreateCell(3).SetCellValue(waterfallName);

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
                new[] { "2.1", statusName },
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
            using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
            wb.Write(fs);
        }

        private static void WriteItemWorkbook(string path, DateTime periodStart)
        {
            using IWorkbook wb = new XSSFWorkbook();
            ISheet sheet = wb.CreateSheet("Report");
            sheet.CreateRow(5).CreateCell(5).SetCellValue(periodStart);
            using FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write);
            wb.Write(fs);
        }
    }
}
