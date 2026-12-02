using NPOI.SS.UserModel;
using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Utils;
using System;
using System.Collections.Generic;
using System.IO;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 预领导出（月排程 / ORT看板 的「导出」选项框）测试：
    /// 1) 勾选的四个条件——全部 / 当前表里显示的 / 可领用（机种不在黑名单）/ 不领用（机种在黑名单）——
    ///    怎么挑行、怎么归一化（全部与其余互斥），
    /// 2) 写出来的 xlsx 是不是该有的样子（一个条件一张工作表、表头、数据行、
    ///    月排程只写当前显示的那几列、合计按这几列算）。
    /// </summary>
    [TestFixture]
    public class PreIssueExportTests
    {
        /* ------------------ 条件解析 ------------------ */

        [TestCase("all", PreIssueExportScope.All)]
        [TestCase("current", PreIssueExportScope.Current)]
        [TestCase("usable", PreIssueExportScope.Usable)]
        [TestCase("unusable", PreIssueExportScope.Unusable)]
        [TestCase(" Current ", PreIssueExportScope.Current)]
        public void TryParseScope_识别导出条件的标记(string tag, PreIssueExportScope expected)
        {
            Assert.That(PreIssueExportService.TryParseScope(tag, out PreIssueExportScope scope), Is.True);
            Assert.That(scope, Is.EqualTo(expected));
        }

        [Test]
        public void TryParseScope_认不出来时既不通过也不抛异常()
        {
            Assert.That(PreIssueExportService.TryParseScope(null, out PreIssueExportScope scope), Is.False);
            Assert.That(scope, Is.EqualTo(PreIssueExportScope.All));
        }

        /* ------------------ 看板：按条件挑行 ------------------ */

        private static List<OrtBoardRow> BuildBoardRows() =>
        [
            new OrtBoardRow { Model = "FSL020-00AG", JobNo = "J1", Blacklisted = false },
            new OrtBoardRow { Model = "OTD026-00BG", JobNo = "J2", Blacklisted = true },
            new OrtBoardRow { Model = "FSG032-A2AG", JobNo = "J3", Blacklisted = false }
        ];

        [Test]
        public void 看板_全部导出_忽略搜索与筛选()
        {
            List<OrtBoardRow> all = BuildBoardRows();
            List<OrtBoardRow> visible = [all[0]];

            List<OrtBoardRow> rows = PreIssueExportService.SelectBoardRows(all, visible, PreIssueExportScope.All);

            Assert.That(rows.Count, Is.EqualTo(3));
        }

        [Test]
        public void 看板_当前导出_就是表格里显示的那批()
        {
            List<OrtBoardRow> all = BuildBoardRows();
            List<OrtBoardRow> visible = [all[2], all[0]];

            List<OrtBoardRow> rows = PreIssueExportService.SelectBoardRows(all, visible, PreIssueExportScope.Current);

            Assert.That(rows, Is.EqualTo(visible));
        }

        [Test]
        public void 看板_可领用与不领用_按黑名单切开且不重不漏()
        {
            List<OrtBoardRow> all = BuildBoardRows();

            List<OrtBoardRow> usable = PreIssueExportService.SelectBoardRows(all, null, PreIssueExportScope.Usable);
            List<OrtBoardRow> unusable = PreIssueExportService.SelectBoardRows(all, null, PreIssueExportScope.Unusable);

            Assert.That(usable.Count, Is.EqualTo(2));
            Assert.That(unusable.Count, Is.EqualTo(1));
            Assert.That(unusable[0].Model, Is.EqualTo("OTD026-00BG"));
            Assert.That(usable.Count + unusable.Count, Is.EqualTo(all.Count));
        }

        /* ------------------ 月排程：按条件挑行 ------------------ */

        private static List<PreScheduleExportRow> BuildScheduleRows() =>
        [
            new PreScheduleExportRow { Line = "P01", Model = "FSL020-00AG" },
            new PreScheduleExportRow { Line = "P01", Model = "OTD026-00BG" },
            new PreScheduleExportRow { Line = "P/R", Model = "FSG032-A2AG" }
        ];

        [Test]
        public void 月排程_可领用_把黑名单机种连正则一起过滤掉()
        {
            List<PreScheduleExportRow> all = BuildScheduleRows();
            OrtBlacklistMatcher blacklist = OrtBlacklistMatcher.Create(
            [
                new OrtBlacklistItem { Model = "OTD026-00BG" },
                new OrtBlacklistItem { Model = "^FSG0", IsPattern = true }
            ]);

            List<PreScheduleExportRow> usable = PreIssueExportService.SelectScheduleRows(
                all, null, PreIssueExportScope.Usable, blacklist);
            List<PreScheduleExportRow> unusable = PreIssueExportService.SelectScheduleRows(
                all, null, PreIssueExportScope.Unusable, blacklist);

            Assert.That(usable.Count, Is.EqualTo(1));
            Assert.That(usable[0].Model, Is.EqualTo("FSL020-00AG"));
            Assert.That(unusable.Count, Is.EqualTo(2));
        }

        [Test]
        public void 月排程_黑名单为空时_全部可领用_不领用为空()
        {
            List<PreScheduleExportRow> all = BuildScheduleRows();
            OrtBlacklistMatcher blacklist = OrtBlacklistMatcher.Create([]);

            Assert.That(PreIssueExportService.SelectScheduleRows(all, null, PreIssueExportScope.Usable, blacklist).Count,
                Is.EqualTo(all.Count));
            Assert.That(PreIssueExportService.SelectScheduleRows(all, null, PreIssueExportScope.Unusable, blacklist),
                Is.Empty);
        }

        /* ------------------ 勾选条件归一化（互斥） ------------------ */

        [Test]
        public void 归一化_全部与其它条件互斥_只留全部()
        {
            List<PreIssueExportScope> scopes = PreIssueExportService.NormalizeScopes(
            [
                PreIssueExportScope.Usable, PreIssueExportScope.All, PreIssueExportScope.Current
            ]);

            Assert.That(scopes, Is.EqualTo(new List<PreIssueExportScope> { PreIssueExportScope.All }));
        }

        [Test]
        public void 归一化_可领用与不领用可以同时存在_按固定顺序且去重()
        {
            List<PreIssueExportScope> scopes = PreIssueExportService.NormalizeScopes(
            [
                PreIssueExportScope.Unusable, PreIssueExportScope.Current,
                PreIssueExportScope.Unusable, PreIssueExportScope.Usable
            ]);

            Assert.That(scopes, Is.EqualTo(new List<PreIssueExportScope>
            {
                PreIssueExportScope.Current, PreIssueExportScope.Usable, PreIssueExportScope.Unusable
            }));
        }

        /* ------------------ 勾选状态（选项框）的互斥规则 ------------------ */

        [Test]
        public void 勾选状态_勾上全部_把其余三项都取消()
        {
            PreIssueExportSelection selection = new();
            selection[PreIssueExportScope.Current] = true;
            selection[PreIssueExportScope.Usable] = true;
            selection[PreIssueExportScope.Unusable] = true;

            selection[PreIssueExportScope.All] = true;

            Assert.That(selection.Scopes, Is.EqualTo(new List<PreIssueExportScope> { PreIssueExportScope.All }));
        }

        [Test]
        public void 勾选状态_勾其它项_取消全部_且不影响已勾的其它项()
        {
            PreIssueExportSelection selection = new();
            selection[PreIssueExportScope.All] = true;

            selection[PreIssueExportScope.Usable] = true;
            selection[PreIssueExportScope.Unusable] = true;

            Assert.That(selection[PreIssueExportScope.All], Is.False);
            Assert.That(selection.Scopes, Is.EqualTo(new List<PreIssueExportScope>
            {
                PreIssueExportScope.Usable, PreIssueExportScope.Unusable
            }));
        }

        [Test]
        public void 勾选状态_勾了当前与可领用_不算空_确定可以点()
        {
            PreIssueExportSelection selection = new();
            selection[PreIssueExportScope.Current] = true;
            selection[PreIssueExportScope.Usable] = true;

            Assert.That(selection.IsEmpty, Is.False);
            Assert.That(selection.Scopes.Count, Is.EqualTo(2));
        }

        [Test]
        public void 勾选状态_一条都没勾才算空()
        {
            PreIssueExportSelection selection = new();

            Assert.That(selection.IsEmpty, Is.True);

            selection[PreIssueExportScope.Current] = true;
            selection[PreIssueExportScope.Current] = false;

            Assert.That(selection.IsEmpty, Is.True);
        }

        /* ------------------ 写出来的文件 ------------------ */

        private static string TempFile(string name) =>
            Path.Combine(Path.GetTempPath(), "ort-preissue-export-" + Guid.NewGuid().ToString("N"), name);

        [Test]
        public void 月排程导出_表头与日列按传入范围写_合计只算这些列()
        {
            string path = TempFile("月排程.xlsx");
            PreScheduleExportRow row = new() { Line = "P01", Model = "FSL020-00AG" };
            row.Quantities[2] = 100;
            row.Quantities[3] = 50;
            row.Quantities[9] = 20;

            int count = new PreIssueExportService().ExportSchedule(path, "202611",
            [
                new PreScheduleExportSection
                {
                    Scope = PreIssueExportScope.All,
                    Rows = [row],
                    Days = [2, 3]
                }
            ]);

            Assert.That(count, Is.EqualTo(1));
            using FileStream stream = new(path, FileMode.Open, FileAccess.Read);
            IWorkbook workbook = new NPOI.XSSF.UserModel.XSSFWorkbook(stream);
            ISheet sheet = workbook.GetSheetAt(0);
            Assert.That(sheet.SheetName, Is.EqualTo("月排程-全部"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 1), Is.EqualTo("年月"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 2), Is.EqualTo("線別"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 3), Is.EqualTo("機種"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 4), Is.EqualTo("2日"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 5), Is.EqualTo("3日"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 6), Is.EqualTo("合计"));
            Assert.That(ExcelNpoi.CellText(sheet, 2, 1), Is.EqualTo("202611"));
            Assert.That(ExcelNpoi.CellText(sheet, 2, 4), Is.EqualTo("100"));
            Assert.That(ExcelNpoi.CellText(sheet, 2, 5), Is.EqualTo("50"));
            // 合计只算导出的那两列（9 日那 20 pcs 不在这次的列里）
            Assert.That(ExcelNpoi.CellText(sheet, 2, 6), Is.EqualTo("150"));
        }

        [Test]
        public void 看板导出_15列表头与数据行都在()
        {
            string path = TempFile("ORT看板.xlsx");
            OrtBoardRow row = new()
            {
                Month = "202611",
                ReportDate = "20261120",
                Category = "EMI",
                Model = "FSL020-00AG",
                Line = "P01",
                ProduceDate = "20261118",
                JobNo = "JOB-001",
                Qty = "1000",
                Stocked87 = "Y",
                PartNo = "PN-001"
            };

            int count = new PreIssueExportService().ExportBoard(path,
            [
                new OrtBoardExportSection { Scope = PreIssueExportScope.All, Rows = [row] }
            ]);

            Assert.That(count, Is.EqualTo(1));
            using FileStream stream = new(path, FileMode.Open, FileAccess.Read);
            IWorkbook workbook = new NPOI.XSSF.UserModel.XSSFWorkbook(stream);
            ISheet sheet = workbook.GetSheetAt(0);
            Assert.That(sheet.SheetName, Is.EqualTo("ORT看板-全部"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 1), Is.EqualTo("日期"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 10), Is.EqualTo("SIM87入庫否"));
            Assert.That(ExcelNpoi.CellText(sheet, 1, 15), Is.EqualTo("SIM94禁止出貨"));
            Assert.That(ExcelNpoi.CellText(sheet, 2, 3), Is.EqualTo("FSL020-00AG"));
            Assert.That(ExcelNpoi.CellText(sheet, 2, 6), Is.EqualTo("JOB-001"));
            Assert.That(ExcelNpoi.CellText(sheet, 2, 10), Is.EqualTo("Y"));
        }

        [Test]
        public void 勾了两项条件_导出两张工作表()
        {
            string path = TempFile("ORT看板两张表.xlsx");
            List<OrtBoardRow> all = BuildBoardRows();
            List<OrtBoardExportSection> sections =
            [
                new OrtBoardExportSection
                {
                    Scope = PreIssueExportScope.Usable,
                    Rows = PreIssueExportService.SelectBoardRows(all, null, PreIssueExportScope.Usable)
                },
                new OrtBoardExportSection
                {
                    Scope = PreIssueExportScope.Unusable,
                    Rows = PreIssueExportService.SelectBoardRows(all, null, PreIssueExportScope.Unusable)
                }
            ];

            int count = new PreIssueExportService().ExportBoard(path, sections);

            Assert.That(count, Is.EqualTo(3));
            using FileStream stream = new(path, FileMode.Open, FileAccess.Read);
            IWorkbook workbook = new NPOI.XSSF.UserModel.XSSFWorkbook(stream);
            Assert.That(workbook.NumberOfSheets, Is.EqualTo(2));
            Assert.That(workbook.GetSheetAt(0).SheetName, Is.EqualTo("ORT看板-可领用"));
            Assert.That(workbook.GetSheetAt(1).SheetName, Is.EqualTo("ORT看板-不领用"));
        }
    }
}
