using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using System;
using System.Collections.Generic;
using System.Data;

namespace ORT一键报告.Tests
{
    /// <summary>图一的 SAP和BAP 小工令月排程查询结果 → 预领月排程明细的转换。</summary>
    [TestFixture]
    public class Ivm540ScheduleImportTests
    {
        private static DataTable MakeTable()
        {
            DataTable t = new();
            t.Columns.Add("YM", typeof(string));
            t.Columns.Add("LINE_NO", typeof(string));
            t.Columns.Add("DT", typeof(string));
            t.Columns.Add("PART_NO", typeof(string));
            t.Columns.Add("QTY", typeof(string));
            t.Columns.Add("BI_HRS", typeof(string));
            t.Rows.Add("202612", "P07", "17", "OFM001-HF1G", "1500", "4");
            t.Rows.Add("202612", "P09", "01", "FSJ008-71AG", "0", "2");
            t.Rows.Add("202612", "P07", "18", "FSF001-7FAG", "12.9", "2");
            t.Rows.Add("202612", "P07", "32", "BAD-DAY", "100", "2");      // 日期不合法
            t.Rows.Add("202611", "P07", "17", "OTHER-MONTH", "50", "2");    // 不是选定的月份
            t.Rows.Add("202612", "P07", "17", "OFM001-HF1G", "1500", "4");  // 同线别+机种+日 重复
            t.Rows.Add("202612", "P07", "19", "", "10", "2");               // 缺机种
            return t;
        }

        [Test]
        public void 月排程查询行_转成预领排程明细()
        {
            DataTable table = MakeTable();
            List<PreScheduleItem> items = Ivm540ScheduleMapper.FromQuery(table, "2026-12", "22400616",
                "SAP和BAP月排程查询(2026/12)", new DateTime(2026, 12, 21, 17, 30, 0), out int skipped);
            Assert.That(skipped, Is.EqualTo(4));
            Assert.That(items.Count, Is.EqualTo(3));
            PreScheduleItem first = items[0];
            Assert.That(first.Month, Is.EqualTo("202612"));
            Assert.That(first.Line, Is.EqualTo("P07"));
            Assert.That(first.Model, Is.EqualTo("OFM001-HF1G"));
            Assert.That(first.Day, Is.EqualTo(17));
            Assert.That(first.Qty, Is.EqualTo(1500));
            Assert.That(first.RawText, Is.EqualTo("OFM001-HF1G/1500"));
            Assert.That(first.SourceFile, Is.EqualTo("SAP和BAP月排程查询(2026/12)"));
            Assert.That(first.ImportedBy, Is.EqualTo("22400616"));
            Assert.That(first.ImportedAt, Is.EqualTo(new DateTime(2026, 12, 21, 17, 30, 0)));

            PreScheduleItem second = items[1];
            Assert.That(second.Day, Is.EqualTo(1));   // "01" → 1
            Assert.That(second.Qty, Is.EqualTo(0));   // 保留 0 数量的排程格
            PreScheduleItem third = items[2];
            Assert.That(third.Qty, Is.EqualTo(12));   // 小数截断成整数
        }

        [Test]
        public void 没有任何资料时回传空清单()
        {
            DataTable table = MakeTable().Clone();
            List<PreScheduleItem> items = Ivm540ScheduleMapper.FromQuery(table, "202612", "op", "src", DateTime.Now, out int skipped);
            Assert.That(items, Is.Empty);
            Assert.That(skipped, Is.EqualTo(0));
        }

        [Test]
        public void 月份格式错误会报错()
        {
            Assert.Throws<ArgumentException>(() =>
                Ivm540ScheduleMapper.FromQuery(MakeTable(), "bad", "op", "src", DateTime.Now, out _));
        }

        [Test]
        public void 来源名称带月份()
        {
            Assert.That(Ivm540ScheduleMapper.BuildSourceName("202612"), Is.EqualTo("SAP和BAP月排程查询(2026/12)"));
        }
    }
}
