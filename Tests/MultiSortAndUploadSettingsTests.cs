using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Plans.ViewModels;
using ORT一键报告.Services;
using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace ORT一键报告.Tests
{
    /// <summary>领退/计划表多列排序：按选择顺序叠加，前一个排序键相等才轮到后面的。</summary>
    [TestFixture]
    public class MultiColumnSortTests
    {
        private static Plan P(long id, string customer, string jobNo, string stage) =>
            new Plan { Id = id, Customer = customer, JobNo = jobNo, Stage = stage };

        private static Requisition R(long id, string line, DateTime? reqDate) =>
            new Requisition { Id = id, LineNo = line, RequisitionDate = reqDate };

        [Test]
        public void 计划表_先按阶段升序_再按客户降序_两个排序键并存()
        {
            List<Plan> plans = new()
            {
                P(1, "A", "RT2612001", "P1"),
                P(2, "B", "RT2612010", "P1"),
                P(3, "A", "RT2612005", "P2"),
                P(4, "B", "RT2612002", "P1"),
            };
            MultiPropertyComparer comparer = new(new[]
            {
                new SortKeySpec(nameof(Plan.Stage), ListSortDirection.Ascending),
                new SortKeySpec(nameof(Plan.Customer), ListSortDirection.Descending),
            }, planJobNoNumeric: true);
            plans.Sort(comparer);

            // P1 在前；同为 P1 时 B 在 A 前；同阶段同客户平稳按 Id 降序（最后排序键的方向）；P2 最后
            Assert.That(plans.ConvertAll(p => p.Id), Is.EqualTo(new long[] { 4, 2, 1, 3 }));
        }

        [Test]
        public void 计划表_第二排序键是工作编号_仍按RT数字忽略前缀()
        {
            List<Plan> plans = new()
            {
                P(1, "A", "RT2612002", "P1"),
                P(2, "A", "QRT2612010", "P1"),
                P(3, "A", "RT2612003", "P1"),
            };
            MultiPropertyComparer comparer = new(new[]
            {
                new SortKeySpec(nameof(Plan.Customer), ListSortDirection.Ascending),
                new SortKeySpec(nameof(Plan.JobNo), ListSortDirection.Descending),
            }, planJobNoNumeric: true);
            plans.Sort(comparer);

            Assert.That(plans.ConvertAll(p => p.Id), Is.EqualTo(new long[] { 2, 3, 1 }));
        }

        [Test]
        public void 领退表_先按线别升序_再按领用日期降序_空日期排最后()
        {
            List<Requisition> requisitions = new()
            {
                R(1, "P2", new DateTime(2026, 12, 20)),
                R(2, "P1", new DateTime(2026, 12, 1)),
                R(3, "P1", new DateTime(2026, 12, 10)),
                R(4, "P1", null),
            };
            MultiPropertyComparer comparer = new(new[]
            {
                new SortKeySpec(nameof(Requisition.LineNo), ListSortDirection.Ascending),
                new SortKeySpec(nameof(Requisition.RequisitionDate), ListSortDirection.Descending),
            }, planJobNoNumeric: false);
            requisitions.Sort(comparer);

            Assert.That(requisitions.ConvertAll(r => r.Id), Is.EqualTo(new long[] { 3, 2, 4, 1 }));
        }

        [Test]
        public void 追加第二列不会影响第一列为主排序()
        {
            List<Plan> plans = new()
            {
                P(1, "B", "RT2612001", "P2"),
                P(2, "B", "RT2612002", "P1"),
                P(3, "A", "RT2612003", "P1"),
            };
            List<SortKeySpec> keys = new() { new SortKeySpec(nameof(Plan.Stage), ListSortDirection.Ascending) };
            plans.Sort(new MultiPropertyComparer(keys, planJobNoNumeric: true));
            Assert.That(plans.ConvertAll(p => p.Id), Is.EqualTo(new long[] { 2, 3, 1 }));

            keys.Add(new SortKeySpec(nameof(Plan.Customer), ListSortDirection.Ascending));
            plans.Sort(new MultiPropertyComparer(keys, planJobNoNumeric: true));
            // 仍是 P1 在前，只在 P1 内部再按 Customer 升序（A 前 B 后）
            Assert.That(plans.ConvertAll(p => p.Id), Is.EqualTo(new long[] { 3, 2, 1 }));
            Assert.That(plans[0].Customer, Is.EqualTo("A"));
            Assert.That(plans[1].Customer, Is.EqualTo("B"));
            Assert.That(plans[2].Stage, Is.EqualTo("P2"));
        }
    }

    /// <summary>自动上传预设有无填齐的规则：计划表需要测试人员+上传人员，批量窗口分步骤各需其一。</summary>
    [TestFixture]
    public class OrtUploadSettingsRulesTests
    {
        [Test]
        public void 两项都空_计划表自动上传不完整并指出两项()
        {
            SapSettings s = new() { OrtTestUser = "", OrtUploadUser = "" };
            Assert.That(OrtUploadSettingsRules.IsComplete(s), Is.False);
            Assert.That(OrtUploadSettingsRules.MissingUsers(s), Is.EqualTo("预设测试人员与上传人员"));
        }

        [Test]
        public void 只缺上传人员_或只缺测试人员_能分别指出()
        {
            SapSettings s = new() { OrtTestUser = "20302362", OrtUploadUser = "" };
            Assert.That(OrtUploadSettingsRules.IsComplete(s), Is.False);
            Assert.That(OrtUploadSettingsRules.MissingUsers(s), Is.EqualTo("预设上传人员"));
            SapSettings s2 = new() { OrtTestUser = " ", OrtUploadUser = "20003428" };
            Assert.That(OrtUploadSettingsRules.IsComplete(s2), Is.False);
            Assert.That(OrtUploadSettingsRules.MissingUsers(s2), Is.EqualTo("预设测试人员"));
        }

        [Test]
        public void 两项都填齐_才算完整()
        {
            SapSettings s = new() { OrtTestUser = "20302362", OrtUploadUser = "20003428" };
            Assert.That(OrtUploadSettingsRules.IsComplete(s), Is.True);
            Assert.That(OrtUploadSettingsRules.MissingUsers(s), Is.Empty);
        }

        [Test]
        public void 批量窗口_新增计划只需测试人员_上传报告只需上传人员()
        {
            SapSettings onlyTest = new() { OrtTestUser = "20302362", OrtUploadUser = "" };
            SapSettings onlyUpload = new() { OrtTestUser = "", OrtUploadUser = "20003428" };
            Assert.That(OrtUploadSettingsRules.IsComplete(onlyTest, requireTestUser: true, requireUploadUser: false), Is.True);
            Assert.That(OrtUploadSettingsRules.IsComplete(onlyUpload, requireTestUser: true, requireUploadUser: false), Is.False);
            Assert.That(OrtUploadSettingsRules.IsComplete(onlyUpload, requireTestUser: false, requireUploadUser: true), Is.True);
            Assert.That(OrtUploadSettingsRules.IsComplete(onlyTest, requireTestUser: false, requireUploadUser: true), Is.False);
            Assert.That(OrtUploadSettingsRules.IsComplete(null), Is.False);
        }
    }

    /// <summary>计划表/领退表共用搜索框的正则匹配（不区分大小写；非法正则退回普通文字）。</summary>
    [TestFixture]
    public class SearchTextMatcherTests
    {
        [Test]
        public void 普通文字_不区分大小写子串匹配()
        {
            SearchTextMatcher m = new("fsj014");
            Assert.That(m.UsesRegex, Is.True);
            Assert.That(m.IsMatch("FSJ014-00AG"), Is.True);
            Assert.That(m.IsMatch("FSJ015-00AG"), Is.False);
            Assert.That(m.IsMatch(null), Is.False);
        }

        [Test]
        public void 正则_锚点_字符集_任选都能用()
        {
            SearchTextMatcher m = new("^(RT|QRT)261200[12]$");
            Assert.That(m.IsMatch("RT2612001"), Is.True);
            Assert.That(m.IsMatch("QRT2612002"), Is.True);
            Assert.That(m.IsMatch("RT2612003"), Is.False);
            Assert.That(m.IsMatch("RT26120011"), Is.False);   // $ 结尾
            Assert.That(new SearchTextMatcher(@"^RT2612\d{3}$").IsMatch("RT2612001"), Is.True);
            Assert.That(new SearchTextMatcher("014|015").IsMatch("FSJ015-00AG"), Is.True);
            Assert.That(new SearchTextMatcher("014|015").IsMatch("FSJ016-00AG"), Is.False);
        }

        [Test]
        public void 非法正则_退回普通文字子串搜索不抛异常()
        {
            SearchTextMatcher m = new("[");
            Assert.That(m.UsesRegex, Is.False);
            Assert.That(m.IsMatch("A[B]"), Is.True);
            Assert.That(m.IsMatch("ABC"), Is.False);
            SearchTextMatcher m2 = new("RT(");
            Assert.That(m2.UsesRegex, Is.False);
            Assert.That(m2.IsMatch("XXRT(2612)YY"), Is.True);
        }

        [Test]
        public void 空关键字_全部匹配()
        {
            SearchTextMatcher m = new("   ");
            Assert.That(m.IsEmpty, Is.True);
            Assert.That(m.UsesRegex, Is.False);
            Assert.That(m.IsMatch(null), Is.True);
            Assert.That(m.IsMatch("anything"), Is.True);
        }
    }
}
