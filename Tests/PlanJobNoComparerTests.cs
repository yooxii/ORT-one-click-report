using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Plans.ViewModels;
using System.Collections.Generic;
using System.ComponentModel;

namespace ORT一键报告.Tests
{
    /// <summary>计划表 RT/QRT 工作编号排序：忽略开头字母，只按数字（年月+序号）大小对比。</summary>
    [TestFixture]
    public class PlanJobNoComparerTests
    {
        [TestCase("RT2612003", "2612003")]
        [TestCase("QRT2612003", "2612003")]
        [TestCase("rt000123", "123")]
        [TestCase("RT2612003-A", "2612003")]
        [TestCase("ABC", "")]
        [TestCase("", "")]
        public void 取出编号里的数字部分(string jobNo, string expected)
        {
            Assert.That(PlanJobNoComparer.ExtractNumericPart(jobNo), Is.EqualTo(expected));
        }

        [Test]
        public void 忽略前缀后按数字大小比较_不按字符串长度()
        {
            // 字符串比较时 "RT2612003" > "QRT26120010"，但数字是 26120010 更大
            Assert.That(PlanJobNoComparer.CompareNumericOnly("RT2612003", "QRT26120010"), Is.LessThan(0));
            Assert.That(PlanJobNoComparer.CompareNumericOnly("QRT2612003", "RT2612003"), Is.EqualTo(0));
            Assert.That(PlanJobNoComparer.CompareNumericOnly("RT2612010", "QRT2612003"), Is.GreaterThan(0));
            Assert.That(PlanJobNoComparer.CompareNumericOnly("RT2612003", "ABC"), Is.GreaterThan(0));
        }

        [Test]
        public void 默认降序_按数字降序_字母前缀与空号不影响()
        {
            List<Plan> plans = new()
            {
                new Plan { Id = 1, JobNo = "RT2612003" },
                new Plan { Id = 2, JobNo = "QRT26120010" },
                new Plan { Id = 3, JobNo = "RT2612010" },
                new Plan { Id = 4, JobNo = "QRT2612003" },
                new Plan { Id = 5, JobNo = "" },
            };
            plans.Sort(new PlanJobNoComparer(ListSortDirection.Descending));
            Assert.That(plans.ConvertAll(p => p.Id), Is.EqualTo(new long[] { 2, 3, 4, 1, 5 }));
        }

        [Test]
        public void 升序_数字小的在前_同数字按Id稳定()
        {
            List<Plan> plans = new()
            {
                new Plan { Id = 1, JobNo = "RT2612003" },
                new Plan { Id = 2, JobNo = "QRT26120010" },
                new Plan { Id = 3, JobNo = "RT2612010" },
                new Plan { Id = 4, JobNo = "QRT2612003" },
                new Plan { Id = 5, JobNo = "" },
            };
            plans.Sort(new PlanJobNoComparer(ListSortDirection.Ascending));
            Assert.That(plans.ConvertAll(p => p.Id), Is.EqualTo(new long[] { 5, 1, 4, 3, 2 }));
        }

        [Test]
        public void 同数字时RT与QRT排在相邻_不因前缀拉开()
        {
            List<Plan> plans = new()
            {
                new Plan { Id = 1, JobNo = "RT2612003" },
                new Plan { Id = 2, JobNo = "QRT2612005" },
                new Plan { Id = 3, JobNo = "QRT2612003" },
            };
            plans.Sort(new PlanJobNoComparer(ListSortDirection.Descending));
            Assert.That(plans.ConvertAll(p => p.JobNo), Is.EqualTo(new[] { "QRT2612005", "QRT2612003", "RT2612003" }));
        }
    }
}
