using NUnit.Framework;
using ORT一键报告.Plans.ViewModels;
using ORT一键报告.Utils;

namespace ORT一键报告.Tests
{
    /// <summary>搜索栏右侧状况徽章筛选的匹配规则（点击进行中/预排测试/已结案只看对应计划）。</summary>
    [TestFixture]
    public class PlanStatusBadgeFilterTests
    {
        [Test]
        public void 没有徽章筛选_空状况和所有状况都通过()
        {
            Assert.That(PlansViewModel.MatchesPlanStatusFilter("Ongoing", ""), Is.True);
            Assert.That(PlansViewModel.MatchesPlanStatusFilter("Close", null), Is.True);
            Assert.That(PlansViewModel.MatchesPlanStatusFilter(null, ""), Is.True);
            Assert.That(PlansViewModel.MatchesPlanStatusFilter("无法识别的状况", ""), Is.True);
        }

        [TestCase("进行中", PlanStatusKind.Ongoing)]
        [TestCase("Ongoing", PlanStatusKind.Ongoing)]
        [TestCase("測試中", PlanStatusKind.Ongoing)]
        [TestCase("预排测试", PlanStatusKind.Pending)]
        [TestCase("Pending", PlanStatusKind.Pending)]
        [TestCase("已结案", PlanStatusKind.Closed)]
        [TestCase("Close", PlanStatusKind.Closed)]
        [TestCase("Closed", PlanStatusKind.Closed)]
        public void 对应状况命中_不匹配的状况被筛掉(string status, string filter)
        {
            Assert.That(PlansViewModel.MatchesPlanStatusFilter(status, filter), Is.True);
            string other = filter == PlanStatusKind.Ongoing ? PlanStatusKind.Closed
                : filter == PlanStatusKind.Pending ? PlanStatusKind.Ongoing
                : PlanStatusKind.Pending;
            Assert.That(PlansViewModel.MatchesPlanStatusFilter(status, other), Is.False);
        }

        [Test]
        public void 未知状况不命中任何徽章筛选()
        {
            Assert.That(PlansViewModel.MatchesPlanStatusFilter("", PlanStatusKind.Ongoing), Is.False);
            Assert.That(PlansViewModel.MatchesPlanStatusFilter("其他", PlanStatusKind.Pending), Is.False);
            Assert.That(PlansViewModel.MatchesPlanStatusFilter(null, PlanStatusKind.Closed), Is.False);
        }

        [Test]
        public void 点击徽章_同项取消_异项切换_无效值忽略()
        {
            string current = PlansViewModel.TogglePlanStatusFilterValue("", PlanStatusKind.Ongoing);
            Assert.That(current, Is.EqualTo(PlanStatusKind.Ongoing));
            current = PlansViewModel.TogglePlanStatusFilterValue(current, PlanStatusKind.Ongoing);
            Assert.That(current, Is.EqualTo(""));
            current = PlansViewModel.TogglePlanStatusFilterValue(current, PlanStatusKind.Closed);
            Assert.That(current, Is.EqualTo(PlanStatusKind.Closed));
            current = PlansViewModel.TogglePlanStatusFilterValue(current, PlanStatusKind.Pending);
            Assert.That(current, Is.EqualTo(PlanStatusKind.Pending));
            Assert.That(PlansViewModel.TogglePlanStatusFilterValue(current, "bad"), Is.EqualTo(PlanStatusKind.Pending));
        }
    }
}
