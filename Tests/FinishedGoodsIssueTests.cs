using NUnit.Framework;
using ORT一键报告.Models;

namespace ORT一键报告.Tests
{
    /// <summary>成品領退料查詢（原 C_IVR621_BL）：老程式預設條件、LIKE 參數、日期遮罩與「已扣賬才可雙擊」的規則。</summary>
    [TestFixture]
    public class FinishedGoodsIssueTests
    {
        [TestCase("倉庫已扣賬", true)]
        [TestCase(" 倉庫已扣賬 ", true)]
        [TestCase("倉庫未扣賬", false)]
        [TestCase("品管未簽", false)]
        [TestCase("主管未簽核", false)]
        [TestCase("", false)]
        [TestCase(null, false)]
        public void 只有倉庫已扣賬的單據可以雙擊查看條碼(string status, bool expected)
        {
            Assert.That(FinishedGoodsIssueFilter.IsPosted(status), Is.EqualTo(expected));
        }

        [Test]
        public void 單據選項_領料為I_退料為T_全部為百分比()
        {
            Assert.That(FinishedGoodsIssueFilter.DocCodePattern("I"), Is.EqualTo("I%"));
            Assert.That(FinishedGoodsIssueFilter.DocCodePattern("T"), Is.EqualTo("T%"));
            Assert.That(FinishedGoodsIssueFilter.DocCodePattern(""), Is.EqualTo("%"));
            Assert.That(FinishedGoodsIssueFilter.DocCodePattern("all"), Is.EqualTo("%"));
        }

        [Test]
        public void 結案狀態選項_已結案C_未結案N_全部為百分比()
        {
            Assert.That(FinishedGoodsIssueFilter.CloseCodePattern("C"), Is.EqualTo("C%"));
            Assert.That(FinishedGoodsIssueFilter.CloseCodePattern("N"), Is.EqualTo("N%"));
            Assert.That(FinishedGoodsIssueFilter.CloseCodePattern(""), Is.EqualTo("%"));
            Assert.That(FinishedGoodsIssueFilter.CloseCodePattern("X"), Is.EqualTo("%"));
        }

        [TestCase("", "%")]
        [TestCase("   ", "%")]
        [TestCase("%", "%")]
        [TestCase("22400616", "%22400616%")]
        [TestCase("T012612%", "T012612%")]
        public void 模糊查詢參數_留空查全部_有輸入前後補百分比(string input, string expected)
        {
            Assert.That(FinishedGoodsIssueFilter.ContainsPattern(input), Is.EqualTo(expected));
        }

        [TestCase("2026/12/22", "00000000", "20261222")]
        [TestCase("2026-12-01", "99999999", "20261201")]
        [TestCase("0000/00/00", "99999999", "00000000")]
        [TestCase("9999/99/99", "00000000", "99999999")]
        [TestCase("", "00000000", "00000000")]
        [TestCase("abc", "99999999", "99999999")]
        public void 列印日期遮罩_正規化為八位數字_非法時用不限值(string input, string fallback, string expected)
        {
            Assert.That(FinishedGoodsIssueFilter.NormalizeDateMask(input, fallback), Is.EqualTo(expected));
        }

        [Test]
        public void 申請日期為空_沿用老程式遮罩的下限與上限()
        {
            Assert.That(FinishedGoodsIssueFilter.NormalizeDateFrom(null), Is.EqualTo("00000000"));
            Assert.That(FinishedGoodsIssueFilter.NormalizeDateTo(null), Is.EqualTo("99999999"));
            Assert.That(FinishedGoodsIssueFilter.NormalizeDateFrom(new System.DateTime(2026, 12, 1)), Is.EqualTo("20261201"));
            Assert.That(FinishedGoodsIssueFilter.NormalizeDateTo(new System.DateTime(2026, 12, 22)), Is.EqualTo("20261222"));
        }

        [Test]
        public void 查詢條件預設值_對齊老程式主畫面()
        {
            var filter = new FinishedGoodsIssueFilter();
            Assert.That(filter.DocType, Is.EqualTo("I"));
            Assert.That(filter.CloseState, Is.EqualTo(""));
            Assert.That(filter.VchnoFrom, Is.EqualTo("0"));
            Assert.That(filter.VchnoTo, Is.EqualTo("Z"));
            Assert.That(filter.DeptFrom, Is.EqualTo("0"));
            Assert.That(filter.DeptTo, Is.EqualTo("Z"));
            Assert.That(filter.PartFrom, Is.EqualTo("0"));
            Assert.That(filter.PartTo, Is.EqualTo("Z"));
            Assert.That(filter.PrintDateFrom, Is.EqualTo("00000000"));
            Assert.That(filter.PrintDateTo, Is.EqualTo("99999999"));
            Assert.That(filter.Limit, Is.EqualTo(5000));
        }
    }
}
