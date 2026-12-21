using NUnit.Framework;
using ORT一键报告.Models;
using System.Collections.Generic;

namespace ORT一键报告.Tests
{
    /// <summary>成品庫存查詢（C_IVI33）新增的勾選項模型：顯示文字對齊原程式、勾選變更可通知畫面。</summary>
    [TestFixture]
    public class StockQueryTests
    {
        [Test]
        public void 庫存選項_顯示文字對齊原程式()
        {
            var fac = new StockFilterOption { Code = "H1", Name = "塘廈一廠" };
            var ctrl = new StockFilterOption { Code = "X1" };
            Assert.That(fac.Display, Is.EqualTo("H1 塘廈一廠"));
            Assert.That(ctrl.Display, Is.EqualTo("X1"));
            Assert.That(fac.IsChecked, Is.False);
        }

        [Test]
        public void 庫存選項_勾選變更會通知畫面()
        {
            var option = new StockFilterOption { Code = "GS", Name = "良品庫" };
            List<string> changed = new();
            option.PropertyChanged += (_, e) => changed.Add(e.PropertyName);
            option.IsChecked = true;
            option.IsChecked = true;
            option.IsChecked = false;
            Assert.That(changed, Is.EqualTo(new[] { nameof(StockFilterOption.IsChecked), nameof(StockFilterOption.IsChecked) }));
        }

        [Test]
        public void 庫存主查詢條件_預設值()
        {
            var filter = new StockBalanceFilter();
            Assert.That(filter.StockYm, Is.Empty);   // 空 = 即時庫存 IVM51
            Assert.That(filter.Rfq, Is.False);
            Assert.That(filter.Limit, Is.EqualTo(1000));
            Assert.That(filter.FacCodes, Is.Not.Null);
            Assert.That(filter.WareCodes, Is.Not.Null);
            Assert.That(filter.InvCodes, Is.Not.Null);
            Assert.That(filter.Ctrls, Is.Not.Null);
            Assert.That(filter.Keepers, Is.Not.Null);
            Assert.That(filter.Locations, Is.Not.Null);
        }
    }
}
