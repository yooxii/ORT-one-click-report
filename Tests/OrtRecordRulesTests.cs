using NUnit.Framework;
using ORT一键报告.Models;
using System;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 登记 SAP和BAP 测试记录 / 报告上传的取值规则（纯函数，不连库）：
    /// 处置结果繁体映射、产品阶段归一、报告版本递增、月份归属、登记前必填检查。
    /// </summary>
    [TestFixture]
    public class OrtRecordRulesTests
    {
        /* ###############################  处置结果（DISPOSE）  ################################ */

        [Test]
        public void 处置结果_入库映射成繁体回線()
        {
            Assert.That(OrtRecordRules.DisposeOf(RequisitionDispositionKind.StockIn), Is.EqualTo("回線"));
        }

        [Test]
        public void 处置结果_报废映射成繁体報廢()
        {
            Assert.That(OrtRecordRules.DisposeOf(RequisitionDispositionKind.Scrap), Is.EqualTo("報廢"));
        }

        [Test]
        public void 处置结果_空值按回線()
        {
            Assert.That(OrtRecordRules.DisposeOf(null), Is.EqualTo("回線"));
            Assert.That(OrtRecordRules.DisposeOf("   "), Is.EqualTo("回線"));
        }

        [Test]
        public void 处置结果_已是繁体或简体的报废都认得()
        {
            Assert.That(OrtRecordRules.DisposeOf("報廢"), Is.EqualTo("報廢"));
            Assert.That(OrtRecordRules.DisposeOf("报废处理"), Is.EqualTo("報廢"));
        }

        [Test]
        public void 处置结果_落库值必须是繁体原文()
        {
            // 老程式是 Big5 环境、库里存的是这两个字面量，写简体 SAP和BAP 报表会对不上
            Assert.That(OrtRecordRules.DisposeReturn, Is.EqualTo("回線"));
            Assert.That(OrtRecordRules.DisposeScrap, Is.EqualTo("報廢"));
            Assert.That(OrtRecordRules.Disposes, Does.Contain("NA"));
        }

        /* ###############################  产品阶段（PRODUCT）  ################################ */

        [Test]
        public void 产品阶段_四个取值原样保留()
        {
            Assert.That(OrtRecordRules.ProductOf("EVT"), Is.EqualTo("EVT"));
            Assert.That(OrtRecordRules.ProductOf("dvt"), Is.EqualTo("DVT"));
            Assert.That(OrtRecordRules.ProductOf(" MVT "), Is.EqualTo("MVT"));
            Assert.That(OrtRecordRules.ProductOf("MP"), Is.EqualTo("MP"));
        }

        [Test]
        public void 产品阶段_认不出按MP()
        {
            Assert.That(OrtRecordRules.ProductOf(null), Is.EqualTo("MP"));
            Assert.That(OrtRecordRules.ProductOf(""), Is.EqualTo("MP"));
            Assert.That(OrtRecordRules.ProductOf("试产"), Is.EqualTo("MP"));
        }

        [Test]
        public void 产品阶段_带前后缀也能认()
        {
            Assert.That(OrtRecordRules.ProductOf("EVT阶段"), Is.EqualTo("EVT"));
        }

        /* ###############################  报告版本递增  ################################ */

        [Test]
        public void 报告版本_空值从A01开始()
        {
            Assert.That(OrtRecordRules.NextFileVersion(null), Is.EqualTo("A01"));
            Assert.That(OrtRecordRules.NextFileVersion("  "), Is.EqualTo("A01"));
        }

        [Test]
        public void 报告版本_正常递增()
        {
            Assert.That(OrtRecordRules.NextFileVersion("A01"), Is.EqualTo("A02"));
            Assert.That(OrtRecordRules.NextFileVersion("a09"), Is.EqualTo("A10"));
            Assert.That(OrtRecordRules.NextFileVersion("A10"), Is.EqualTo("A11"));
        }

        [Test]
        public void 报告版本_一位数字补成两位()
        {
            Assert.That(OrtRecordRules.NextFileVersion("A0"), Is.EqualTo("A01"));
            Assert.That(OrtRecordRules.NextFileVersion("A1"), Is.EqualTo("A02"));
        }

        [Test]
        public void 报告版本_满99进位到下一个字母()
        {
            Assert.That(OrtRecordRules.NextFileVersion("A99"), Is.EqualTo("B01"));
        }

        [Test]
        public void 报告版本_认不出格式原样返回()
        {
            Assert.That(OrtRecordRules.NextFileVersion("初审版"), Is.EqualTo("初审版"));
            Assert.That(OrtRecordRules.NextFileVersion("A1B"), Is.EqualTo("A1B"));
        }

        /* ###############################  日期与月份  ################################ */

        [Test]
        public void 月份_按开始日期取yyyyMM()
        {
            Assert.That(OrtRecordRules.MonthOf("20260301"), Is.EqualTo("202603"));
            Assert.That(OrtRecordRules.MonthOf("2026/3/1"), Is.EqualTo("202603"));
            Assert.That(OrtRecordRules.MonthOf("2026-12-31"), Is.EqualTo("202612"));
        }

        [Test]
        public void 周期_按ISO周取YYWW()
        {
            Assert.That(OrtRecordRules.WeekCodeOf(new DateTime(2026, 11, 17)), Is.EqualTo("2647"));
            Assert.That(OrtRecordRules.WeekCodeOf(new DateTime(2026, 12, 18)), Is.EqualTo("2651"));
        }

        [Test]
        public void 周期_跨年周取星期四所在年份()
        {
            Assert.That(OrtRecordRules.WeekCodeOf(new DateTime(2024, 12, 30)), Is.EqualTo("2501"));
            Assert.That(OrtRecordRules.WeekCodeOf(new DateTime(2027, 1, 1)), Is.EqualTo("2653"));
        }

        [Test]
        public void 月份_认不出返回空串()
        {
            Assert.That(OrtRecordRules.MonthOf(null), Is.Empty);
            Assert.That(OrtRecordRules.MonthOf("随便写"), Is.Empty);
        }

        [Test]
        public void 日期文本_归一成yyyyMMdd()
        {
            Assert.That(OrtRecordRules.NormalizeDateText("2026/3/1"), Is.EqualTo("20260301"));
            Assert.That(OrtRecordRules.NormalizeDateText("2026-03-01"), Is.EqualTo("20260301"));
            Assert.That(OrtRecordRules.NormalizeDateText("20260301"), Is.EqualTo("20260301"));
            Assert.That(OrtRecordRules.NormalizeDateText(""), Is.Empty);
            Assert.That(OrtRecordRules.NormalizeDateText("20261301"), Is.Empty);
        }

        /* ###############################  查重与必填  ################################ */

        [Test]
        public void 查重键_忽略大小写与前后空白()
        {
            Assert.That(OrtRecordRules.DuplicateKey(" p123 ", "mo1"), Is.EqualTo("P123|MO1"));
            Assert.That(OrtRecordRules.DuplicateKey(null, null), Is.EqualTo("|"));
        }

        [Test]
        public void 登记前必填_齐全时通过()
        {
            var request = new OrtRecordRequest
            {
                BarCode = "SN001",
                PartNo = "FSJ016-EL0G",
                MoNo = "AH00J0160040P05074",
                StartDate = "20260301",
                TestProject = "ORT 168H B/I 生產過程中的可靠性測試"
            };
            Assert.That(OrtRecordRules.ValidateForRegister(request), Is.Empty);
        }

        [Test]
        public void 登记前必填_缺哪项说哪项()
        {
            Assert.That(OrtRecordRules.ValidateForRegister(null), Is.Not.Empty);
            Assert.That(OrtRecordRules.ValidateForRegister(new OrtRecordRequest { PartNo = "A", MoNo = "B", StartDate = "20260301" }),
                Does.Contain("外控条码"));
            Assert.That(OrtRecordRules.ValidateForRegister(new OrtRecordRequest { BarCode = "S", MoNo = "B", StartDate = "20260301" }),
                Does.Contain("机种"));
            Assert.That(OrtRecordRules.ValidateForRegister(new OrtRecordRequest { BarCode = "S", PartNo = "A", StartDate = "20260301" }),
                Does.Contain("工令"));
            Assert.That(OrtRecordRules.ValidateForRegister(new OrtRecordRequest { BarCode = "S", PartNo = "A", MoNo = "B" }),
                Does.Contain("开始日期"));
        }

        [Test]
        public void 登记前必填_测试项目为空要拦住_但可以放宽()
        {
            var request = new OrtRecordRequest
            {
                BarCode = "SN001",
                PartNo = "FSJ016-EL0G",
                MoNo = "AH00J0160040P05074",
                StartDate = "20260301"
            };
            Assert.That(OrtRecordRules.ValidateForRegister(request), Does.Contain("测试项目"));
            Assert.That(OrtRecordRules.ValidateForRegister(request, requireTestProject: false), Is.Empty);
        }
    }
}
