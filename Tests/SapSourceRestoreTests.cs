using NUnit.Framework;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 回归：月排程/成品庫存主查詢跑在 BMRP2（BAP 库），跑完必须切回进来之前的库。
    /// 以前只在「原库不是默认库」时才切回，导致默认 BSFC 上的 SIM621 查询留在 BMRP2 报访问不到表。
    /// </summary>
    [TestFixture]
    public class SapSourceRestoreTests
    {
        private const string DefaultSource = "NT_BSFC.WORLD";
        private const string ScheduleSource = "AIX_BMRP2.world";

        [Test]
        public void 默认库切到排程库_查询后必须切回默认库()
        {
            string current = DefaultSource;
            List<string> switches = new();
            string sourceDuringAction = "";
            string result = SapService.RunOnSourceCore(current, ScheduleSource,
                s => { switches.Add(s); current = s; },
                () => { sourceDuringAction = current; return "ok"; },
                _ => Assert.Fail("不应该恢复失败"));
            Assert.That(sourceDuringAction, Is.EqualTo(ScheduleSource));
            Assert.That(switches, Is.EqualTo(new[] { ScheduleSource, DefaultSource }));
            Assert.That(current, Is.EqualTo(DefaultSource));
            Assert.That(result, Is.EqualTo("ok"));
        }

        [Test]
        public void 查询抛异常_也要切回默认库并保留原始异常()
        {
            string current = DefaultSource;
            List<string> switches = new();
            InvalidOperationException thrown = Assert.Throws<InvalidOperationException>(() =>
                SapService.RunOnSourceCore<int>(current, ScheduleSource,
                    s => { switches.Add(s); current = s; },
                    () => { Assert.That(current, Is.EqualTo(ScheduleSource)); throw new InvalidOperationException("boom"); },
                    _ => Assert.Fail("不应该恢复失败")));
            Assert.That(thrown.Message, Is.EqualTo("boom"));
            Assert.That(switches, Is.EqualTo(new[] { ScheduleSource, DefaultSource }));
            Assert.That(current, Is.EqualTo(DefaultSource));
        }

        [Test]
        public void 原库不是默认库_也切回原库()
        {
            string current = "CUSTOM_SOURCE.WORLD";
            List<string> switches = new();
            SapService.RunOnSourceCore(current, ScheduleSource,
                s => { switches.Add(s); current = s; },
                () => 1,
                _ => Assert.Fail("不应该恢复失败"));
            Assert.That(switches, Is.EqualTo(new[] { ScheduleSource, "CUSTOM_SOURCE.WORLD" }));
            Assert.That(current, Is.EqualTo("CUSTOM_SOURCE.WORLD"));
        }

        [Test]
        public void 目标就是当前库_不切换()
        {
            List<string> switches = new();
            string result = SapService.RunOnSourceCore(DefaultSource, DefaultSource,
                s => switches.Add(s), () => "ok", _ => Assert.Fail());
            Assert.That(switches, Is.Empty);
            Assert.That(result, Is.EqualTo("ok"));
        }

        [Test]
        public void 目标为空_不切换()
        {
            List<string> switches = new();
            string result = SapService.RunOnSourceCore(DefaultSource, "",
                s => switches.Add(s), () => "ok", _ => Assert.Fail());
            Assert.That(switches, Is.Empty);
            Assert.That(result, Is.EqualTo("ok"));
        }

        [Test]
        public void 恢复失败_回调收到异常且不覆盖原始异常()
        {
            string current = DefaultSource;
            List<Exception> failures = new();
            InvalidOperationException thrown = Assert.Throws<InvalidOperationException>(() =>
                SapService.RunOnSourceCore<int>(current, ScheduleSource,
                    s =>
                    {
                        if (s == DefaultSource)
                        {
                            throw new InvalidOperationException("restore failed");
                        }
                        current = s;
                    },
                    () => throw new InvalidOperationException("boom"),
                    ex => failures.Add(ex)));
            Assert.That(thrown.Message, Is.EqualTo("boom"));
            Assert.That(failures.Count, Is.EqualTo(1));
            Assert.That(failures[0].Message, Is.EqualTo("restore failed"));
        }
    }
}
