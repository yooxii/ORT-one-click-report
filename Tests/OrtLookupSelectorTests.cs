using NUnit.Framework;
using ORT一键报告.Models;
using System.Linq;

namespace ORT一键报告.Tests
{
    /// <summary>同一外控条码在 SIM94 里同时有正常工令和重工工令时的候选选择规则。</summary>
    [TestFixture]
    public class OrtLookupSelectorTests
    {
        private static OrtLookupCandidate Cand(string mo, string pallet, string rw = "", string seq = "1")
        {
            return new OrtLookupCandidate
            {
                MoNo = mo,
                PalletNo = pallet,
                InternalSr = "SR-" + pallet,
                PartNo = "FSM038-GQ1G",
                RwYn = rw,
                SeqNo = seq,
            };
        }

        [Test]
        public void 领退是重工工令_同条码两条SIM94只能选中重工行和重工栈板()
        {
            OrtLookupCandidate normal = Cand("AH00M3810143P05314", "FP0526080005", "N");
            OrtLookupCandidate rework = Cand("RWAH26080008P05325", "FP0526080030", "Y");
            OrtLookupSelection selection = OrtLookupSelector.Select(new[] { normal, rework },
                new[] { "RWAH26080008P05325" });
            Assert.That(selection.ExpectedMoMatched, Is.True);
            Assert.That(selection.Ambiguous, Is.False);
            Assert.That(selection.Selected.MoNo, Is.EqualTo("RWAH26080008P05325"));
            Assert.That(selection.Selected.PalletNo, Is.EqualTo("FP0526080030"));
            Assert.That(selection.Selected.IsRework, Is.True);
            Assert.That(selection.Candidates.Count, Is.EqualTo(2));
        }

        [Test]
        public void 领退是正常工令_仍选回正常行()
        {
            OrtLookupCandidate normal = Cand("AH00M3810143P05314", "FP0526080005", "N");
            OrtLookupCandidate rework = Cand("RWAH26080008P05325", "FP0526080030", "Y");
            OrtLookupSelection selection = OrtLookupSelector.Select(new[] { normal, rework },
                new[] { "AH00M3810143P05314" });
            Assert.That(selection.Selected.MoNo, Is.EqualTo("AH00M3810143P05314"));
            Assert.That(selection.Selected.PalletNo, Is.EqualTo("FP0526080005"));
            Assert.That(selection.Selected.IsRework, Is.False);
            Assert.That(selection.Ambiguous, Is.False);
        }

        [Test]
        public void 领退同时列正常和重工工令_优先重工行()
        {
            OrtLookupCandidate normal = Cand("AH00M3810143P05314", "FP0526080005", "N");
            OrtLookupCandidate rework = Cand("RWAH26080008P05325", "FP0526080030", "Y");
            OrtLookupSelection selection = OrtLookupSelector.Select(new[] { normal, rework },
                new[] { "AH00M3810143P05314", "RWAH26080008P05325" });
            Assert.That(selection.ExpectedMoMatched, Is.True);
            Assert.That(selection.Selected.MoNo, Is.EqualTo("RWAH26080008P05325"));
        }

        [Test]
        public void 领退工令完全不在SIM94候选里_不自动拿正常行充数并标记未命中()
        {
            OrtLookupCandidate normal = Cand("AH00M3810143P05314", "FP0526080005", "N");
            OrtLookupCandidate rework = Cand("RWAH26080008P05325", "FP0526080030", "Y");
            OrtLookupSelection selection = OrtLookupSelector.Select(new[] { normal, rework },
                new[] { "RWAH99999999P99999" });
            Assert.That(selection.ExpectedMoMatched, Is.False);
            Assert.That(selection.Selected.MoNo, Is.EqualTo("AH00M3810143P05314"));
            Assert.That(selection.Candidates.Select(c => c.MoNo), Is.EquivalentTo(new[]
            {
                "AH00M3810143P05314", "RWAH26080008P05325",
            }));
        }

        [Test]
        public void 没有指定领退工令_保持旧行为优先正常工令行()
        {
            OrtLookupCandidate normal = Cand("AH00M3810143P05314", "FP0526080005", "N");
            OrtLookupCandidate rework = Cand("RWAH26080008P05325", "FP0526080030", "Y");
            OrtLookupSelection selection = OrtLookupSelector.Select(new[] { rework, normal }, null);
            Assert.That(selection.Selected.MoNo, Is.EqualTo("AH00M3810143P05314"));
            Assert.That(selection.ExpectedMoMatched, Is.True);
            Assert.That(selection.Ambiguous, Is.False);
        }

        [Test]
        public void 多条同类型候选命中同一工令_标记不唯一不当作确定结果()
        {
            OrtLookupCandidate first = Cand("RWAH26080008P05325", "FP0526080030", "Y", "1");
            OrtLookupCandidate second = Cand("RWAH26080008P05325", "FP0526080031", "Y", "2");
            OrtLookupSelection selection = OrtLookupSelector.Select(new[] { second, first },
                new[] { "RWAH26080008P05325" });
            Assert.That(selection.ExpectedMoMatched, Is.True);
            Assert.That(selection.Ambiguous, Is.True);
            Assert.That(selection.Selected.PalletNo, Is.EqualTo("FP0526080030"));
        }

        [Test]
        public void 工令支持多行空格大小写_并识别RW与RT开头的重工工令()
        {
            OrtLookupSelection selection = OrtLookupSelector.Select(
                new[]
                {
                    Cand("AH00M3810143P05314", "FP0526080005", "N"),
                    Cand("RWAH26080008P05325", "FP0526080030", "Y"),
                },
                new[] { " AH00M3810143P05314 \r\n rwah26080008p05325 " });
            Assert.That(selection.Selected.MoNo, Is.EqualTo("RWAH26080008P05325"));
            Assert.That(OrtLookupSelector.WorkOrderMatches("rwaH26080008P05325",
                new[] { "AH00M3810143P05314\nRWAH26080008P05325" }), Is.True);
            Assert.That(OrtLookupSelector.IsReworkMo("RWAH26080008P05325"), Is.True);
            Assert.That(OrtLookupSelector.IsReworkMo("RTAH26080008P05325"), Is.True);
            Assert.That(OrtLookupSelector.IsReworkMo("AH00M3810143P05314"), Is.False);
        }
    }
}
