using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ORT一键报告.Models
{
    /// <summary>按外控条码查 SIM94 得到的一行候选取值（同一 S/N 可能同时有正常生产行和重工行）。</summary>
    public sealed class OrtLookupCandidate
    {
        public string MoNo { get; set; } = string.Empty;
        public string PalletNo { get; set; } = string.Empty;
        public string InternalSr { get; set; } = string.Empty;
        public string PartNo { get; set; } = string.Empty;
        public string RwYn { get; set; } = string.Empty;
        public string SeqNo { get; set; } = string.Empty;

        public bool IsRework => string.Equals((RwYn ?? string.Empty).Trim(), "Y", StringComparison.OrdinalIgnoreCase)
                                || OrtLookupSelector.IsReworkMo(MoNo);
    }

    /// <summary>一次 SIM94 候选选择的结果。</summary>
    public sealed class OrtLookupSelection
    {
        public IReadOnlyList<OrtLookupCandidate> Candidates { get; set; } = Array.Empty<OrtLookupCandidate>();
        public OrtLookupCandidate Selected { get; set; }
        /// <summary>传了领退工令时：SIM94 里是否有工令命中的行。</summary>
        public bool ExpectedMoMatched { get; set; } = true;
        /// <summary>命中的同类行不唯一；此时 Selected 只是按旧规则排好序的候选，不应当作确定结果写入。</summary>
        public bool Ambiguous { get; set; }
    }

    /// <summary>
    /// SIM94 候选选择规则（桥接按条码查 SIM94 后调用，主程序和测试共用同一份纯逻辑）：
    /// 1. 没有指定领退工令时，保持旧行为：优先非重工行，再按棧板/序号升序（对应原程式 UNION 排序语义）；
    /// 2. 指定领退工令时，只取 MO_NO 整编号命中领退 WorkOrder 的行（支持多行/多个工令）；
    /// 3. 命中的行里优先与工令类型一致（有重工工令时优先 RW_YN=Y/RT/RW 开头），仍不唯一则标为 Ambiguous，由调用方报出来让人确认；
    /// 4. 完全没命中时不自动拿正常行充数，ExpectedMoMatched=false，调用方应报出候选列表。
    /// </summary>
    public static class OrtLookupSelector
    {
        private static readonly Regex TokenPattern = new Regex(@"[A-Za-z0-9]+(?:[-_/][A-Za-z0-9]+)*",
            RegexOptions.Compiled);

        public static bool IsReworkMo(string mo)
        {
            string value = (mo ?? string.Empty).TrimStart();
            return value.StartsWith("RT", StringComparison.OrdinalIgnoreCase)
                   || value.StartsWith("RW", StringComparison.OrdinalIgnoreCase);
        }

        public static HashSet<string> WorkOrderTokens(IEnumerable<string> workOrders)
        {
            var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string workOrder in workOrders ?? Enumerable.Empty<string>())
            {
                foreach (Match match in TokenPattern.Matches(workOrder ?? string.Empty))
                {
                    if (match.Value.Length > 0)
                    {
                        result.Add(match.Value);
                    }
                }
            }
            return result;
        }

        public static bool WorkOrderMatches(string candidateMo, IEnumerable<string> expectedWorkOrders)
        {
            HashSet<string> tokens = WorkOrderTokens(expectedWorkOrders);
            return tokens.Contains((candidateMo ?? string.Empty).Trim());
        }

        public static OrtLookupSelection Select(IEnumerable<OrtLookupCandidate> source, IEnumerable<string> expectedWorkOrders)
        {
            List<OrtLookupCandidate> candidates = (source ?? Enumerable.Empty<OrtLookupCandidate>())
                .Where(c => c != null).ToList();
            var result = new OrtLookupSelection { Candidates = candidates };
            if (candidates.Count == 0)
            {
                return result;
            }

            HashSet<string> expected = WorkOrderTokens(expectedWorkOrders);
            if (expected.Count == 0)
            {
                result.Selected = LegacyBest(candidates);
                return result;
            }

            List<OrtLookupCandidate> matched = candidates
                .Where(c => expected.Contains((c.MoNo ?? string.Empty).Trim())).ToList();
            if (matched.Count == 0)
            {
                result.ExpectedMoMatched = false;
                result.Selected = LegacyBest(candidates);
                return result;
            }

            bool expectedRework = expected.Any(IsReworkMo);
            List<OrtLookupCandidate> preferred = matched
                .Where(c => c.IsRework == expectedRework)
                .ToList();
            if (preferred.Count == 0)
            {
                preferred = matched;
            }
            result.Selected = LegacyBest(preferred);
            result.Ambiguous = preferred.Count > 1;
            return result;
        }

        /// <summary>没有指定领退工令时的旧行为：正常行优先，再按 PALLET_NO、SEQ_NO 升序。</summary>
        private static OrtLookupCandidate LegacyBest(IEnumerable<OrtLookupCandidate> rows)
        {
            return rows
                .OrderBy(r => r.IsRework ? 1 : 0)
                .ThenBy(r => r.PalletNo ?? string.Empty, StringComparer.OrdinalIgnoreCase)
                .ThenBy(r => r.SeqNo ?? string.Empty, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault();
        }
    }
}
