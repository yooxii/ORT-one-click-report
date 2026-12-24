using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 计划与领退配对的评分（越大越匹配）：
    /// 1) 回线 RT 工令精确命中优先（最具体）；
    /// 2) 工令 token 命中个数；
    /// 3) 领退与计划的工令覆盖率之和（双工令领退 2/2 命中会优于只命中 1/2）；
    /// 4) 日期越接近越好（同一天最好）。
    /// 不比较未用 token 的备注文字；所有 token 都是整词精确比较，不再用整段字符串包含。
    /// </summary>
    public sealed class OrtPlanPairingScore : IComparable<OrtPlanPairingScore>
    {
        public int ReturnRtHits { get; set; }
        public int WorkOrderHits { get; set; }
        public double Coverage { get; set; }
        public int DateDeltaDays { get; set; } = 9999;
        public int RequisitionWorkOrderCount { get; set; }
        public int PlanWorkOrderCount { get; set; }
        public List<string> MatchedWorkOrders { get; set; } = new();
        public List<string> MatchedReturnRtOrders { get; set; } = new();
        public bool HasEvidence => ReturnRtHits > 0 || WorkOrderHits > 0 || DateDeltaDays == 0;

        public int CompareTo(OrtPlanPairingScore other)
        {
            if (other == null) return 1;
            int c = ReturnRtHits.CompareTo(other.ReturnRtHits);
            if (c != 0) return c;
            c = WorkOrderHits.CompareTo(other.WorkOrderHits);
            if (c != 0) return c;
            c = Math.Round(Coverage, 4).CompareTo(Math.Round(other.Coverage, 4));
            if (c != 0) return c;
            return (-DateDeltaDays).CompareTo(-other.DateDeltaDays);
        }

        public bool SameRankAs(OrtPlanPairingScore other) => CompareTo(other) == 0;
    }

    public sealed class OrtPlanPairingCandidate
    {
        public Requisition Requisition { get; set; }
        public OrtPlanPairingScore Score { get; set; }
        public bool IsTop { get; set; }
        public string Reason { get; set; } = "";
        public string RequisitionNo => Requisition?.RequisitionNo ?? "";
        public string RequisitionDate => Requisition?.RequisitionDate?.ToString("yyyy/MM/dd") ?? "";
        public string WorkOrder => (Requisition?.WorkOrder ?? "").Replace("\r", " ").Replace("\n", " / ");
        public string ReturnRtOrder => Requisition?.ReturnRtOrder ?? "";
        public string FirstSn => OrtPlanPairRules.FirstLine(Requisition?.SN);
        public string ScoreText => Score == null ? "" : $"RT {Score.ReturnRtHits}｜工令 {Score.WorkOrderHits}｜覆盖 {Score.Coverage:0.##}｜日期差 {Score.DateDeltaDays} 天";
    }

    public enum OrtPlanPairingState
    {
        Resolved,
        NoCandidate,
        Ambiguous,
        Conflict,
        ManualMissing,
    }

    public sealed class OrtPlanPairingResult
    {
        public Plan Plan { get; set; }
        public Requisition Requisition { get; set; }
        public bool IsManual { get; set; }
        public OrtPlanPairingState State { get; set; }
        public string Reason { get; set; } = "";
        public List<OrtPlanPairingCandidate> Candidates { get; set; } = new();
        public bool IsResolved => Requisition != null && State == OrtPlanPairingState.Resolved;
        public string RequisitionNo => Requisition?.RequisitionNo ?? "";
        public string ShortReason => IsManual ? "人工指定" : State switch
        {
            OrtPlanPairingState.Resolved => "自动配对",
            OrtPlanPairingState.NoCandidate => "无候选领退",
            OrtPlanPairingState.Ambiguous => "多个领退评分相同",
            OrtPlanPairingState.Conflict => "另一条计划更匹配该领退",
            OrtPlanPairingState.ManualMissing => "人工指定的领退已不存在",
            _ => "",
        };
    }

    /// <summary>
    /// 计划↔领退配对的新规则（生产流程统一使用这一套）：
    /// - 同机种为前提；
    /// - 备注里的工令/回线 RT 工令拆成整 token 精确匹配；
    /// - 计划自身先按评分选唯一最佳领退；同分不猜，交给人工；
    /// - 允许一条领退被多条计划共用（同批样品的不同测试项目/重测），不再要求反向唯一；
    ///   但若同一条领退另有明显更匹配的计划（评分更高），本计划不自动抢，交给人工确认；
    /// - 人工在计划上指定的领退（Plan.ManualRequisitionId）优先于自动规则，且不会被重新计算覆盖。
    /// </summary>
    public static class OrtPlanPairing
    {
        private static readonly Regex TokenPattern = new(@"[A-Za-z0-9]+(?:[-_/][A-Za-z0-9]+)*",
            RegexOptions.Compiled | RegexOptions.CultureInvariant);

        private sealed class RequisitionTokens
        {
            public HashSet<string> WorkOrder { get; set; } = new(StringComparer.OrdinalIgnoreCase);
            public HashSet<string> ReturnRt { get; set; } = new(StringComparer.OrdinalIgnoreCase);
        }

        private sealed class PairingContext
        {
            public List<Requisition> Requisitions { get; set; } = new();
            public HashSet<string> AllWorkOrderTokens { get; set; } = new(StringComparer.OrdinalIgnoreCase);
            public Dictionary<Requisition, RequisitionTokens> ByRequisition { get; set; } = new();
        }

        public static HashSet<string> Tokens(string text)
        {
            var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Match match in TokenPattern.Matches(text ?? ""))
            {
                result.Add(match.Value.ToUpperInvariant());
            }
            return result;
        }

        private static PairingContext BuildContext(IEnumerable<Requisition> allReqs)
        {
            var ctx = new PairingContext();
            foreach (Requisition req in (allReqs ?? Enumerable.Empty<Requisition>()).Where(r => r != null))
            {
                if (ctx.ByRequisition.ContainsKey(req)) continue;
                var wo = Tokens(req.WorkOrder);
                var rt = Tokens(req.ReturnRtOrder);
                ctx.ByRequisition[req] = new RequisitionTokens { WorkOrder = wo, ReturnRt = rt };
                ctx.AllWorkOrderTokens.UnionWith(wo);
                ctx.Requisitions.Add(req);
            }
            return ctx;
        }

        private static int DateDelta(Plan plan, Requisition req)
        {
            DateTime? a = plan?.StartDate?.Date;
            DateTime? b = req?.RequisitionDate?.Date;
            if (!a.HasValue || !b.HasValue) return 9999;
            return Math.Abs((a.Value - b.Value).Days);
        }

        private static OrtPlanPairingCandidate ScoreCore(Plan plan, Requisition req, PairingContext ctx,
            HashSet<string> planTokens)
        {
            if (plan == null || req == null) return null;
            if (!ctx.ByRequisition.TryGetValue(req, out RequisitionTokens reqTokens)) return null;
            var planWo = planTokens.Where(t => ctx.AllWorkOrderTokens.Contains(t)).ToList();
            var woHits = reqTokens.WorkOrder.Where(planTokens.Contains).OrderBy(t => t).ToList();
            var rtHits = reqTokens.ReturnRt.Where(planTokens.Contains).OrderBy(t => t).ToList();
            double reqCov = reqTokens.WorkOrder.Count > 0 ? (double)woHits.Count / reqTokens.WorkOrder.Count : 0;
            double planCov = planWo.Count > 0 ? (double)woHits.Count / planWo.Count : 0;
            var score = new OrtPlanPairingScore
            {
                ReturnRtHits = rtHits.Count,
                WorkOrderHits = woHits.Count,
                Coverage = Math.Round(reqCov + planCov, 4),
                DateDeltaDays = DateDelta(plan, req),
                RequisitionWorkOrderCount = reqTokens.WorkOrder.Count,
                PlanWorkOrderCount = planWo.Count,
                MatchedWorkOrders = woHits,
                MatchedReturnRtOrders = rtHits,
            };
            return new OrtPlanPairingCandidate
            {
                Requisition = req,
                Score = score,
                Reason = BuildReason(req, score),
            };
        }

        public static OrtPlanPairingCandidate ScoreCandidate(Plan plan, Requisition req, IEnumerable<Requisition> allReqs)
        {
            var ctx = BuildContext(allReqs);
            if (!ctx.ByRequisition.ContainsKey(req)) return null;
            return ScoreCore(plan, req, ctx, Tokens(plan?.Remark));
        }

        private static string BuildReason(Requisition req, OrtPlanPairingScore score)
        {
            var parts = new List<string>();
            if (score.MatchedReturnRtOrders.Count > 0)
            {
                parts.Add("回线RT工令 " + string.Join("/", score.MatchedReturnRtOrders) + " 命中");
            }
            if (score.WorkOrderHits > 0)
            {
                parts.Add($"工令 {string.Join("/", score.MatchedWorkOrders)} 命中（领退覆盖 {score.WorkOrderHits}/{Math.Max(1, score.RequisitionWorkOrderCount)}）");
            }
            if (score.DateDeltaDays == 0) parts.Add("领用日期 = 计划开始日期");
            else if (score.DateDeltaDays < 9999) parts.Add($"领用日期与计划开始日期相差 {score.DateDeltaDays} 天");
            else parts.Add("日期缺失");
            if (parts.Count == 0) parts.Add("同机种");
            return string.Join("；", parts);
        }

        private static List<OrtPlanPairingCandidate> RankCore(Plan plan, PairingContext ctx)
        {
            if (plan == null) return new List<OrtPlanPairingCandidate>();
            var planTokens = Tokens(plan.Remark);
            return ctx.Requisitions
                .Where(r => OrtPlanPairRules.SameText(r.ModelName, plan.ModelName))
                .Select(r => ScoreCore(plan, r, ctx, planTokens))
                .Where(c => c != null)
                .OrderByDescending(c => c.Score)
                .ThenBy(c => c.Score?.DateDeltaDays ?? 9999)
                .ThenBy(c => c.RequisitionNo, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        /// <summary>同机种的全部领退按评分降序（无命中证据的也放最后，供人工选择时查看）。</summary>
        public static List<OrtPlanPairingCandidate> RankCandidates(Plan plan, IEnumerable<Requisition> allReqs)
        {
            return RankCore(plan, BuildContext(allReqs));
        }

        private static List<OrtPlanPairingCandidate> EvidenceOnly(List<OrtPlanPairingCandidate> ranked)
        {
            return ranked.Where(c => c.Score.HasEvidence).ToList();
        }

        /// <summary>
        /// 解析一条计划的领退记录。allPlans 用于反向「互选」检查（允许一条领退对多计划，但更匹配的计划优先）；
        /// 可传 null 只做单向解析。
        /// </summary>
        public static OrtPlanPairingResult Resolve(Plan plan, IEnumerable<Plan> allPlans, IEnumerable<Requisition> allReqs)
        {
            var plans = (allPlans ?? Enumerable.Empty<Plan>()).Where(p => p != null).ToList();
            return ResolveCore(plan, plans, BuildContext(allReqs));
        }

        /// <summary>批量解析（共享一次 token 索引，界面异常清单/报告状态同步用）。</summary>
        public static Dictionary<long, OrtPlanPairingResult> ResolveAll(IEnumerable<Plan> plans, IEnumerable<Requisition> allReqs)
        {
            var planList = (plans ?? Enumerable.Empty<Plan>()).Where(p => p != null).ToList();
            PairingContext ctx = BuildContext(allReqs);
            var result = new Dictionary<long, OrtPlanPairingResult>();
            foreach (Plan plan in planList)
            {
                result[plan.Id] = ResolveCore(plan, planList, ctx);
            }
            return result;
        }

        private static OrtPlanPairingResult ResolveCore(Plan plan, List<Plan> allPlans, PairingContext ctx)
        {
            var result = new OrtPlanPairingResult { Plan = plan };
            if (plan == null)
            {
                result.State = OrtPlanPairingState.NoCandidate;
                result.Reason = "没有计划记录";
                return result;
            }
            var reqs = ctx.Requisitions;
            var ranked = RankCore(plan, ctx);
            if (plan.ManualRequisitionId.HasValue && plan.ManualRequisitionId.Value > 0)
            {
                Requisition chosen = reqs.FirstOrDefault(r => r.Id == plan.ManualRequisitionId.Value);
                if (chosen == null)
                {
                    result.State = OrtPlanPairingState.ManualMissing;
                    result.Reason = $"计划 {plan.JobNo} 人工指定的领退记录（Id {plan.ManualRequisitionId.Value}）已不存在，请重新指定";
                    return result;
                }
                if (!OrtPlanPairRules.SameText(chosen.ModelName, plan.ModelName))
                {
                    result.State = OrtPlanPairingState.ManualMissing;
                    result.Reason = $"计划 {plan.JobNo} 人工指定的领退 {chosen.RequisitionNo} 机种（{chosen.ModelName}）与计划（{plan.ModelName}）不一致，请重新指定";
                    return result;
                }
                result.Requisition = chosen;
                result.State = OrtPlanPairingState.Resolved;
                result.IsManual = true;
                result.Reason = $"人工指定领退：{chosen.RequisitionNo}（{chosen.RequisitionDate:yyyy/MM/dd}；工令 {OneLine(chosen.WorkOrder)}）";
                result.Candidates = ranked.Take(12).ToList();
                return result;
            }

            var parsed = EvidenceOnly(ranked);
            if (parsed.Count == 0)
            {
                result.State = OrtPlanPairingState.NoCandidate;
                result.Reason = $"计划 {plan.JobNo}（{plan.ModelName}）找不到候选领退：没有相同机种的工令/回线工令命中，也没有同机种同日期领退";
                result.Candidates = ranked.Take(8).ToList();
                return result;
            }
            OrtPlanPairingScore topScore = parsed[0].Score;
            var top = parsed.Where(c => c.Score.SameRankAs(topScore)).ToList();
            if (top.Count > 1)
            {
                result.State = OrtPlanPairingState.Ambiguous;
                result.Reason = $"计划 {plan.JobNo} 有 {top.Count} 条领退评分相同，无法唯一确定：" + string.Join("、", top.Select(c => c.RequisitionNo));
                result.Candidates = top;
                return result;
            }
            OrtPlanPairingCandidate best = top[0];
            if (allPlans.Count > 0)
            {
                // 反向互选检查：同领退下有没有明显更匹配的其他计划（同分可以共用，不算冲突）
                var others = new List<(OrtPlanPairingCandidate candidate, Plan plan)>();
                foreach (Plan other in allPlans)
                {
                    if (other == null || other.Id == plan.Id) continue;
                    if (!OrtPlanPairRules.SameText(other.ModelName, best.Requisition.ModelName)) continue;
                    OrtPlanPairingCandidate scored = ScoreCore(other, best.Requisition, ctx, Tokens(other.Remark));
                    if (scored != null && scored.Score.HasEvidence) others.Add((scored, other));
                }
                var bestOther = others.OrderByDescending(x => x.candidate.Score).FirstOrDefault();
                if (bestOther.candidate != null && bestOther.candidate.Score.CompareTo(best.Score) > 0)
                {
                    result.State = OrtPlanPairingState.Conflict;
                    result.Reason = $"计划 {plan.JobNo} 最匹配的领退 {best.Requisition.RequisitionNo}，但另一条计划 {bestOther.plan.JobNo} 比它更匹配（{bestOther.candidate.Reason}）；请人工指定";
                    result.Candidates = top.Concat(parsed.Skip(1).Take(7)).Distinct().ToList();
                    return result;
                }
            }
            result.Requisition = best.Requisition;
            result.State = OrtPlanPairingState.Resolved;
            result.Reason = $"自动配对领退 {best.RequisitionNo}：{best.Reason}";
            result.Candidates = ranked.Take(12).ToList();
            return result;
        }

        /// <summary>从领退反查当前解析到它的计划（人工指定的也算；允许返回多条）。</summary>
        public static List<Plan> ResolvedPlansForRequisition(Requisition req, IEnumerable<Plan> allPlans,
            IEnumerable<Requisition> allReqs)
        {
            var plans = (allPlans ?? Enumerable.Empty<Plan>()).Where(p => p != null).ToList();
            if (req == null) return new List<Plan>();
            PairingContext ctx = BuildContext(allReqs);
            return plans.Where(p =>
            {
                var r = ResolveCore(p, plans, ctx);
                return r.IsResolved && r.Requisition.Id == req.Id;
            }).ToList();
        }

        public static string OneLine(string text)
        {
            return (text ?? "").Replace("\r", "").Replace("\n", " / ").Trim();
        }
    }
}
