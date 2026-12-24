using ORT一键报告.Models;
using ORT一键报告.Services;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 计划↔领退配对检查/人工指定：
    /// - 右键具体计划「领退配对…」进入单条模式；
    /// - 工具菜单「领退配对检查…」列出所有 RT 计划的未解决/冲突项，逐条人工指定并保存。
    /// 人工绑定存到 plans.ManualRequisitionId，优先于自动评分且不会被刷新覆盖。
    /// </summary>
    public partial class WindowOrtPlanPairing : Window
    {
        private readonly OrtAutoUploadService _autoUpload;
        private readonly long? _focusPlanId;
        private List<Plan> _allPlans = new();
        private List<Requisition> _allReqs = new();
        private List<PlanRow> _rows = new();
        private Dictionary<long, OrtPlanPairingResult> _pairings = new();

        public bool Changed { get; private set; }

        public WindowOrtPlanPairing(OrtAutoUploadService autoUpload, long? focusPlanId = null)
        {
            InitializeComponent();
            _autoUpload = autoUpload ?? throw new ArgumentNullException(nameof(autoUpload));
            _focusPlanId = focusPlanId;
            if (_focusPlanId.HasValue)
            {
                chk_onlyProblems.Visibility = Visibility.Collapsed;
                Title = "领退配对 - 指定当前计划的领退记录";
                txt_header.Text = "当前计划的领退匹配有歧义或想更正时，从右侧同机种候选中选一条，点「绑定所选领退」。"
                                  + "人工绑定会一直保留，后续自动上传/检查/刷新都优先使用它；同一领退可被多条计划共用。";
            }
            else
            {
                txt_header.Text = "列出所有未解决/冲突的 RT 计划配对。选中左侧计划后，在右侧同机种候选中选一条并点「绑定所选领退」。"
                                  + "取消勾选可查看全部 RT 计划（含自动/人工已配对）。同一领退可被多条计划共用。";
            }
            Loaded += (_, _) => RefreshPlanRows(null);
        }

        private void ReloadLists()
        {
            _allPlans = _autoUpload.LoadPlans();
            _allReqs = _autoUpload.LoadRequisitions();
        }

        private void RefreshPlanRows(long? keepPlanId)
        {
            try
            {
                ReloadLists();
                _pairings = OrtPlanPairing.ResolveAll(_allPlans, _allReqs);
                IEnumerable<Plan> source = _allPlans;
                if (_focusPlanId.HasValue)
                {
                    source = source.Where(p => p.Id == _focusPlanId.Value);
                }
                else
                {
                    if (chk_onlyProblems.IsChecked == true)
                    {
                        source = source.Where(p =>
                        {
                            if ((p.JobNo ?? "").TrimStart().StartsWith("Q", StringComparison.OrdinalIgnoreCase)) return false;
                            return !(_pairings.TryGetValue(p.Id, out OrtPlanPairingResult pr) && pr.IsResolved);
                        });
                    }
                    else
                    {
                        source = source.Where(p => !(p.JobNo ?? "").TrimStart().StartsWith("Q", StringComparison.OrdinalIgnoreCase));
                    }
                }
                var rows = source.Select(p =>
                {
                    OrtPlanPairingResult r = _pairings.TryGetValue(p.Id, out OrtPlanPairingResult cached)
                        ? cached
                        : OrtPlanPairing.Resolve(p, _allPlans, _allReqs);
                    return new PlanRow
                    {
                        Plan = p,
                        JobNo = p.JobNo ?? "",
                        ModelName = p.ModelName ?? "",
                        StartDate = p.StartDate?.ToString("yyyy/MM/dd") ?? "",
                        RequisitionNo = r.RequisitionNo,
                        StateText = r.ShortReason,
                        Reason = r.Reason,
                        IsManual = r.IsManual,
                        IsProblem = !r.IsResolved,
                    };
                }).OrderBy(x => x.IsProblem ? 0 : 1)
                  .ThenBy(x => x.IsManual ? 1 : 0)
                  .ThenByDescending(x => x.Plan.StartDate ?? DateTime.MinValue)
                  .ToList();
                _rows = rows;
                grid_plans.ItemsSource = rows;
                PlanRow keep = rows.FirstOrDefault(x => x.Plan.Id == keepPlanId) ?? rows.FirstOrDefault();
                if (keep != null)
                {
                    grid_plans.SelectedItem = keep;
                    grid_plans.ScrollIntoView(keep);
                }
                else
                {
                    grid_candidates.ItemsSource = null;
                    txt_status.Text = chk_onlyProblems.IsChecked == true
                        ? "当前没有未解决 / 冲突的 RT 计划配对；取消勾选「只看未解决 / 冲突的计划」可查看全部。"
                        : "没有可显示的计划。";
                }
                if (_focusPlanId.HasValue && rows.Count == 0)
                {
                    txt_status.Text = "该计划记录已不存在，请刷新计划表。";
                }
            }
            catch (Exception ex)
            {
                txt_status.Text = "读取计划/领退记录失败：" + ex.Message;
            }
        }

        private PlanRow CurrentPlanRow => grid_plans.SelectedItem as PlanRow;

        private CandidateRow CurrentCandidateRow => grid_candidates.SelectedItem as CandidateRow;

        private void Chk_OnlyProblems_Click(object sender, RoutedEventArgs e)
        {
            long? keep = CurrentPlanRow?.Plan.Id;
            RefreshPlanRows(keep);
        }

        private void Grid_Plans_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            LoadCandidates();
        }

        private void LoadCandidates()
        {
            PlanRow row = CurrentPlanRow;
            if (row == null)
            {
                grid_candidates.ItemsSource = null;
                return;
            }
            OrtPlanPairingResult resolved = _pairings.TryGetValue(row.Plan.Id, out OrtPlanPairingResult cached)
                ? cached
                : OrtPlanPairing.Resolve(row.Plan, _allPlans, _allReqs);
            var list = OrtPlanPairing.RankCandidates(row.Plan, _allReqs).Select(c => new CandidateRow
            {
                Candidate = c,
                Requisition = c.Requisition,
                IsCurrent = resolved.IsResolved && resolved.Requisition.Id == c.Requisition.Id,
            }).ToList();
            grid_candidates.ItemsSource = list;
            CandidateRow pick = list.FirstOrDefault(c => c.IsCurrent)
                ?? list.FirstOrDefault(c => c.Candidate.Score.HasEvidence)
                ?? list.FirstOrDefault();
            if (pick != null)
            {
                grid_candidates.SelectedItem = pick;
                grid_candidates.ScrollIntoView(pick);
            }
            txt_status.Text = row.Reason;
        }

        private void Grid_Candidates_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            // 选中提示可留空，绑定按钮直接用当前选中项
        }

        private void Btn_Bind_Click(object sender, RoutedEventArgs e) => BindCurrent();

        private void Grid_Candidates_MouseDoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e) => BindCurrent();

        private void BindCurrent()
        {
            PlanRow planRow = CurrentPlanRow;
            CandidateRow candidate = CurrentCandidateRow;
            if (planRow == null || candidate?.Requisition == null)
            {
                txt_status.Text = "请先在左侧选中计划，再在右侧选中一条候选领退。";
                return;
            }
            if (_autoUpload.SaveManualRequisition(planRow.Plan.Id, candidate.Requisition.Id, out string error))
            {
                Changed = true;
                string message = $"已保存人工配对：{planRow.JobNo} → 领退 {candidate.RequisitionNo}；后续自动配对/自动上传/报告状态都会优先使用。";
                RefreshPlanRows(planRow.Plan.Id);
                txt_status.Text = message;
            }
            else
            {
                txt_status.Text = "保存失败：" + error;
                MessageBoxEx.Show(this, error, "领退配对", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void Btn_Clear_Click(object sender, RoutedEventArgs e)
        {
            PlanRow planRow = CurrentPlanRow;
            if (planRow == null)
            {
                txt_status.Text = "请先在左侧选中计划。";
                return;
            }
            if (_autoUpload.SaveManualRequisition(planRow.Plan.Id, null, out string error))
            {
                Changed = true;
                string message = $"已清除 {planRow.JobNo} 的人工配对，恢复按工令/回线工令/日期自动评分。";
                RefreshPlanRows(planRow.Plan.Id);
                txt_status.Text = message;
            }
            else
            {
                txt_status.Text = "清除失败：" + error;
                MessageBoxEx.Show(this, error, "领退配对", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e) => Close();

        public sealed class PlanRow
        {
            public Plan Plan { get; set; }
            public string JobNo { get; set; } = "";
            public string ModelName { get; set; } = "";
            public string StartDate { get; set; } = "";
            public string RequisitionNo { get; set; } = "";
            public string StateText { get; set; } = "";
            public string Reason { get; set; } = "";
            public bool IsManual { get; set; }
            public bool IsProblem { get; set; }
        }

        public sealed class CandidateRow
        {
            public OrtPlanPairingCandidate Candidate { get; set; }
            public Requisition Requisition { get; set; }
            public bool IsCurrent { get; set; }
            public string CurrentText => IsCurrent ? "当前配对" : "";
            public string RequisitionNo => Requisition?.RequisitionNo ?? "";
            public string RequisitionDate => Requisition?.RequisitionDate?.ToString("yyyy/MM/dd") ?? "";
            public string WorkOrder => OrtPlanPairing.OneLine(Requisition?.WorkOrder);
            public string ReturnRtOrder => Requisition?.ReturnRtOrder ?? "";
            public string FirstSn => OrtPlanPairRules.FirstLine(Requisition?.SN);
            public string Detail => Candidate == null ? "" : Candidate.Reason + "｜" + Candidate.ScoreText;
        }
    }
}
