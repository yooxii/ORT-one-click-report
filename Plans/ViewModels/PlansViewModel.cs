using CommunityToolkit.Mvvm.ComponentModel;
using Microsoft.Extensions.DependencyInjection;
using Newtonsoft.Json;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using ORT一键报告.Utils;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Threading;
using System.Threading.Tasks;

namespace ORT一键报告.Plans.ViewModels
{
    /// <summary>
    /// 单列筛选条件：列属性名 + 列标题 + 该列全部可选值 + 已选值。
    /// 已选值为空表示"全部"（不过滤）；值统一按表格显示文本存储，日期为 yyyy/M/d。
    /// </summary>
    public class ColumnFilter
    {
        /// <summary>列绑定的属性名（如 ModelName）</summary>
        public string Property { get; }

        /// <summary>列标题（筛选菜单显示用，已本地化）</summary>
        public string Label { get; set; }

        /// <summary>该列全部可选值（去重并排序）</summary>
        public List<string> Options { get; } = [];

        /// <summary>已选中的值（空集合表示不过滤）</summary>
        public HashSet<string> Selected { get; } = new(StringComparer.Ordinal);

        /// <summary>该列是否有生效的筛选</summary>
        public bool IsActive => Selected.Count > 0;

        public ColumnFilter(string property, string label)
        {
            Property = property;
            Label = label;
        }
    }

    /// <summary>
    /// 领退和计划主界面 ViewModel：领退表与计划表分表展示（两个 Tab），
    /// 暂存修改 + 手动提交 + 变更日志，自动补全（D/C、線別、回线RT工令、工作编号等）。
    /// </summary>
    public partial class PlansViewModel : ObservableObject
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly DatabaseService _db;
        private readonly PlanExcelService _excelService;
        private readonly IPathService _pathService;
        private readonly IPermissionService _permission;
        private readonly ReviewService _reviewService;
        private readonly AdminService _adminService;
        private readonly AppSettingsService _appSettings;
        private readonly ReportScanService _reportScan;
        private readonly HighCostTaskCoordinator _coordinator;

        /// <summary>SAP和BAP 测试记录登记（提交保存成功后按勾选项自动登记 SIM621）</summary>
        private readonly OrtRegistrationService _ortRegistrar;

        /// <summary>
        /// 报告链接缓存：工作编号 → 报告夹信息（扫描自报告路径）
        /// </summary>
        private readonly Dictionary<string, ReportLink> _reportLinks = [];

        /// <summary>
        /// 计划表列筛选：列属性名 → 筛选条件（每列最多一个条件，互相独立）
        /// </summary>
        private readonly Dictionary<string, ColumnFilter> _planFilters = new(StringComparer.Ordinal);

        /// <summary>计划表状况徽章快捷筛选：空 = 全部；否则为 PlanStatusKind.Ongoing / Pending / Closed。</summary>
        private string _planStatusFilter = "";

        /// <summary>
        /// 领退表列筛选：列属性名 → 筛选条件（与计划表互不影响）
        /// </summary>
        private readonly Dictionary<string, ColumnFilter> _reqFilters = new(StringComparer.Ordinal);

        /// <summary>
        /// 属性取值缓存：(类型, 属性名) → PropertyInfo
        /// </summary>
        private static readonly Dictionary<(Type, string), System.Reflection.PropertyInfo> PropertyCache = [];

        /* ###############################  领退表集合  ################################ */

        /// <summary>
        /// 领退表全部记录
        /// </summary>
        public ObservableCollection<Requisition> Requisitions { get; } = [];

        /// <summary>
        /// 领退表带筛选的视图
        /// </summary>
        public ICollectionView RequisitionsView { get; }

        private Requisition _selectedRequisition;
        /// <summary>
        /// 当前选中的领退表记录
        /// </summary>
        public Requisition SelectedRequisition { get => _selectedRequisition; set => SetProperty(ref _selectedRequisition, value); }

        /* ###############################  计划表集合  ################################ */

        /// <summary>
        /// 计划表全部记录
        /// </summary>
        public ObservableCollection<Plan> Plans { get; } = [];

        /// <summary>
        /// 计划表带筛选的视图
        /// </summary>
        public ICollectionView PlansView { get; }

        private Plan _selectedPlan;
        /// <summary>
        /// 当前选中的计划表记录
        /// </summary>
        public Plan SelectedPlan { get => _selectedPlan; set => SetProperty(ref _selectedPlan, value); }

        /// <summary>
        /// 计划表当前生效的列筛选（供界面显示筛选状态）
        /// </summary>
        public IReadOnlyDictionary<string, ColumnFilter> PlanFilters => _planFilters;

        /* ---------- 计划表状况统计（搜索栏右侧显示，随搜索与列筛选变化） ---------- */

        private int _ongoingCount;
        /// <summary>当前可见（已过搜索与列筛选）的计划里「测试中」的条数</summary>
        public int OngoingCount { get => _ongoingCount; private set => SetProperty(ref _ongoingCount, value); }

        private int _pendingCount;
        /// <summary>当前可见的计划里「预排测试」的条数</summary>
        public int PendingCount { get => _pendingCount; private set => SetProperty(ref _pendingCount, value); }

        private int _closedCount;
        /// <summary>当前可见的计划里「已结案」的条数</summary>
        public int ClosedCount { get => _closedCount; private set => SetProperty(ref _closedCount, value); }

        /// <summary>当前生效的计划状况徽章筛选（空表示未按状况徽章筛选）。</summary>
        public string PlanStatusFilter => _planStatusFilter;

        public bool IsOngoingStatusFilterActive => string.Equals(_planStatusFilter, PlanStatusKind.Ongoing, StringComparison.OrdinalIgnoreCase);
        public bool IsPendingStatusFilterActive => string.Equals(_planStatusFilter, PlanStatusKind.Pending, StringComparison.OrdinalIgnoreCase);
        public bool IsClosedStatusFilterActive => string.Equals(_planStatusFilter, PlanStatusKind.Closed, StringComparison.OrdinalIgnoreCase);

        /// <summary>状况徽章筛选的匹配规则（纯规则，便于单元测试）。</summary>
        public static bool MatchesPlanStatusFilter(string status, string filter)
        {
            if (string.IsNullOrWhiteSpace(filter))
            {
                return true;
            }
            return string.Equals(PlanStatusKind.Of(status), filter.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>状况徽章点击后的下一个筛选值：同一徽章再点取消，另一个徽章直接切换（纯规则）。</summary>
        public static string TogglePlanStatusFilterValue(string current, string kind)
        {
            string normalized = (kind ?? "").Trim().ToLowerInvariant();
            if (normalized != PlanStatusKind.Ongoing && normalized != PlanStatusKind.Pending && normalized != PlanStatusKind.Closed)
            {
                return current ?? "";
            }
            return string.Equals((current ?? "").Trim(), normalized, StringComparison.OrdinalIgnoreCase) ? "" : normalized;
        }

        private void NotifyPlanStatusFilterChanged()
        {
            OnPropertyChanged(nameof(PlanStatusFilter));
            OnPropertyChanged(nameof(IsOngoingStatusFilterActive));
            OnPropertyChanged(nameof(IsPendingStatusFilterActive));
            OnPropertyChanged(nameof(IsClosedStatusFilterActive));
        }

        /// <summary>
        /// 点右上角状况徽章：没筛选→筛选该状况；同一徽章→取消；另一个徽章→直接切换。
        /// 徽章与列头的「状况」列筛选互斥，避免两个状况条件叠加出空表；其它筛选保持不动。
        /// </summary>
        public void TogglePlanStatusFilter(string kind)
        {
            string next = TogglePlanStatusFilterValue(_planStatusFilter, kind);
            if (string.Equals(next, _planStatusFilter, StringComparison.Ordinal))
            {
                return;
            }
            _planStatusFilter = next;
            _planFilters.Remove(nameof(Plan.Status));
            NotifyPlanStatusFilterChanged();
            SafeRefresh(PlansView);
            UpdateStatusCounts();
        }

        /// <summary>
        /// 刷新状况统计：统计当前搜索与列筛选后的计划（不含右上角徽章筛选本身），
        /// 这样点了「进行中」后，另外两个徽章数字仍然可用于直接切换。
        /// </summary>
        public void UpdateStatusCounts()
        {
            int ongoing = 0, pending = 0, closed = 0;
            foreach (Plan plan in Plans)
            {
                if (!MatchesPlanBaseFilters(plan))
                {
                    continue;
                }
                switch (PlanStatusKind.Of(plan.Status))
                {
                    case PlanStatusKind.Ongoing:
                        ongoing++;
                        break;
                    case PlanStatusKind.Pending:
                        pending++;
                        break;
                    case PlanStatusKind.Closed:
                        closed++;
                        break;
                }
            }
            OngoingCount = ongoing;
            PendingCount = pending;
            ClosedCount = closed;
        }

        /// <summary>
        /// 领退表当前生效的列筛选
        /// </summary>
        public IReadOnlyDictionary<string, ColumnFilter> ReqFilters => _reqFilters;

        private string _statusMessage = "就绪";
        /// <summary>
        /// 状态栏消息
        /// </summary>
        public string StatusMessage { get => _statusMessage; set => SetProperty(ref _statusMessage, value); }

        /// <summary>
        /// 导入/导出/清空权限（技术员及以上）
        /// </summary>
        public bool CanImportExport => _permission.Can("plan.import");

        /// <summary>
        /// 新增/编辑/删除权限（普通用户及以上；普通用户提交审核）
        /// </summary>
        public bool CanEdit => _permission.Can("plan.edit");

        /// <summary>
        /// 当前编辑是否需提交审核（普通用户）
        /// </summary>
        public bool NeedsReview => _permission.PlanEditNeedsReview;

        /// <summary>
        /// 是否允许表格内直接编辑（技术员及以上）
        /// </summary>
        public bool CanGridEdit => CanEdit && !NeedsReview;

        /// <summary>
        /// 表格是否只读（XAML 绑定用）
        /// </summary>
        public bool IsGridReadOnly => !CanGridEdit;

        /* ###############################  暂存修改  ################################ */

        private readonly Dictionary<long, Plan> _planOriginals = [];
        private readonly Dictionary<long, Requisition> _reqOriginals = [];
        private readonly List<Plan> _pendingPlanAdded = [];
        private readonly List<Requisition> _pendingReqAdded = [];
        private readonly Dictionary<long, Plan> _pendingPlanDeleted = [];
        private readonly Dictionary<long, Requisition> _pendingReqDeleted = [];

        /// <summary>
        /// 改过的存量行 Id（行对象一改属性就登记；判断"有没有未提交修改"不再逐行做 JSON 对比，
        /// 避免每次单元格编辑、每次命令重新查询都把整张表序列化一遍——那是卡顿的主因）。
        /// </summary>
        private readonly HashSet<long> _planDirty = [];
        private readonly HashSet<long> _reqDirty = [];

        /// <summary>列头筛选候选项缓存（列 → 数据版本 + 去重值）；数据一变版本号就加一，缓存自然失效</summary>
        private readonly Dictionary<(bool, string), (int Version, List<string> Values)> _columnValuesCache = [];
        private int _columnValueVersion;

        /// <summary>参与快照对比的属性（排除 [JsonIgnore] 的显示用属性，如 HasReportLink）</summary>
        private static readonly System.Reflection.PropertyInfo[] PlanTracked = RowSnapshot.TrackedProperties(typeof(Plan));
        private static readonly System.Reflection.PropertyInfo[] ReqTracked = RowSnapshot.TrackedProperties(typeof(Requisition));
        private static readonly HashSet<string> PlanTrackedNames = new(PlanTracked.Select(p => p.Name), StringComparer.Ordinal);

        /// <summary>
        /// 行对象有改动就记到脏集合里（只登记参与存储/快照的属性）
        /// </summary>
        private void OnPlanRowChanged(object sender, System.ComponentModel.PropertyChangedEventArgs e)
        {
            if (sender is not Plan plan || e.PropertyName == null || !PlanTrackedNames.Contains(e.PropertyName))
            {
                return;
            }
            _columnValueVersion++;
            if (plan.Id > 0)
            {
                _planDirty.Add(plan.Id);
            }
        }

        private void OnReqRowChanged(object sender, System.ComponentModel.PropertyChangedEventArgs e)
        {
            if (sender is not Requisition req || e.PropertyName == null)
            {
                return;
            }
            _columnValueVersion++;
            if (req.Id > 0)
            {
                _reqDirty.Add(req.Id);
            }
        }

        private void AttachPlanRow(Plan plan)
        {
            if (plan != null)
            {
                plan.PropertyChanged += OnPlanRowChanged;
            }
        }

        private void AttachReqRow(Requisition req)
        {
            if (req != null)
            {
                req.PropertyChanged += OnReqRowChanged;
            }
        }

        /// <summary>行快照（对象本身都是字符串/日期等值类型字段，浅拷贝即等于深拷贝）</summary>
        private static T CloneRow<T>(T source) where T : class => RowSnapshot.Clone(source);

        /// <summary>按属性逐项比较两行是否一致（比 JSON 序列化比对快一个数量级）</summary>
        private static bool SameValues(object a, object b, System.Reflection.PropertyInfo[] properties)
            => RowSnapshot.AreSame(a, b, properties);

        /// <summary>
        /// 是否有未提交的修改（脏集合为空时直接判否，不再扫全表）
        /// </summary>
        public bool HasPendingChanges => _pendingPlanAdded.Count > 0 || _pendingReqAdded.Count > 0
            || _pendingPlanDeleted.Count > 0 || _pendingReqDeleted.Count > 0
            || (_planDirty.Count > 0 && DetectPlanModifiedCount() > 0)
            || (_reqDirty.Count > 0 && DetectReqModifiedCount() > 0);

        /// <summary>
        /// 未提交修改的描述（状态栏显示）：修改条数只算一次
        /// </summary>
        public string PendingText
        {
            get
            {
                int modified = DetectPlanModifiedCount() + DetectReqModifiedCount();
                bool any = modified > 0
                    || _pendingPlanAdded.Count > 0 || _pendingReqAdded.Count > 0
                    || _pendingPlanDeleted.Count > 0 || _pendingReqDeleted.Count > 0;
                return any
                    ? string.Format(LanguageService.Get("Plans_PendingFormat"), _pendingReqAdded.Count, _pendingPlanAdded.Count,
                        modified, _pendingPlanDeleted.Count + _pendingReqDeleted.Count)
                    : LanguageService.Get("Plans_NoPending");
            }
        }

        /// <summary>
        /// 领退记录已暂存（新增窗口保存后触发）：界面据此把这条「待提交」的记录滚动到可见处选中，
        /// 相当于提交前先在表格里预览一眼。
        /// </summary>
        public event Action<Requisition> RequisitionStaged;

        /// <summary>计划记录已暂存（新增窗口保存后触发），与 <see cref="RequisitionStaged"/> 同理</summary>
        public event Action<Plan> PlanStaged;

        /* ###############################  字典  ################################ */

        /// <summary>
        /// 测试项目字典
        /// </summary>
        public List<string> CatalogTestItems { get; private set; } = [];

        /// <summary>
        /// 产品别字典
        /// </summary>
        public List<string> CatalogProducts { get; private set; } = [];

        /// <summary>
        /// 客户别字典
        /// </summary>
        public List<string> CatalogCustomers { get; private set; } = [];

        /// <summary>
        /// 阶段字典
        /// </summary>
        public List<string> CatalogStages { get; private set; } = [];

        /// <summary>
        /// 状况固定枚举
        /// </summary>
        public List<string> CatalogStatuses { get; } = [.. PlanValidation.ValidStatuses];

        /// <summary>
        /// 报告状态可选项（已完成 / 进行中 / 无要求）
        /// </summary>
        public List<string> ReportStatusOptions { get; } = [.. ReportStatusKind.All];

        /* ###############################  新增默认值  ################################ */

        /// <summary>
        /// 新增领退/新增计划时「测试项目」「阶段」的默认预选：取当前计划表里出现最多的一项。
        /// 计划表为空时返回 (null, null)，两个下拉框保持未选。
        /// </summary>
        public (string TestItem, string Stage) GetMostUsedPlanDefaults()
            => (MostUsed(Plans, p => p.TestItem), MostUsed(Plans, p => p.Stage));

        /// <summary>按出现次数取众数，次数相同时按字典序确保结果稳定。</summary>
        private static string MostUsed(IEnumerable<Plan> plans, Func<Plan, string> selector)
            => plans?.Select(selector)
                .Where(v => !string.IsNullOrWhiteSpace(v))
                .Select(v => v.Trim())
                .GroupBy(v => v, StringComparer.Ordinal)
                .OrderByDescending(g => g.Count())
                .ThenBy(g => g.Key, StringComparer.Ordinal)
                .Select(g => g.Key)
                .FirstOrDefault();

        private readonly DispatcherTimer _searchTimer;
        private string _searchKeyword;

        /// <summary>当前搜索关键字的匹配器（去空白、预编译正则；不合法时自动按普通文字匹配）</summary>
        private SearchTextMatcher _searchMatcher = new("");

        /// <summary>当前搜索关键字是否按合法正则匹配（供界面/诊断用）。</summary>
        public bool SearchUsesRegex => _searchMatcher.UsesRegex;

        /// <summary>
        /// 搜索关键字（防抖）：一个搜索框同时过滤领退表与计划表
        /// </summary>
        public string SearchKeyword
        {
            get => _searchKeyword;
            set
            {
                if (SetProperty(ref _searchKeyword, value))
                {
                    _searchMatcher = new SearchTextMatcher(value);
                    OnPropertyChanged(nameof(SearchUsesRegex));
                    _searchTimer.Stop();
                    _searchTimer.Start();
                }
            }
        }

        /* ###############################  最近搜索记忆  ################################ */

        /// <summary>最近搜索最多保留的条数</summary>
        public const int MaxSearchHistory = 10;

        /// <summary>
        /// 最近搜索过的关键字（最新在前，保存在本机设置里，重启后仍在）
        /// </summary>
        public ObservableCollection<string> SearchHistory { get; } = [];

        /// <summary>是否有可选的搜索记忆（界面据此禁用/提示「最近搜索」按钮）</summary>
        public bool HasSearchHistory => SearchHistory.Count > 0;

        /// <summary>
        /// 把一条搜索关键字记进历史：去重（不区分大小写）、最新在前、最多 <paramref name="max"/> 条。
        /// 纯函数（就地修改传入的列表），便于单元测试。
        /// </summary>
        public static void RememberSearchTerm(IList<string> history, string keyword, int max = MaxSearchHistory)
        {
            if (history == null)
            {
                return;
            }
            string term = (keyword ?? "").Trim();
            if (term.Length == 0)
            {
                return;
            }
            for (int i = history.Count - 1; i >= 0; i--)
            {
                if (string.Equals(history[i]?.Trim(), term, StringComparison.OrdinalIgnoreCase))
                {
                    history.RemoveAt(i);
                }
            }
            history.Insert(0, term);
            while (history.Count > Math.Max(1, max))
            {
                history.RemoveAt(history.Count - 1);
            }
        }

        /// <summary>
        /// 载入本机保存的最近搜索（窗口打开时调用一次）
        /// </summary>
        public void LoadSearchHistory()
        {
            SearchHistory.Clear();
            foreach (string term in LocalSettingsStore.Read().PlanSearchHistory ?? [])
            {
                string clean = term?.Trim();
                if (!string.IsNullOrWhiteSpace(clean) && !SearchHistory.Contains(clean, StringComparer.OrdinalIgnoreCase))
                {
                    SearchHistory.Add(clean);
                }
            }
            OnPropertyChanged(nameof(HasSearchHistory));
        }

        /// <summary>
        /// 记住当前搜索关键字（回车搜索、点选历史、关闭窗口时调用）：写进记忆并持久化到本机设置
        /// </summary>
        public void RememberSearch()
        {
            List<string> history = [.. SearchHistory];
            RememberSearchTerm(history, SearchKeyword);
            if (history.SequenceEqual(SearchHistory, StringComparer.Ordinal))
            {
                return;   // 没有变化就不落盘
            }
            SearchHistory.Clear();
            foreach (string term in history)
            {
                SearchHistory.Add(term);
            }
            OnPropertyChanged(nameof(HasSearchHistory));
            LocalSettingsStore.Update(s => s.PlanSearchHistory = history);
        }

        /// <summary>
        /// 用一条搜索记忆过滤（点「最近搜索」里的条目）：同时把它提到最前
        /// </summary>
        public void ApplySearchHistory(string keyword)
        {
            SearchKeyword = keyword;
            RememberSearch();
        }

        /// <summary>
        /// 清空搜索关键字（搜索栏的「清除」按钮）
        /// </summary>
        public void ClearSearch()
        {
            SearchKeyword = "";
        }

        /* ###############################  临时筛选（批量登记）  ################################ */

        /// <summary>领退表的临时筛选（批量回线/入库时把待办记录筛出来）；为空表示不筛</summary>
        private Func<Requisition, bool> _requisitionQuickFilter;

        private string _quickFilterHint;
        /// <summary>临时筛选的界面提示（含筛出的条数）；为空表示当前没有临时筛选</summary>
        public string QuickFilterHint
        {
            get => _quickFilterHint;
            private set => SetProperty(ref _quickFilterHint, value);
        }

        /// <summary>当前是否有临时筛选（提示条是否显示）</summary>
        public bool IsQuickFilterActive => _requisitionQuickFilter != null;

        /// <summary>
        /// 设置或清除领退表的临时筛选（批量登记用）：<paramref name="hintFormat"/> 里的 {0} 填筛出的条数。
        /// 与搜索关键字、列筛选是「同时满足」的关系，不会覆盖用户已有的筛选条件。
        /// </summary>
        public void SetRequisitionQuickFilter(Func<Requisition, bool> predicate, string hintFormat)
        {
            _requisitionQuickFilter = predicate;
            SafeRefresh(RequisitionsView);
            QuickFilterHint = predicate == null
                ? null
                : string.Format(hintFormat ?? "{0}", RequisitionsView.OfType<Requisition>().Count());
            OnPropertyChanged(nameof(IsQuickFilterActive));
        }

        private RelayCommand _clearQuickFilterCommand;
        /// <summary>清除临时筛选（批量登记结束时同步调用）</summary>
        public ICommand ClearQuickFilterCommand => _clearQuickFilterCommand ??= new RelayCommand(() => SetRequisitionQuickFilter(null, null));

        /// <summary>
        /// 安全刷新表格视图：单元格正在编辑（或新增行）时 AddNew/EditItem 事务还没结束，
        /// CollectionView 不允许 Refresh，直接调用会抛 InvalidOperationException。
        /// 这里改为下一个消息循环重试（事务结束后即可刷新），最多重试 5 次；
        /// 仍失败只记日志、不打断用户操作（视图会在后续任意一次刷新时同步）。
        /// 场景：批量登记窗口关闭时会清掉临时筛选并刷新，若此刻用户正在主表格里编辑单元格就会走到这里。
        /// </summary>
        internal static void SafeRefresh(ICollectionView view, int retry = 5)
        {
            if (view == null)
            {
                return;
            }
            try
            {
                view.Refresh();
            }
            catch (InvalidOperationException ex)
            {
                if (retry <= 0)
                {
                    LogManager.GetCurrentClassLogger().Warn($"表格视图刷新失败（编辑事务未结束）：{ex.Message}");
                    return;
                }
                Dispatcher dispatcher = Application.Current?.Dispatcher ?? Dispatcher.CurrentDispatcher;
                dispatcher.BeginInvoke(new Action(() => SafeRefresh(view, retry - 1)), DispatcherPriority.Background);
            }
        }

        /* ###############################  列筛选（表头右键菜单）  ################################ */

        /// <summary>
        /// 取某列的筛选条件（没有则返回 null）
        /// </summary>
        public ColumnFilter GetColumnFilter(bool planTable, string property)
            => property != null && (planTable ? _planFilters : _reqFilters).TryGetValue(property, out ColumnFilter filter) ? filter : null;

        /// <summary>
        /// 该列是否有生效的筛选
        /// </summary>
        public bool IsColumnFiltered(bool planTable, string property) => GetColumnFilter(planTable, property)?.IsActive == true;

        /// <summary>
        /// 该表是否有任何生效的筛选
        /// </summary>
        public bool HasFilters(bool planTable) =>
            (planTable ? _planFilters : _reqFilters).Values.Any(f => f.IsActive)
            || (planTable && !string.IsNullOrEmpty(_planStatusFilter));

        /// <summary>
        /// 某列的去重取值（按表格显示文本，日期为 yyyy/M/d；数字/日期按数值排序）。
        /// 空/null 单元格也作为一项返回（值为 ""，界面显示为「（空白）」，排在最前），便于筛选空值行。
        /// 结果按数据版本缓存：同一列反复右键不会每次都把整张表反射一遍。
        /// </summary>
        public List<string> GetColumnValues(bool planTable, string property)
        {
            if (string.IsNullOrWhiteSpace(property))
            {
                return [];
            }
            (bool, string) key = (planTable, property);
            if (_columnValuesCache.TryGetValue(key, out (int Version, List<string> Values) cached)
                && cached.Version == _columnValueVersion)
            {
                return [.. cached.Values];
            }
            IEnumerable<object> rows = planTable ? Plans.Cast<object>() : Requisitions.Cast<object>();
            List<string> values = rows.Select(r => FormatValue(r, property))
                .Distinct(StringComparer.Ordinal)
                .ToList();
            values.Sort(CompareValues);
            _columnValuesCache[key] = (_columnValueVersion, values);
            return [.. values];
        }

        /// <summary>
        /// 设置某列的筛选值（selected 为空或覆盖全部可选值时视为不过滤）
        /// </summary>
        public void SetColumnFilter(bool planTable, string property, string label, IReadOnlyList<string> options, IEnumerable<string> selected)
        {
            Dictionary<string, ColumnFilter> filters = planTable ? _planFilters : _reqFilters;
            HashSet<string> picked = new(selected ?? [], StringComparer.Ordinal);
            if (options != null && picked.Count >= options.Count)
            {
                // 全选 = 不筛选
                picked.Clear();
            }
            if (picked.Count == 0)
            {
                filters.Remove(property);
            }
            else
            {
                // 列头「状况」筛选与右上角状况徽章是同一维度的筛选，设列筛选时取消徽章筛选。
                if (planTable && property == nameof(Plan.Status) && !string.IsNullOrEmpty(_planStatusFilter))
                {
                    _planStatusFilter = "";
                    NotifyPlanStatusFilterChanged();
                }
                if (!filters.TryGetValue(property, out ColumnFilter filter))
                {
                    filter = new ColumnFilter(property, label);
                    filters[property] = filter;
                }
                filter.Label = label ?? filter.Label;
                filter.Options.Clear();
                if (options != null)
                {
                    filter.Options.AddRange(options);
                }
                filter.Selected.Clear();
                foreach (string value in picked)
                {
                    filter.Selected.Add(value);
                }
            }
            RefreshTable(planTable);
        }

        /// <summary>
        /// 清除某列筛选
        /// </summary>
        public void ClearColumnFilter(bool planTable, string property)
        {
            if ((planTable ? _planFilters : _reqFilters).Remove(property))
            {
                RefreshTable(planTable);
            }
        }

        /// <summary>
        /// 清除该表全部筛选
        /// </summary>
        public void ClearAllFilters(bool planTable)
        {
            Dictionary<string, ColumnFilter> filters = planTable ? _planFilters : _reqFilters;
            bool statusFilterCleared = planTable && !string.IsNullOrEmpty(_planStatusFilter);
            if (filters.Count == 0 && !statusFilterCleared)
            {
                return;
            }
            filters.Clear();
            if (statusFilterCleared)
            {
                _planStatusFilter = "";
                NotifyPlanStatusFilterChanged();
            }
            RefreshTable(planTable);
        }

        private void RefreshTable(bool planTable)
        {
            if (planTable)
            {
                SafeRefresh(PlansView);
                UpdateStatusCounts();
            }
            else
            {
                SafeRefresh(RequisitionsView);
            }
        }

        /// <summary>
        /// 行对象按列取值并格式化为表格显示文本
        /// </summary>
        private static string FormatValue(object row, string property)
        {
            if (row == null || string.IsNullOrWhiteSpace(property))
            {
                return "";
            }
            try
            {
                (Type, string) key = (row.GetType(), property);
                if (!PropertyCache.TryGetValue(key, out System.Reflection.PropertyInfo info))
                {
                    info = row.GetType().GetProperty(property);
                    PropertyCache[key] = info;
                }
                object value = info?.GetValue(row);
                string text = value switch
                {
                    null => "",
                    DateTime date => date.ToString("yyyy/M/d"),
                    _ => value.ToString()
                };
                // 空白（空格/制表符等）也视为空值，与 null/空串一起归入「（空白）」筛选项
                return string.IsNullOrWhiteSpace(text) ? "" : text;
            }
            catch
            {
                return "";
            }
        }

        /// <summary>
        /// 取值排序：两边都能当数字按数值、都能当日期按日期，否则按当前区域字符串比较
        /// </summary>
        private static int CompareValues(string a, string b)
        {
            if (double.TryParse(a, out double na) && double.TryParse(b, out double nb))
            {
                return na.CompareTo(nb);
            }
            if (DateTime.TryParse(a, out DateTime da) && DateTime.TryParse(b, out DateTime db))
            {
                return da.CompareTo(db);
            }
            return string.Compare(a, b, StringComparison.CurrentCulture);
        }

        public PlansViewModel(DatabaseService db, PlanExcelService excelService, IPathService pathService,
            IPermissionService permission, ReviewService reviewService, AdminService adminService, AppSettingsService appSettings,
            ReportScanService reportScan, HighCostTaskCoordinator coordinator)
        {
            _db = db;
            _excelService = excelService;
            _pathService = pathService;
            _permission = permission;
            _reviewService = reviewService;
            _adminService = adminService;
            _appSettings = appSettings;
            _reportScan = reportScan;
            _coordinator = coordinator;
            _ortRegistrar = App.ServiceProvider.GetRequiredService<OrtRegistrationService>();

            PlansView = CollectionViewSource.GetDefaultView(Plans);
            PlansView.Filter = PlanFilter;
            RequisitionsView = CollectionViewSource.GetDefaultView(Requisitions);
            RequisitionsView.Filter = RequisitionFilter;
            // 计划表默认排序：按 RT/工作编号的数字部分（年月+序号）降序，忽略开头的 RT/QRT 等字母；
            // 两张表都使用 MultiPropertyComparer，支持多列叠加排序（见 SetPlanSort/SetRequisitionSort）
            ApplySortKeys(PlansView, BuildPlanSortKeys(_planSortKeys));
            ApplySortKeys(RequisitionsView, BuildRequisitionSortKeys(_requisitionSortKeys));

            // 行集合变化（新增行/删除行）也要让列头筛选候选项缓存失效
            Plans.CollectionChanged += (s, e) => _columnValueVersion++;
            Requisitions.CollectionChanged += (s, e) => _columnValueVersion++;

            _searchTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(250) };
            _searchTimer.Tick += (s, e) =>
            {
                _searchTimer.Stop();
                // 同一个搜索框：领退表与计划表一起刷新
                SafeRefresh(PlansView);
                SafeRefresh(RequisitionsView);
                UpdateStatusCounts();
            };

            // 报告扫描进度订阅：服务层事件已切回 UI 线程，这里直接刷属性
            _reportScan.Changed += OnReportScanChanged;
            _reportScan.ScanCompleted += OnReportScanCompletedInternal;

            Refresh();
        }

        /// <summary>
        /// 解除对单例 ReportScanService 事件的订阅（窗口关闭时调用）。
        /// PlansViewModel 是 Transient，ReportScanService 是 Singleton；不退订会造成
        /// 旧 ViewModel 被单例事件长期引用（泄露），且扫描回调会在多个旧实例上重复触发。
        /// </summary>
        public void DetachScanEvents()
        {
            _reportScan.Changed -= OnReportScanChanged;
            _reportScan.ScanCompleted -= OnReportScanCompletedInternal;
        }

        /* ###############################  排序（菜单驱动）  ################################ */

        /// <summary>计划表当前的用户排序键（空 = 默认顺序：RT/QRT 数字降序）。</summary>
        private readonly List<SortKeySpec> _planSortKeys = new();

        /// <summary>领退表当前的用户排序键（空 = 默认顺序：Id 降序）。</summary>
        private readonly List<SortKeySpec> _requisitionSortKeys = new();

        public IReadOnlyList<SortKeySpec> PlanSortKeys => _planSortKeys;

        public IReadOnlyList<SortKeySpec> RequisitionSortKeys => _requisitionSortKeys;

        private static List<SortKeySpec> BuildPlanSortKeys(IEnumerable<SortKeySpec> keys)
        {
            List<SortKeySpec> list = keys?.Where(k => k != null && !string.IsNullOrWhiteSpace(k.Property)).ToList()
                                     ?? new List<SortKeySpec>();
            if (list.Count == 0)
            {
                list.Add(new SortKeySpec(nameof(Plan.JobNo), ListSortDirection.Descending));
            }
            return list;
        }

        private static List<SortKeySpec> BuildRequisitionSortKeys(IEnumerable<SortKeySpec> keys)
        {
            List<SortKeySpec> list = keys?.Where(k => k != null && !string.IsNullOrWhiteSpace(k.Property)).ToList()
                                     ?? new List<SortKeySpec>();
            if (list.Count == 0)
            {
                list.Add(new SortKeySpec(nameof(Requisition.Id), ListSortDirection.Descending));
            }
            return list;
        }

        /// <summary>把排序键应用为 ListCollectionView.CustomSort（支持多列依次比较）。</summary>
        private void ApplySortKeys(ICollectionView view, List<SortKeySpec> keys)
        {
            if (view is ListCollectionView listView)
            {
                listView.SortDescriptions.Clear();
                listView.CustomSort = new MultiPropertyComparer(keys, ReferenceEquals(listView, PlansView));
            }
            else
            {
                view.SortDescriptions.Clear();
                foreach (SortKeySpec key in keys)
                {
                    view.SortDescriptions.Add(new SortDescription(key.Property, key.Direction));
                }
            }
            SafeRefresh(view);
        }

        /// <summary>
        /// 设置计划表排序键（按列表顺序逐列比较，多列并存；空列表 = 恢复默认 RT/QRT 数字降序）。
        /// 每次传入快照，之后调用方再改自己的列表不会影响已生效的比较器。
        /// </summary>
        public void SetPlanSort(IEnumerable<SortKeySpec> keys)
        {
            _planSortKeys.Clear();
            if (keys != null)
            {
                _planSortKeys.AddRange(keys.Where(k => k != null && !string.IsNullOrWhiteSpace(k.Property)));
            }
            ApplySortKeys(PlansView, BuildPlanSortKeys(_planSortKeys));
        }

        /// <summary>设置领退表排序键（空列表 = 恢复默认 Id 降序）。</summary>
        public void SetRequisitionSort(IEnumerable<SortKeySpec> keys)
        {
            _requisitionSortKeys.Clear();
            if (keys != null)
            {
                _requisitionSortKeys.AddRange(keys.Where(k => k != null && !string.IsNullOrWhiteSpace(k.Property)));
            }
            ApplySortKeys(RequisitionsView, BuildRequisitionSortKeys(_requisitionSortKeys));
        }

        /// <summary>
        /// 单列排序兼容入口：propertyName 为空 = 恢复默认顺序，否则只按这一列排序。
        /// </summary>
        public void SortPlans(string propertyName, ListSortDirection direction)
        {
            SetPlanSort(string.IsNullOrWhiteSpace(propertyName)
                ? null
                : new[] { new SortKeySpec(propertyName, direction) });
        }

        /// <summary>领退表单列排序兼容入口（说明同 <see cref="SortPlans"/>）。</summary>
        public void SortRequisitions(string propertyName, ListSortDirection direction)
        {
            SetRequisitionSort(string.IsNullOrWhiteSpace(propertyName)
                ? null
                : new[] { new SortKeySpec(propertyName, direction) });
        }

        /* ###############################  命令  ################################ */

        private RelayCommand _refreshCommand;
        public ICommand RefreshCommand => _refreshCommand ??= new RelayCommand(RefreshAndRescan);

        /// <summary>
        /// 刷新：重新加载数据（不再连带扫描报告文件夹——扫描已改为独立的高耗时任务，
        /// 由用户手动触发或闲置自动触发）
        /// </summary>
        private void RefreshAndRescan()
        {
            Refresh();
        }

        private RelayCommand _exportRequisitionCommand;
        public ICommand ExportRequisitionCommand => _exportRequisitionCommand ??= new RelayCommand(ExportRequisition);

        private RelayCommand _exportScheduleCommand;
        public ICommand ExportScheduleCommand => _exportScheduleCommand ??= new RelayCommand(ExportSchedule);

        private RelayCommand _clearAllCommand;
        /// <summary>
        /// 清空全部数据（已迁移至管理模块，仅管理员可操作）
        /// </summary>
        public ICommand ClearAllCommand => _clearAllCommand ??= new RelayCommand(ClearAll, () => false);

        private RelayCommand _saveChangesCommand;
        public ICommand SaveChangesCommand => _saveChangesCommand ??= new RelayCommand(SaveChanges, () => CanGridEdit && HasPendingChanges);

        private RelayCommand _discardChangesCommand;
        public ICommand DiscardChangesCommand => _discardChangesCommand ??= new RelayCommand(DiscardChanges, () => CanGridEdit && HasPendingChanges);

        private RelayCommand _addRequisitionCommand;
        /// <summary>
        /// 领退表新增（对话框，含计划表同步必填信息）
        /// </summary>
        public ICommand AddRequisitionCommand => _addRequisitionCommand ??= new RelayCommand(() => AddRequisition(), () => CanEdit);

        private RelayCommand _addPlanCommand;
        /// <summary>
        /// 计划表直接新增（QRT 前缀，非领用计划）
        /// </summary>
        public ICommand AddPlanCommand => _addPlanCommand ??= new RelayCommand(AddPlan, () => CanEdit);

        private RelayCommand _editRequisitionCommand;
        /// <summary>
        /// 领退表编辑
        /// </summary>
        public ICommand EditRequisitionCommand => _editRequisitionCommand ??= new RelayCommand(EditRequisition, () => CanEdit && SelectedRequisition != null);

        private RelayCommand _editPlanCommand;
        /// <summary>
        /// 计划表编辑
        /// </summary>
        public ICommand EditPlanCommand => _editPlanCommand ??= new RelayCommand(EditPlan, () => CanEdit && SelectedPlan != null);

        private CommunityToolkit.Mvvm.Input.RelayCommand<object> _deleteRequisitionCommand;
        /// <summary>
        /// 标记删除领退表行（参数为 Requisition）
        /// </summary>
        public ICommand DeleteRequisitionCommand => _deleteRequisitionCommand ??= new CommunityToolkit.Mvvm.Input.RelayCommand<object>(DeleteRequisition, p => CanGridEdit && p is Requisition);

        private CommunityToolkit.Mvvm.Input.RelayCommand<object> _deletePlanCommand;
        /// <summary>
        /// 标记删除计划表行（参数为 Plan）
        /// </summary>
        public ICommand DeletePlanCommand => _deletePlanCommand ??= new CommunityToolkit.Mvvm.Input.RelayCommand<object>(DeletePlan, p => CanGridEdit && p is Plan);

        private CommunityToolkit.Mvvm.Input.RelayCommand<object> _openSnFileCommand;
        /// <summary>
        /// 打开指定记录的SN文件（参数为 Requisition）
        /// </summary>
        public CommunityToolkit.Mvvm.Input.RelayCommand<object> OpenSnFileCommand
            => _openSnFileCommand ??= new CommunityToolkit.Mvvm.Input.RelayCommand<object>(OpenSnFile);

        /* ###############################  功能函数  ################################ */

        /// <summary>
        /// 从数据库重新加载两张表，并刷新筛选候选项（丢弃未提交修改）
        /// </summary>
        public void Refresh()
        {
            try
            {
                List<Plan> plans = _db.FreeSql.Select<Plan>().OrderByDescending(p => p.Id).ToList();
                Plans.Clear();
                _planOriginals.Clear();
                _planDirty.Clear();
                _pendingPlanAdded.Clear();
                _pendingPlanDeleted.Clear();
                foreach (Plan plan in plans)
                {
                    AttachPlanRow(plan);
                    Plans.Add(plan);
                }

                List<Requisition> reqs = _db.FreeSql.Select<Requisition>().OrderByDescending(r => r.Id).ToList();
                Requisitions.Clear();
                _reqOriginals.Clear();
                _reqDirty.Clear();
                _pendingReqAdded.Clear();
                _pendingReqDeleted.Clear();
                foreach (Requisition req in reqs)
                {
                    AttachReqRow(req);
                    Requisitions.Add(req);
                    _reqOriginals[req.Id] = CloneRow(req);
                }

                LoadCatalogs();
                // 打开窗口仅从数据库加载报告夹扫描结果（不重新遍历文件系统，提速）；
                // 扫描改为独立的高耗时任务，由用户手动触发或闲置自动触发（见 ReportScanScheduler），
                // 不再在打开领退与计划窗口时同步执行
                LoadReportLinksFromDb();
                UpdatePlanReportFlags();
                // 计划表快照在报告标记（HasReportLink 已 JsonIgnore，不参与对比）加载后捕获
                foreach (Plan plan in Plans)
                {
                    _planOriginals[plan.Id] = CloneRow(plan);
                }
                SafeRefresh(PlansView);
                SafeRefresh(RequisitionsView);
                UpdateStatusCounts();
                OnPropertyChanged(nameof(HasPendingChanges));
                OnPropertyChanged(nameof(PendingText));
                StatusMessage = string.Format(LanguageService.Get("Plans_StatusCount"), Requisitions.Count, Plans.Count);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "加载计划数据失败");
                StatusMessage = string.Format(LanguageService.Get("Plans_LoadFailed"), ex.Message);
            }
        }

        /// <summary>
        /// 加载编辑字典（测试项目/产品别/客户别/阶段）
        /// </summary>
        private void LoadCatalogs()
        {
            CatalogTestItems = _adminService.GetTestItems().Select(t => t.Name).ToList();
            CatalogProducts = _adminService.GetProducts();
            CatalogCustomers = _adminService.GetCustomers().Select(c => c.Name).ToList();
            CatalogStages = _adminService.GetStages().Select(s => s.Name).ToList();
            OnPropertyChanged(nameof(CatalogTestItems));
            OnPropertyChanged(nameof(CatalogProducts));
            OnPropertyChanged(nameof(CatalogCustomers));
            OnPropertyChanged(nameof(CatalogStages));
        }

        /* ###############################  报告扫描（按工作编号对应）  ################################ */

        /// <summary>
        /// 查找指定工作编号对应的报告夹信息（未找到返回 null）
        /// </summary>
        public ReportLink FindReportLink(string jobNo)
            => string.IsNullOrWhiteSpace(jobNo) || !_reportLinks.TryGetValue(jobNo, out ReportLink link) ? null : link;

        /// <summary>
        /// 计划表右键「指定目录作为报告文件夹」：校验所选目录确实属于这条计划记录后，
        /// 写入 report_links（标记为手动指定，之后自动扫描不会覆盖它）并立即刷新界面上的报告标记。
        /// 校验不通过返回 null 并给出原因。
        /// </summary>
        public ReportLink SetManualReportLink(Plan plan, string selectedDir, out string error)
        {
            error = null;
            ReportLink resolved = ReportFolderBinding.Resolve(selectedDir, plan, out error);
            if (resolved == null)
            {
                return null;
            }
            try
            {
                ReportLink existing = _db.FreeSql.Select<ReportLink>()
                    .Where(l => l.JobNo == resolved.JobNo).First();
                if (existing == null)
                {
                    _db.FreeSql.Insert(resolved).ExecuteAffrows();
                }
                else
                {
                    resolved.Id = existing.Id;
                    _db.FreeSql.Update<ReportLink>().SetSource(resolved)
                        .Where(l => l.Id == existing.Id).ExecuteAffrows();
                }
                _reportLinks[resolved.JobNo] = resolved;
                UpdatePlanReportFlags();
                _logger.Info($"手动指定报告文件夹：{resolved.JobNo} → {resolved.ReportDir}（概览：{resolved.OverviewFile}）");
                return resolved;
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, $"保存手动指定的报告文件夹失败：{resolved.JobNo}");
                error = "保存报告文件夹失败：" + ex.Message;
                return null;
            }
        }

        /// <summary>
        /// 从数据库加载已保存的报告夹扫描结果（打开窗口时调用，不遍历文件系统）
        /// </summary>
        private void LoadReportLinksFromDb()
        {
            _reportLinks.Clear();
            try
            {
                foreach (ReportLink link in _db.FreeSql.Select<ReportLink>().ToList())
                {
                    _reportLinks[link.JobNo] = link;
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"加载报告夹记录失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 查找计划记录对应的领退记录（右键打开一键报告/查看流程时携带）。
        /// 使用统一的新配对规则：人工指定优先，其次工令/回线工令 token 精确评分 + 日期；
        /// 有歧义时不猜（返回 null，由「领退配对…」人工指定）。
        /// </summary>
        public Requisition FindRequisitionForPlan(Plan plan)
        {
            if (plan == null)
            {
                return null;
            }
            // 优先使用当前界面内存数据（含暂存新增/编辑），避免右键打开报告时读不到未提交的领退记录
            List<Requisition> reqs = Requisitions.ToList();
            OrtPlanPairingResult result = OrtPlanPairing.Resolve(plan, Plans.ToList(), reqs);
            return result.IsResolved ? result.Requisition : null;
        }

        /// <summary>
        /// 查找领退记录对应的计划记录（查看流程/转到计划表用）。一条领退可对应多条计划：
        /// 优先人工指定的计划，否则取按新配对规则解析到这条领退的计划之一（按开始日期倒序）。
        /// </summary>
        public Plan FindPlanForRequisition(Requisition req)
        {
            if (req == null)
            {
                return null;
            }
            List<Plan> plans = Plans.ToList();
            List<Requisition> reqs = Requisitions.ToList();
            List<Plan> resolved = OrtPlanPairing.ResolvedPlansForRequisition(req, plans, reqs);
            return resolved.FirstOrDefault(p => p.ManualRequisitionId == req.Id)
                   ?? resolved.OrderByDescending(p => p.StartDate ?? DateTime.MinValue).FirstOrDefault();
        }

        /// <summary>
        /// 取指定领退记录最新的一条报废审核请求（查看流程的「报废前审核」步骤用）；没有则返回 null
        /// </summary>
        public ReviewRequest FindLatestScrapRequest(long requisitionId)
        {
            if (requisitionId <= 0)
            {
                return null;
            }
            try
            {
                return _db.FreeSql.Select<ReviewRequest>()
                    .Where(r => r.Type == "领退表单" && r.Action == "报废" && r.TargetId == requisitionId)
                    .OrderByDescending(r => r.Id)
                    .First();
            }
            catch (Exception ex)
            {
                _logger.Warn($"查询报废审核请求失败: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 报告文件夹扫描完成（参数为匹配到的报告夹数量）。界面据此提示用户建立计划索引。
        /// </summary>
        public event Action<int> ReportScanCompleted;

        /// <summary>本次扫描的完成回调（手动更新报告文件夹时用来提示结果）</summary>
        private Action<int> _scanCallback;

        /* ###############################  报告扫描进度（状态栏绑定）  ################################ */

        private bool _scanProgressVisible;
        /// <summary>状态栏扫描进度区是否可见（正在扫描或被中断时可见）</summary>
        public bool ScanProgressVisible { get => _scanProgressVisible; set => SetProperty(ref _scanProgressVisible, value); }

        private string _scanProgressText;
        /// <summary>状态栏扫描进度文本（如「正在扫描报告文件夹 12/80：FSF050-9TAG …」）</summary>
        public string ScanProgressText { get => _scanProgressText; set => SetProperty(ref _scanProgressText, value); }

        private int _scanTotal;
        public int ScanTotal { get => _scanTotal; set => SetProperty(ref _scanTotal, value); }

        private int _scanProcessed;
        public int ScanProcessed { get => _scanProcessed; set => SetProperty(ref _scanProcessed, value); }

        private RelayCommand _stopScanCommand;
        /// <summary>停止扫描（发取消信号，当前报告夹读完再停）</summary>
        public ICommand StopScanCommand => _stopScanCommand ??= new RelayCommand(
            () => _coordinator.RequestInterruptCurrent(),
            () => _reportScan.IsRunning);

        /// <summary>
        /// 手动触发报告扫描（走协调器，与计划索引/一键报告互斥）。
        /// </summary>
        /// <param name="completed">扫描完成后的回调（参数为匹配到的报告夹数量）</param>
        public void RequestReportScan(Action<int> completed = null)
        {
            _scanCallback = completed;
            _ = _coordinator.RequestStartAsync(LanguageService.Get("ReportScan_TaskName"),
                cts => _reportScan.RunAsync(cts.Token));
        }

        /// <summary>
        /// 扫描进度变化（服务层已切回 UI 线程）：刷新状态栏绑定属性
        /// </summary>
        private void OnReportScanChanged()
        {
            ScanProgressVisible = _reportScan.IsRunning || _reportScan.WasInterrupted;
            ScanTotal = Math.Max(_reportScan.Total, 1);
            ScanProcessed = Math.Min(_reportScan.Processed, ScanTotal);
            ScanProgressText = _reportScan.IsRunning
                ? string.Format(LanguageService.Get("ReportScan_ProgressFormat"),
                    _reportScan.Processed, _reportScan.Total, _reportScan.CurrentFolder ?? "")
                : (_reportScan.WasInterrupted
                    ? LanguageService.Get("ReportScan_Interrupted")
                    : "");
            _stopScanCommand?.RaiseCanExecuteChanged();
            // 被中断后稍作停留再隐藏，让用户看到「已中断」反馈
            if (!_reportScan.IsRunning && _reportScan.WasInterrupted)
            {
                DispatcherTimer hideTimer = new() { Interval = TimeSpan.FromSeconds(3) };
                hideTimer.Tick += (s, e) =>
                {
                    hideTimer.Stop();
                    if (!_reportScan.IsRunning)
                    {
                        ScanProgressVisible = false;
                    }
                };
                hideTimer.Start();
            }
        }

        /// <summary>
        /// 扫描完成（服务层已切回 UI 线程）：重载 report_links 缓存与计划表报告标记，
        /// 并重新拉取 plans（ReportStatus 可能被扫描改写）
        /// </summary>
        private void OnReportScanCompletedInternal(int matchedCount)
        {
            try
            {
                LoadReportLinksFromDb();
                // ReportStatus 被扫描写回了数据库，重新拉取 plans 以刷新表格显示
                List<Plan> plans = _db.FreeSql.Select<Plan>().OrderByDescending(p => p.Id).ToList();
                Plans.Clear();
                foreach (Plan plan in plans)
                {
                    AttachPlanRow(plan);
                    Plans.Add(plan);
                }
                UpdatePlanReportFlags();
                // 计划表快照同步更新（扫描写回的 ReportStatus 不算用户未提交修改）
                _planOriginals.Clear();
                _planDirty.Clear();
                foreach (Plan plan in Plans)
                {
                    _planOriginals[plan.Id] = CloneRow(plan);
                }
                SafeRefresh(PlansView);
                UpdateStatusCounts();
                OnPropertyChanged(nameof(HasPendingChanges));
                OnPropertyChanged(nameof(PendingText));
            }
            catch (Exception ex)
            {
                _logger.Warn($"扫描完成后刷新计划表失败: {ex.Message}");
            }
            // 转发给界面（提示建立计划索引等）与手动触发的回调
            ReportScanCompleted?.Invoke(matchedCount);
            Action<int> callback = _scanCallback;
            _scanCallback = null;
            callback?.Invoke(matchedCount);
        }

        /// <summary>
        /// 按计划表工作编号是否有对应报告夹刷新显示标记（无对应时界面用近黑色区分）
        /// </summary>
        private void UpdatePlanReportFlags()
        {
            foreach (Plan plan in Plans)
            {
                plan.HasReportLink = !string.IsNullOrWhiteSpace(plan.JobNo) && _reportLinks.ContainsKey(plan.JobNo);
            }
        }

        /// <summary>
        /// 列筛选是否通过（值以表格显示文本比较；Selected 为空表示该列不过滤）
        /// </summary>
        private static bool PassesColumnFilters(IEnumerable<ColumnFilter> filters, object row)
        {
            foreach (ColumnFilter filter in filters)
            {
                if (filter.IsActive && !filter.Selected.Contains(FormatValue(row, filter.Property)))
                {
                    return false;
                }
            }
            return true;
        }

        /// <summary>
        /// 计划表筛选：本表列筛选 + 公共搜索关键字
        /// </summary>
        /// <summary>计划表基础筛选：列筛选 + 公共搜索关键字（不含右上角状况徽章筛选）。</summary>
        private bool MatchesPlanBaseFilters(Plan plan)
        {
            if (plan == null || !PassesColumnFilters(_planFilters.Values, plan))
            {
                return false;
            }
            if (_searchMatcher.IsEmpty)
            {
                return true;
            }
            return _searchMatcher.IsMatch(plan.ModelName) || _searchMatcher.IsMatch(plan.JobNo)
                || _searchMatcher.IsMatch(plan.TestItem) || _searchMatcher.IsMatch(plan.Owner)
                || _searchMatcher.IsMatch(plan.Product) || _searchMatcher.IsMatch(plan.Customer);
        }

        /// <summary>计划表筛选：基础筛选 + 右上角状况徽章筛选。</summary>
        private bool PlanFilter(object obj)
        {
            return obj is Plan plan
                && MatchesPlanBaseFilters(plan)
                && MatchesPlanStatusFilter(plan.Status, _planStatusFilter);
        }

        /// <summary>
        /// 领退表筛选：本表列筛选（与计划表独立）+ 公共搜索关键字
        /// </summary>
        private bool RequisitionFilter(object obj)
        {
            if (obj is not Requisition req || !PassesColumnFilters(_reqFilters.Values, req))
            {
                return false;
            }
            // 临时筛选（批量登记时把待回线/待入库的记录筛出来）
            if (_requisitionQuickFilter != null && !_requisitionQuickFilter(req))
            {
                return false;
            }
            if (_searchMatcher.IsEmpty)
            {
                return true;
            }
            return _searchMatcher.IsMatch(req.ModelName) || _searchMatcher.IsMatch(req.RequisitionNo)
                || _searchMatcher.IsMatch(req.WorkOrder) || _searchMatcher.IsMatch(req.ReturnRtOrder)
                || _searchMatcher.IsMatch(req.SN) || _searchMatcher.IsMatch(req.StockInNo)
                || _searchMatcher.IsMatch(req.ScrapNo);
        }

        /* ###############################  单元格编辑  ################################ */

        /// <summary>
        /// 单元格校验（工作编号格式/状况枚举/字典存在性）；合法返回null
        /// </summary>
        public string ValidateField(string field, string value)
        {
            return field switch
            {
                "JobNo" => PlanValidation.ValidateJobNo(value),
                "Status" => PlanValidation.ValidateStatus(value),
                "TestItem" => PlanValidation.ValidateInCatalog(value, CatalogTestItems, "测试项目"),
                "Product" => PlanValidation.ValidateInCatalog(value, CatalogProducts, "产品别"),
                "Customer" => PlanValidation.ValidateInCatalog(value, CatalogCustomers, "客户别"),
                "Stage" => PlanValidation.ValidateInCatalog(value, CatalogStages, "阶段"),
                _ => null
            };
        }

        /// <summary>
        /// 校验领退表的回线RT工令：格式（RTAH + 4位年月 + 至少2位编号，可以为空）+ 不可与其他记录重复。
        /// <paramref name="self"/> 为正在编辑的那一行（按引用排除；已入库的再按 Id 排除）；合法返回 null。
        /// 重号比对走当前界面内存数据（含暂存新增/编辑），因此同一批粘贴多行相同工令也能被拦下。
        /// </summary>
        public string ValidateReturnRtOrder(string value, Requisition self)
        {
            string error = PlanValidation.ValidateReturnRtOrder(value);
            if (error != null || string.IsNullOrWhiteSpace(value))
            {
                return error;
            }
            string trimmed = value.Trim();
            bool duplicated = Requisitions.Any(r =>
                !ReferenceEquals(r, self)
                && !(self != null && self.Id > 0 && r.Id == self.Id)
                && !string.IsNullOrWhiteSpace(r.ReturnRtOrder)
                && string.Equals(r.ReturnRtOrder.Trim(), trimmed, StringComparison.OrdinalIgnoreCase));
            return duplicated ? string.Format(LanguageService.Get("Msg_ReturnRtExistsFormat"), trimmed) : null;
        }

        /// <summary>
        /// 工作编号是否已被占用：以表格里当前的数据为准——包含尚未提交的新增与修改、已标记删除的不算，
        /// 另外把「打开窗口之后其它电脑新写入、我们内存里还没有」的记录也算上。
        /// 这样「把某条记录的编号改大一位后，再用原来的编号新增」不会被数据库里的旧值挡住。
        /// <paramref name="selfId"/> 为正在编辑的记录 Id（新增传 0）。
        /// </summary>
        public bool IsJobNoTaken(string jobNo, long selfId)
        {
            string value = jobNo?.Trim();
            if (string.IsNullOrEmpty(value))
            {
                return false;
            }
            if (Plans.Any(p => !(selfId > 0 && p.Id == selfId)
                && string.Equals(p.JobNo?.Trim(), value, StringComparison.OrdinalIgnoreCase)))
            {
                return true;
            }
            // 其它客户端在我们加载之后新增的记录：只比对我们内存里没有的 Id
            List<long> knownIds = [.. Plans.Select(p => p.Id)];
            return _db.FreeSql.Select<Plan>().Where(p => p.JobNo == value).ToList(p => p.Id)
                .Any(id => id != selfId && !knownIds.Contains(id));
        }

        /// <summary>
        /// 机种联动：输入机种名称后自动带出产品别/客户别（仅填充空字段）。
        /// 查询规则：产品别 = 机种名开始 2 位代码，客户别 = 机种名第 8 位起的 2 位代码；代码映射缺失时回退机种映射表。
        /// </summary>
        public void AutoFillByModel(Plan plan)
        {
            if (string.IsNullOrWhiteSpace(plan.ModelName))
            {
                return;
            }
            string product = _adminService.FindProductByModel(plan.ModelName);
            string customer = _adminService.FindCustomerByModel(plan.ModelName);
            if (product == null || customer == null)
            {
                ModelMapping mapping = _adminService.FindModelMapping(plan.ModelName);
                product ??= mapping?.Product;
                customer ??= mapping?.Customer;
            }
            if (string.IsNullOrWhiteSpace(plan.Product) && product != null)
            {
                plan.Product = product;
            }
            if (string.IsNullOrWhiteSpace(plan.Customer) && customer != null)
            {
                plan.Customer = customer;
            }
        }

        /// <summary>
        /// 测试项目联动：选择测试项目后自动带出负责人/试验时间，并按开始日期+试验时间计算结束日期
        /// </summary>
        public void AutoFillByTestItem(Plan plan)
        {
            if (string.IsNullOrWhiteSpace(plan.TestItem))
            {
                return;
            }
            TestItemCatalog item = _adminService.GetTestItems().FirstOrDefault(t => t.Name == plan.TestItem);
            if (item == null)
            {
                return;
            }
            if (!string.IsNullOrWhiteSpace(item.Owner))
            {
                plan.Owner = item.Owner;
            }
            if (!string.IsNullOrWhiteSpace(item.Period))
            {
                plan.TestPeriod = item.Period;
            }
            if (plan.StartDate != null && int.TryParse(item.Period, out int hours))
            {
                plan.EndDate = plan.StartDate.Value.AddHours(hours);
            }
        }

        /// <summary>
        /// 标记单元格已修改（用于刷新待提交状态提示）
        /// </summary>
        public void NotifyPendingChanged()
        {
            OnPropertyChanged(nameof(HasPendingChanges));
            OnPropertyChanged(nameof(PendingText));
            ScheduleStatusCounts();
            CommandManager.InvalidateRequerySuggested();
        }

        private bool _statusCountsScheduled;

        /// <summary>
        /// 状况统计延后到下一轮消息循环合并计算：连续编辑多格只算一次，不阻塞输入
        /// </summary>
        private void ScheduleStatusCounts()
        {
            if (_statusCountsScheduled)
            {
                return;
            }
            _statusCountsScheduled = true;
            Dispatcher dispatcher = Application.Current?.Dispatcher ?? Dispatcher.CurrentDispatcher;
            dispatcher.BeginInvoke(new Action(() =>
            {
                _statusCountsScheduled = false;
                try
                {
                    UpdateStatusCounts();
                }
                catch (Exception ex)
                {
                    // 窗口正在关闭/视图已失效时忽略：统计只是界面提示，不能因此抛异常
                    LogManager.GetCurrentClassLogger().Warn($"延后刷新状况统计失败: {ex.Message}");
                }
            }), DispatcherPriority.Background);
        }

        /* ###############################  增删改  ################################ */

        /// <summary>
        /// 领退表新增（对话框，含计划表同步必填信息）。
        /// prefillPlan 非空时用于「计划表新增 → 转为领用」：把计划表那侧已填的内容带进领退表窗口。
        /// </summary>
        private void AddRequisition(Plan prefillPlan = null)
        {
            if (!CanEdit)
            {
                StatusMessage = LanguageService.Get("Plans_NoAddPermission");
                return;
            }
            // 非「转为领用」时默认预选当前计划表里用得最多的测试项目与阶段；
            // 「转为领用」路径由下面的 PrefillFromPlan 直接带入计划的值，不需要默认值覆盖。
            (string testItem, string stage) = prefillPlan == null ? GetMostUsedPlanDefaults() : (null, null);
            Views.WindowRequisitionEdit editWindow = new(_db, _permission, _adminService, _excelService,
                null, testItem, stage, IsJobNoTaken);
            if (prefillPlan != null)
            {
                editWindow.PrefillFromPlan(prefillPlan);
            }
            // 非模态：保存后通过 Saved 事件回调处理暂存/提审，窗口打开期间主界面仍可操作
            editWindow.Saved += (reqResult, planResult, editId) =>
            {
                // 计划表同步信息折叠时 planResult 为空：只登记领退记录，不同步建立计划表记录
                if (NeedsReview)
                {
                    if (planResult != null)
                    {
                        _reviewService.SubmitPlanRequest("新增", planResult, null, _permission.CurrentUser);
                    }
                    _reviewService.SubmitRequisitionRequest("新增", reqResult, null, _permission.CurrentUser);
                    StatusMessage = LanguageService.Get("Plans_AddSubmitted");
                    _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_AddSubmitted"), LanguageService.Get("Cap_SubmitSuccess"));
                }
                else
                {
                    // 暂存到内存（需点“提交保存”才写库）
                    _pendingReqAdded.Add(reqResult);
                    Requisitions.Insert(0, reqResult);
                    if (planResult != null)
                    {
                        _pendingPlanAdded.Add(planResult);
                        Plans.Insert(0, planResult);
                    }
                    NotifyPendingChanged();
                    StatusMessage = planResult == null
                        ? LanguageService.Get("Plans_Msg_AddRequisitionNoPlan")
                        : PendingText;
                    // 通知界面把这条待提交的新记录滚动到可见处并选中（提交前的预览）。
                    // 同步建立的计划表记录不再单独抢焦点：领退记录才是这次录入的主体。
                    RequisitionStaged?.Invoke(reqResult);
                }
            };
            editWindow.Show();
        }

        private void AddPlan()
        {
            if (!CanEdit)
            {
                StatusMessage = LanguageService.Get("Plans_NoAddPermission");
                return;
            }
            // 默认预选当前计划表里用得最多的测试项目与阶段（计划表为空时不预选）
            (string testItem, string stage) = GetMostUsedPlanDefaults();
            Views.WindowPlanDirectEdit editWindow = new(_db, _permission, _adminService, _excelService,
                null, testItem, stage, IsJobNoTaken);
            // 「转为领用」：把计划表窗口里填好的内容带进领退表新增窗口，
            // 保存后由领用流程建立 RT 计划（当前这个 QRT 计划不入库，直接关掉）
            editWindow.ConvertToRequisitionRequested += planDraft => AddRequisition(planDraft);
            editWindow.Saved += (planResult, editId) =>
            {
                if (NeedsReview)
                {
                    _reviewService.SubmitPlanRequest("新增", planResult, null, _permission.CurrentUser);
                    StatusMessage = LanguageService.Get("Plans_AddSubmitted");
                    _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_AddSubmitted"), LanguageService.Get("Cap_SubmitSuccess"));
                }
                else
                {
                    // 暂存到内存（需点“提交保存”才写库）
                    _pendingPlanAdded.Add(planResult);
                    Plans.Insert(0, planResult);
                    NotifyPendingChanged();
                    StatusMessage = PendingText;
                    // 通知界面把这条待提交的新记录滚动到可见处并选中（提交前的预览）
                    PlanStaged?.Invoke(planResult);
                }
            };
            editWindow.Show();
        }

        private void EditRequisition()
        {
            if (!CanEdit || SelectedRequisition == null)
            {
                return;
            }
            Requisition target = SelectedRequisition;
            Views.WindowRequisitionEdit editWindow = new(_db, _permission, _adminService, _excelService, target,
                null, null, IsJobNoTaken);
            editWindow.Saved += (reqResult, planResult, editId) =>
            {
                if (NeedsReview)
                {
                    _reviewService.SubmitRequisitionRequest("编辑", reqResult, target.Id, _permission.CurrentUser);
                    if (planResult != null)
                    {
                        _reviewService.SubmitPlanRequest("编辑", planResult, planResult.Id, _permission.CurrentUser);
                    }
                    StatusMessage = LanguageService.Get("Plans_EditSubmitted");
                    _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_EditSubmitted"), LanguageService.Get("Cap_SubmitSuccess"));
                }
                else
                {
                    // 暂存到内存：把对话框结果复制回集合中的对象（快照对比将识别为修改）
                    CopyRequisitionFields(reqResult, target);
                    if (planResult != null)
                    {
                        // 同步暂存关联计划的修改（按 Id 找到集合内对象）
                        Plan existingPlan = Plans.FirstOrDefault(p => p.Id == planResult.Id);
                        if (existingPlan != null)
                        {
                            CopyPlanFields(planResult, existingPlan);
                        }
                    }
                    NotifyPendingChanged();
                    StatusMessage = PendingText;
                }
            };
            editWindow.Show();
        }

        private void EditPlan()
        {
            if (!CanEdit || SelectedPlan == null)
            {
                return;
            }
            Plan target = SelectedPlan;
            Views.WindowPlanDirectEdit editWindow = new(_db, _permission, _adminService, _excelService, target,
                null, null, IsJobNoTaken);
            editWindow.Saved += (planResult, editId) =>
            {
                if (NeedsReview)
                {
                    _reviewService.SubmitPlanRequest("编辑", planResult, target.Id, _permission.CurrentUser);
                    StatusMessage = LanguageService.Get("Plans_EditSubmitted");
                    _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_EditSubmitted"), LanguageService.Get("Cap_SubmitSuccess"));
                }
                else
                {
                    // 暂存到内存：把对话框结果复制回集合中的对象（快照对比将识别为修改）
                    CopyPlanFields(planResult, target);
                    NotifyPendingChanged();
                    StatusMessage = PendingText;
                }
            };
            editWindow.Show();
        }

        /// <summary>
        /// 复制领退记录字段（保持集合内对象引用，触发属性通知自动刷新单元格）
        /// </summary>
        private static void CopyRequisitionFields(Requisition from, Requisition to)
        {
            to.RequisitionDate = from.RequisitionDate;
            to.RequisitionNo = from.RequisitionNo;
            to.ModelName = from.ModelName;
            to.OutQty = from.OutQty;
            to.Disposition = from.Disposition;
            to.SN = from.SN;
            to.SnFilePath = from.SnFilePath;
            to.Rev = from.Rev;
            to.WorkOrder = from.WorkOrder;
            to.DC = from.DC;
            to.LineNo = from.LineNo;
            to.ReturnRtOrder = from.ReturnRtOrder;
            to.ReturnQty = from.ReturnQty;
            to.ReturnDate = from.ReturnDate;
            to.StockInNo = from.StockInNo;
            to.StockInQty = from.StockInQty;
            to.StockInDate = from.StockInDate;
            to.ScrapNo = from.ScrapNo;
            to.ScrapQty = from.ScrapQty;
            to.ScrapDate = from.ScrapDate;
            to.ScrapSnText = from.ScrapSnText;
            to.ScrapSnFilePath = from.ScrapSnFilePath;
            to.Remark = from.Remark;
            to.UpdatedBy = from.UpdatedBy;
            to.UpdatedAt = from.UpdatedAt;
        }

        /// <summary>
        /// 复制计划记录字段（保持集合内对象引用，触发属性通知自动刷新单元格）
        /// </summary>
        private static void CopyPlanFields(Plan from, Plan to)
        {
            to.JobNo = from.JobNo;
            to.Product = from.Product;
            to.Customer = from.Customer;
            to.ModelName = from.ModelName;
            to.Stage = from.Stage;
            to.TestItem = from.TestItem;
            to.SampleSize = from.SampleSize;
            to.TestPeriod = from.TestPeriod;
            to.Owner = from.Owner;
            to.StartDate = from.StartDate;
            to.EndDate = from.EndDate;
            to.Status = from.Status;
            to.ReportStatus = from.ReportStatus;
            to.Remark = from.Remark;
            to.UpdatedBy = from.UpdatedBy;
            to.UpdatedAt = from.UpdatedAt;
        }

        private void DeleteRequisition(object parameter)
        {
            if (parameter is not Requisition req || !CanGridEdit)
            {
                return;
            }
            string reqNo = req.RequisitionNo ?? "-";
            string reqModel = req.ModelName ?? "-";
            if (MessageBoxEx.Show(
                $"确认删除该领退记录？（暂存，提交后生效）\n領料單据號: {reqNo}  机种: {reqModel}", LanguageService.Get("Cap_DeleteConfirm"), System.Windows.MessageBoxButton.YesNo, System.Windows.MessageBoxImage.Warning)
                != System.Windows.MessageBoxResult.Yes)
            {
                return;
            }
            RemoveRequisitionCore(req);
            NotifyPendingChanged();
            StatusMessage = PendingText;
        }

        /// <summary>
        /// 批量标记删除领退记录（已在批量窗口统一确认，这里不再逐条询问）：
        /// 未入库的新增记录直接从列表移除，已有记录进待删除表，点「提交保存」时生效
        /// </summary>
        public void DeleteRequisitions(IEnumerable<Requisition> items)
        {
            if (!CanGridEdit || items == null)
            {
                return;
            }
            int count = 0;
            foreach (Requisition req in items.Where(r => r != null).ToList())
            {
                RemoveRequisitionCore(req);
                count++;
            }
            if (count == 0)
            {
                return;
            }
            NotifyPendingChanged();
            StatusMessage = PendingText;
        }

        /// <summary>单条领退记录的标记删除（不含确认与状态刷新）</summary>
        private void RemoveRequisitionCore(Requisition req)
        {
            if (req.Id == 0)
            {
                _pendingReqAdded.Remove(req);
                Requisitions.Remove(req);
            }
            else
            {
                _pendingReqDeleted[req.Id] = req;
                _reqDirty.Remove(req.Id);
                Requisitions.Remove(req);
            }
        }

        private void DeletePlan(object parameter)
        {
            if (parameter is not Plan plan || !CanGridEdit)
            {
                return;
            }
            string jobNo = plan.JobNo ?? "-";
            string planModel = plan.ModelName ?? "-";
            if (MessageBoxEx.Show(
                $"确认删除该计划记录？（暂存，提交后生效）\n工作編號: {jobNo}  机种: {planModel}", LanguageService.Get("Cap_DeleteConfirm"), System.Windows.MessageBoxButton.YesNo, System.Windows.MessageBoxImage.Warning)
                != System.Windows.MessageBoxResult.Yes)
            {
                return;
            }
            RemovePlanCore(plan);
            NotifyPendingChanged();
            StatusMessage = PendingText;
        }

        /// <summary>
        /// 批量标记删除计划记录（已在批量窗口统一确认，这里不再逐条询问）：
        /// 未入库的新增记录直接从列表移除，已有记录进待删除表，点「提交保存」时生效
        /// </summary>
        public void DeletePlans(IEnumerable<Plan> items)
        {
            if (!CanGridEdit || items == null)
            {
                return;
            }
            int count = 0;
            foreach (Plan plan in items.Where(p => p != null).ToList())
            {
                RemovePlanCore(plan);
                count++;
            }
            if (count == 0)
            {
                return;
            }
            NotifyPendingChanged();
            StatusMessage = PendingText;
        }

        /// <summary>单条计划记录的标记删除（不含确认与状态刷新）</summary>
        private void RemovePlanCore(Plan plan)
        {
            if (plan.Id == 0)
            {
                _pendingPlanAdded.Remove(plan);
                Plans.Remove(plan);
            }
            else
            {
                _pendingPlanDeleted[plan.Id] = plan;
                _planDirty.Remove(plan.Id);
                Plans.Remove(plan);
            }
        }

        private void OpenSnFile(object parameter)
        {
            if (parameter is not Requisition req || string.IsNullOrWhiteSpace(req.SnFilePath))
            {
                return;
            }
            string path = _db.ResolveAttachmentPath(req.SnFilePath);
            if (!File.Exists(path))
            {
                StatusMessage = string.Format(LanguageService.Get("Plans_SNFileNotExist"), path);
                _ = MessageBoxEx.Show(string.Format(LanguageService.Get("Plans_SNFileNotExistMsg"), path), LanguageService.Get("Cap_Info"));
                return;
            }
            try
            {
                System.Diagnostics.Process.Start(path);
                _logger.Info($"打开SN文件: {path}");
            }
            catch (Exception ex)
            {
                _logger.Error(ex, $"打开SN文件失败: {path}");
                StatusMessage = $"打开失败: {ex.Message}";
            }
        }

        /* ###############################  提交与丢弃  ################################ */

        /// <summary>
        /// 以快照对比检测计划表已修改的存量行数
        /// </summary>
        private int DetectPlanModifiedCount()
        {
            if (_planDirty.Count == 0)
            {
                return 0;
            }
            int count = 0;
            foreach (Plan plan in Plans.Where(p => p.Id > 0))
            {
                if (_planDirty.Contains(plan.Id)
                    && _planOriginals.TryGetValue(plan.Id, out Plan before)
                    && !SameValues(plan, before, PlanTracked))
                {
                    count++;
                }
            }
            return count;
        }

        /// <summary>
        /// 以快照对比检测领退表已修改的存量行数
        /// </summary>
        private int DetectReqModifiedCount()
        {
            if (_reqDirty.Count == 0)
            {
                return 0;
            }
            int count = 0;
            foreach (Requisition req in Requisitions.Where(r => r.Id > 0))
            {
                if (_reqDirty.Contains(req.Id)
                    && _reqOriginals.TryGetValue(req.Id, out Requisition before)
                    && !SameValues(req, before, ReqTracked))
                {
                    count++;
                }
            }
            return count;
        }

        /// <summary>
        /// 丢弃所有暂存修改，还原为数据库状态
        /// </summary>
        private void DiscardChanges()
        {
            if (MessageBoxEx.Show(LocalizationHelper.Get("Msg_ConfirmDiscard"), LanguageService.Get("Cap_DiscardConfirm"), System.Windows.MessageBoxButton.YesNo, System.Windows.MessageBoxImage.Question)
                != System.Windows.MessageBoxResult.Yes)
            {
                return;
            }
            Refresh();
            StatusMessage = "已丢弃未提交的修改";
        }

        /// <summary>
        /// 提交保存：将暂存的新增/修改/删除写入数据库，并为每条变更写入变更日志
        /// </summary>
        private void SaveChanges()
        {
            if (!CanGridEdit || !HasPendingChanges)
            {
                return;
            }
            try
            {
                string op = _permission.CurrentUser;
                int added = 0, modified = 0, deleted = 0;

                // 勾了「同时登记 SAP和BAP 测试记录」的记录：先记下快照，等写库成功后再去 SAP和BAP 登记
                List<Plan> ortPendingPlans = _pendingPlanAdded
                    .Where(p => p != null && p.RegisterOrtOnSave).ToList();
                List<Requisition> ortPendingReqs = _pendingReqAdded
                    .Where(r => r != null && r.RegisterOrtOnSave).ToList();

                // 先做整体校验，避免写到一半失败（数据库上工作编号是唯一索引）：
                // 1) 必填；2) 本次新增或改过编号的记录之间/与表格里的记录不能重号
                if (FindMissingRequired() is string missing)
                {
                    StatusMessage = missing;
                    _ = MessageBoxEx.Show(missing, LanguageService.Get("Cap_Info"));
                    return;
                }
                if (FindJobNoConflict() is string conflict)
                {
                    StatusMessage = string.Format(LanguageService.Get("Msg_JobNoExistsFormat"), conflict);
                    _ = MessageBoxEx.Show(StatusMessage, LanguageService.Get("Cap_Info"));
                    return;
                }

                // 写入顺序：先删、再改、最后新增——先删掉的不再占用工作编号，
                // 改编号腾出来的编号也能被本次新增用上（否则会撞唯一索引）
                foreach (KeyValuePair<long, Plan> kv in _pendingPlanDeleted)
                {
                    _db.FreeSql.Delete<Plan>().Where(p => p.Id == kv.Key).ExecuteAffrows();
                    WritePlanLog("删除", kv.Key, $"删除计划 {kv.Value.JobNo} ({kv.Value.ModelName})", kv.Value, null, op);
                    deleted++;
                }
                foreach (Plan plan in Plans.Where(p => p.Id > 0))
                {
                    if (!_planDirty.Contains(plan.Id)) continue;
                    if (!_planOriginals.TryGetValue(plan.Id, out Plan before)) continue;
                    if (SameValues(plan, before, PlanTracked)) continue;
                    plan.UpdatedBy = op;
                    plan.UpdatedAt = DateTime.Now;
                    _db.FreeSql.Update<Plan>().SetSource(plan).Where(p => p.Id == plan.Id).ExecuteAffrows();
                    WritePlanLog("编辑", plan.Id, $"编辑计划 {plan.JobNo} ({plan.ModelName})", before, plan, op);
                    modified++;
                }
                foreach (Plan plan in _pendingPlanAdded)
                {
                    if (plan == null)
                    {
                        continue;
                    }
                    plan.Id = _db.FreeSql.Insert(plan).ExecuteIdentity();
                    WritePlanLog("新增", plan.Id, $"新增计划 {plan.JobNo} ({plan.ModelName})", null, plan, op);
                    added++;
                }

                foreach (KeyValuePair<long, Requisition> kv in _pendingReqDeleted)
                {
                    _db.FreeSql.Delete<Requisition>().Where(r => r.Id == kv.Key).ExecuteAffrows();
                    WriteReqLog("删除", kv.Key, $"删除领退 {kv.Value.RequisitionNo} ({kv.Value.ModelName})", kv.Value, null, op);
                    deleted++;
                }
                foreach (Requisition req in Requisitions.Where(r => r.Id > 0))
                {
                    if (!_reqDirty.Contains(req.Id)) continue;
                    if (!_reqOriginals.TryGetValue(req.Id, out Requisition before)) continue;
                    if (SameValues(req, before, ReqTracked)) continue;
                    req.UpdatedBy = op;
                    req.UpdatedAt = DateTime.Now;
                    _db.FreeSql.Update<Requisition>().SetSource(req).Where(r => r.Id == req.Id).ExecuteAffrows();
                    WriteReqLog("编辑", req.Id, $"编辑领退 {req.RequisitionNo} ({req.ModelName})", before, req, op);
                    modified++;
                }
                foreach (Requisition req in _pendingReqAdded)
                {
                    if (req == null)
                    {
                        continue;
                    }
                    req.Id = _db.FreeSql.Insert(req).ExecuteIdentity();
                    WriteReqLog("新增", req.Id, $"新增领退 {req.RequisitionNo} ({req.ModelName})", null, req, op);
                    added++;
                }

                _logger.Info($"提交保存: 新增{added} 修改{modified} 删除{deleted} 操作人={op}");
                Refresh();
                StatusMessage = $"保存成功: 新增{added} 修改{modified} 删除{deleted}";

                // 「同时登记 SAP和BAP 测试记录」：写库成功之后再登记（失败不影响已保存的主记录，单独提示）
                StartOrtRegistration(ortPendingReqs, ortPendingPlans);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "提交保存失败");
                StatusMessage = $"保存失败: {ex.Message}";
                _ = MessageBoxEx.Show($"保存失败:\n{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        /* ###############################  SAP和BAP 测试记录登记（SIM621）  ################################ */

        /// <summary>
        /// 把这一批「勾了同时登记」的领用/计划配对，然后在后台逐条去 SAP和BAP 登记（SIM621）。
        /// 界面先回「已保存」，登记结果再用状态栏 + 汇总提示告知；失败不影响主记录。
        /// </summary>
        private async void StartOrtRegistration(List<Requisition> requisitions, List<Plan> plans)
        {
            List<(Requisition requisition, Plan plan)> items = PairOrtItems(requisitions, plans);
            if (items.Count == 0)
            {
                return;
            }

            try
            {
                if (!_ortRegistrar.EnsureLogin(Application.Current?.MainWindow))
                {
                    StatusMessage = LanguageService.Get("Ort_Msg_LoginSkipped");
                    _logger.Info("跳过了 SAP和BAP 测试记录登记：未登录 SAP和BAP 数据库");
                    return;
                }

                SapSettings settings = SapService.ReadSettings();
                List<string> failures = new List<string>();
                int ok = 0;
                List<(Requisition requisition, Plan plan, string palletNo)> linked =
                    new List<(Requisition, Plan, string)>();

                await Task.Run(() =>
                {
                    foreach ((Requisition requisition, Plan plan) in items)
                    {
                        OrtRecordRequest request = _ortRegistrar.BuildRequest(requisition, plan, settings,
                            out string error);
                        if (request == null)
                        {
                            failures.Add(error);
                            continue;
                        }
                        (bool success, string message) = _ortRegistrar.Register(request);
                        if (success)
                        {
                            ok++;
                            linked.Add((requisition, plan, request.PalletNo));
                        }
                        else
                        {
                            failures.Add($"{(string.IsNullOrWhiteSpace(request.BarCode) ? plan?.JobNo : request.BarCode)}：{message}");
                        }
                    }
                });

                foreach ((Requisition requisition, Plan plan, string palletNo) in linked)
                {
                    SaveOrtLink(requisition, plan, palletNo);
                }
                Refresh();

                StatusMessage = string.Format(LanguageService.Get("Ort_Msg_RegisterSummary"), ok, failures.Count);
                if (failures.Count > 0)
                {
                    _logger.Warn($"SAP和BAP 测试记录登记失败 {failures.Count} 条：{string.Join("；", failures)}");
                    _ = MessageBoxEx.Show(
                        string.Format(LanguageService.Get("Ort_Msg_RegisterFailedFormat"),
                            string.Join("\n", failures.Take(8))),
                        LanguageService.Get("Cap_Info"));
                }
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "SAP和BAP 测试记录登记异常（主记录已保存）");
                StatusMessage = LanguageService.Get("Ort_Msg_RegisterError");
                _ = MessageBoxEx.Show(string.Format(LanguageService.Get("Ort_Msg_RegisterFailedFormat"), ex.Message),
                    LanguageService.Get("Cap_Info"));
            }
        }

        /// <summary>
        /// 领用 ↔ 计划配对：优先按机种名配（领用登记窗口里两者是一起提交的），
        /// 配不上的领用就单独按领用字段登记（测试项目留空时会被拦住并提示）。
        /// </summary>
        private static List<(Requisition requisition, Plan plan)> PairOrtItems(
            List<Requisition> requisitions, List<Plan> plans)
        {
            var items = new List<(Requisition, Plan)>();
            var used = new HashSet<Requisition>();
            foreach (Plan plan in plans ?? new List<Plan>())
            {
                Requisition match = (requisitions ?? new List<Requisition>()).FirstOrDefault(r => !used.Contains(r)
                    && string.Equals((r.ModelName ?? "").Trim(), (plan.ModelName ?? "").Trim(),
                        StringComparison.OrdinalIgnoreCase));
                if (match != null)
                {
                    _ = used.Add(match);
                }
                items.Add((match, plan));
            }
            foreach (Requisition requisition in requisitions ?? new List<Requisition>())
            {
                if (!used.Contains(requisition))
                {
                    items.Add((requisition, null));
                }
            }
            return items;
        }

        /// <summary>登记成功后把 ORT_NO（栈板号）与登记时间写回领用/计划行</summary>
        private void SaveOrtLink(Requisition requisition, Plan plan, string palletNo)
        {
            DateTime now = DateTime.Now;
            if (plan != null && plan.Id > 0)
            {
                plan.OrtNo = palletNo;
                plan.OrtRegisteredAt = now;
                plan.RegisterOrtOnSave = false;
                _db.FreeSql.Update<Plan>().SetSource(plan).Where(p => p.Id == plan.Id).ExecuteAffrows();
            }
            if (requisition != null && requisition.Id > 0)
            {
                requisition.OrtNo = palletNo;
                requisition.OrtRegisteredAt = now;
                requisition.RegisterOrtOnSave = false;
                _db.FreeSql.Update<Requisition>().SetSource(requisition).Where(r => r.Id == requisition.Id)
                    .ExecuteAffrows();
            }
        }

        /// <summary>提交前的必填校验：返回第一条不满足的说明（都满足返回 null）</summary>
        private string FindMissingRequired()
        {
            if (_pendingPlanAdded.Any(p => p == null || string.IsNullOrWhiteSpace(p.JobNo)))
            {
                return "存在未填写工作編號的计划空行，请补充或删除后再提交";
            }
            if (_pendingReqAdded.Any(r => r == null || string.IsNullOrWhiteSpace(r.RequisitionNo)))
            {
                return "存在未填写領料單据號的领退空行，请补充或删除后再提交";
            }
            return null;
        }

        /// <summary>
        /// 提交前的工作编号重号检查（返回冲突的编号或 null）。
        /// 只检查本次「新增或改过编号」的记录：历史数据里本来就存在的重号不在此列，
        /// 否则会把人卡在无法保存的老数据上。
        /// </summary>
        private string FindJobNoConflict()
        {
            List<Plan> candidates = [.. _pendingPlanAdded.Where(p => p != null && !string.IsNullOrWhiteSpace(p.JobNo))];
            foreach (Plan plan in Plans.Where(p => p != null && p.Id > 0 && !string.IsNullOrWhiteSpace(p.JobNo)))
            {
                if (_planOriginals.TryGetValue(plan.Id, out Plan before)
                    && !string.Equals(plan.JobNo.Trim(), before.JobNo?.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    candidates.Add(plan);
                }
            }
            foreach (Plan candidate in candidates)
            {
                string jobNo = candidate.JobNo.Trim();
                if (Plans.Any(p => !ReferenceEquals(p, candidate)
                    && string.Equals(p.JobNo?.Trim(), jobNo, StringComparison.OrdinalIgnoreCase)))
                {
                    return jobNo;
                }
            }
            return null;
        }

        private void WritePlanLog(string action, long planId, string summary, Plan before, Plan after, string op)
        {
            _db.FreeSql.Insert(new PlanChangeLog
            {
                Action = action,
                PlanId = planId,
                Summary = summary,
                BeforeJson = before == null ? null : JsonConvert.SerializeObject(before),
                AfterJson = after == null ? null : JsonConvert.SerializeObject(after),
                Operator = op,
                CreatedAt = DateTime.Now
            }).ExecuteAffrows();
        }

        private void WriteReqLog(string action, long planId, string summary, Requisition before, Requisition after, string op)
        {
            _db.FreeSql.Insert(new PlanChangeLog
            {
                Action = action,
                PlanId = planId,
                Summary = summary,
                BeforeJson = before == null ? null : JsonConvert.SerializeObject(before),
                AfterJson = after == null ? null : JsonConvert.SerializeObject(after),
                Operator = op,
                CreatedAt = DateTime.Now
            }).ExecuteAffrows();
        }

        private void ExportRequisition()
        {
            if (!_permission.Can("plan.export"))
            {
                StatusMessage = "无导出权限";
                return;
            }
            string file = _pathService.SavePathDialog("导出领退表", $"{DateTime.Now:yyyy}.成品領用記錄.xlsx");
            if (file == null)
            {
                return;
            }
            try
            {
                _excelService.ExportRequisition(file);
                OleEmbedResult embed = _excelService.LastEmbedResult;
                StatusMessage = $"领退表已导出: {file}";
                // 附件（OLE）是否真的写进文件要如实告知：Excel 环境异常时可能只是把数据导出成功
                if (embed != null && !embed.Saved)
                {
                    StatusMessage += $"（{embed.Summary}）";
                    _ = MessageBoxEx.Show($"{embed.Summary}\n文件已导出：{file}\n详情见日志。",
                        LanguageService.Get("Cap_Warning"), System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
                }
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "导出领退表失败");
                _ = MessageBoxEx.Show($"导出领退表失败:\n{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        private void ExportSchedule()
        {
            if (!_permission.Can("plan.export"))
            {
                StatusMessage = "无导出权限";
                return;
            }
            string file = _pathService.SavePathDialog("导出计划表", $"Y{DateTime.Now:yyyy} ORT Test Schedule.xlsx");
            if (file == null)
            {
                return;
            }
            try
            {
                _excelService.ExportSchedule(file);
                StatusMessage = $"计划表已导出: {file}";
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "导出计划表失败");
                _ = MessageBoxEx.Show($"导出计划表失败:\n{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        private void ClearAll()
        {
            if (!_permission.Can("plan.delete"))
            {
                StatusMessage = "无删除权限";
                return;
            }
            if (Plans.Count == 0 && Requisitions.Count == 0)
            {
                StatusMessage = "没有可清空的数据";
                return;
            }
            if (MessageBoxEx.Show($"确认清空全部计划数据（计划表{Plans.Count}条/领退表{Requisitions.Count}条）？此操作不可恢复！", LanguageService.Get("Cap_ClearConfirm"), System.Windows.MessageBoxButton.YesNo, System.Windows.MessageBoxImage.Warning)
                != System.Windows.MessageBoxResult.Yes)
            {
                return;
            }
            try
            {
                int n = _excelService.ClearAll();
                Refresh();
                StatusMessage = $"已清空 {n} 条记录";
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "清空数据失败");
                StatusMessage = $"清空失败: {ex.Message}";
            }
        }
    }
}
