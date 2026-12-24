using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Main.Views;
using ORT一键报告.Models;
using ORT一键报告.Plans.ViewModels;
using ORT一键报告.Reports.Models;
using ORT一键报告.Reports.Views;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// WindowPlans.xaml 的交互逻辑：领退表 / 计划表 / 预领 三个页签（可浮动、可固定，默认只显示计划表）
    /// 的展示、单元格编辑、右键菜单（编辑/删除/复制/粘贴/显示隐藏列）、机种联动、行号显示与布局持久化。
    /// </summary>
    public partial class WindowPlans : Window
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly PlansViewModel _vm;
        private readonly AppSettingsService _appSettings;

        /// <summary>权限服务：看板平台配置要求技术员及以上</summary>
        private readonly IPermissionService _permission;

        /// <summary>文件对话框（导入领退表 / 计划表选文件用）</summary>
        private readonly IPathService _pathService;

        /// <summary>Excel 导入（领退表 / 计划表）</summary>
        private readonly PlanExcelService _planExcel;

        /// <summary>管理服务（计划表导入后同步客户 / 产品别 / 测试项目字典）</summary>
        private readonly AdminService _adminService;

        /// <summary>自动上传报告（右键静默 / 批量窗口）</summary>
        private readonly OrtAutoUploadService _autoUpload;
        private readonly SapService _sap;
        private readonly DatabaseService _db;
        private readonly HashSet<long> _silentAutoRunning = new();
        /// <summary>已打开的「检查完成情况」非模态窗口（按计划主键集合去重，同一记录再次点击就激活原窗口）</summary>
        private readonly Dictionary<string, WindowOrtReportCompletion> _completionWindows = new(StringComparer.Ordinal);

        /// <summary>
        /// 界面完全就绪（首次 Loaded 之后）才执行的一次性动作：托盘菜单让本窗口「新增领用 / 批量回线…」时用。
        /// 必须等表格建好再执行——这些动作会操作 DataGrid、弹权限提示，构造函数里跑太早。
        /// </summary>
        private Action _pendingAction;

        public WindowPlans() : this(null)
        {
        }

        /// <summary>
        /// <paramref name="pendingAction"/> 非空时，窗口首次显示完成后自动执行它（供托盘菜单等外部入口使用）
        /// </summary>
        public WindowPlans(Action pendingAction)
        {
            _pendingAction = pendingAction;
            InitializeComponent();
            // 默认窗口更大（两表列多行多，小窗看不到全部内容）：按屏幕工作区收敛，避免小屏/缩放下超出桌面
            Width = Math.Min(Width, SystemParameters.WorkArea.Width);
            Height = Math.Min(Height, SystemParameters.WorkArea.Height);
            _vm = App.ServiceProvider.GetRequiredService<PlansViewModel>();
            _appSettings = App.ServiceProvider.GetRequiredService<AppSettingsService>();
            _permission = App.ServiceProvider.GetRequiredService<IPermissionService>();
            _pathService = App.ServiceProvider.GetRequiredService<IPathService>();
            _planExcel = App.ServiceProvider.GetRequiredService<PlanExcelService>();
            _adminService = App.ServiceProvider.GetRequiredService<AdminService>();
            _autoUpload = App.ServiceProvider.GetRequiredService<OrtAutoUploadService>();
            _sap = App.ServiceProvider.GetRequiredService<SapService>();
            _db = App.ServiceProvider.GetRequiredService<DatabaseService>();

            // 看板平台配置：技术员及以上才可改；没权限就直接禁用入口（免得点了才发现不行）
            bool canOrtSettings = _permission.Can("ort.settings");
            menu_ortSettings.IsEnabled = canOrtSettings;
            btn_ortSettings.IsEnabled = canOrtSettings;
            // 导入领退表 / 计划表：技术员及以上（plan.import）
            bool canImport = _permission.Can("plan.import");
            menu_importRequisition.IsEnabled = canImport;
            menu_importSchedule.IsEnabled = canImport;
            DataContext = _vm;
            // 预领页签自己一套视图模型（三个内层页签共用一个月份）
            _preVm = App.ServiceProvider.GetRequiredService<PreIssueViewModel>();
            pre_issue.DataContext = _preVm;
            SetupHeaderMenus();
            Loaded += (s, e) =>
            {
                InitTabs();
                RestoreColumnState();
                _vm.LoadSearchHistory();
                _vm.Refresh();
                RefreshHeaderStyles();
                RunPendingActionOnce();
                // 打开计划表时如果还没登录 SAP和BAP，用本机保存的个人凭据在后台自动登录一次（不弹框打断）
                _ = TryAutoLoginOnOpenAsync();
            };
            // 右键菜单同理：在打开前构建子项
            dg_plans.ContextMenuOpening += (s, e) =>
            {
                BuildSortMenu(menu_plan_sort, dg_plans);
                BuildColumnMenu(menu_plan_columns, dg_plans);
                // 已有报告的记录：入口改成「查看报告模板」（打开报告文件夹里的报告文件）
                UpdateTemplateMenuItem();
                // 单体归还仅其他部门申请测试（QRT）流程适用：RT 计划不显示这个无效入口
                Plan menuPlan = CurrentPlan;
                menu_planUnitReturn.Visibility = (menuPlan?.JobNo ?? "").TrimStart()
                    .StartsWith("QRT", StringComparison.OrdinalIgnoreCase)
                    ? Visibility.Visible
                    : Visibility.Collapsed;
                sep_planUnitReturn.Visibility = menu_planUnitReturn.Visibility;
            };
            Closing += (s, e) =>
            {
                // 有未提交的暂存修改时先确认：选「否」留在窗口继续编辑或提交，选「是」丢弃并退出
                if (_vm.HasPendingChanges
                    && MessageBoxEx.Show(string.Format(LocalizationHelper.Get("Msg_ExitWithPendingFormat"), _vm.PendingText),
                        LanguageService.Get("Cap_ExitConfirm"), MessageBoxButton.YesNo, MessageBoxImage.Warning)
                    != MessageBoxResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }
                _closing = true;
                SaveColumnState();
                SaveTabsLayout();
                // 关窗口时把当前搜索关键字记进「最近搜索」（本机保存）
                _vm.RememberSearch();
                // 退订对单例报告扫描服务的订阅，避免旧 ViewModel 被长期引用
                _vm.ReportScanCompleted -= OnReportScanCompleted;
                _vm.RequisitionStaged -= OnRequisitionStaged;
                _vm.PlanStaged -= OnPlanStaged;
                _vm.DetachScanEvents();
            };
            // 报告文件夹扫描完成后，提示用户建立计划索引（每个窗口实例只提示一次）
            _vm.ReportScanCompleted += OnReportScanCompleted;
            // 新增窗口保存后：把这条「待提交」的新记录滚动到可见处并选中（提交前的预览）
            _vm.RequisitionStaged += OnRequisitionStaged;
            _vm.PlanStaged += OnPlanStaged;
        }

        /// <summary>
        /// 首次打开计划表（或程序重启后）：若当前未登录 SAP和BAP，用本机保存的个人凭据自动登录一次。
        /// 成功只记日志；失败/没有凭据也只记日志，等实际用到需要登录的功能时再按原方式提示或弹登录框。
        /// </summary>
        private async Task TryAutoLoginOnOpenAsync()
        {
            if (_sap.IsLoggedIn)
            {
                return;
            }
            try
            {
                (bool ok, string message) = await Task.Run(() =>
                {
                    bool result = _sap.TryAutoLogin(out string error);
                    return (result, error ?? string.Empty);
                });
                if (ok)
                {
                    _logger.Info($"打开计划表：已自动登录 SAP和BAP（{_sap.IdentityUser} @ {_sap.CurrentSource}）");
                }
                else if (!string.IsNullOrWhiteSpace(message))
                {
                    _logger.Warn("打开计划表：SAP和BAP 自动登录未成功：" + message);
                }
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "打开计划表：SAP和BAP 自动登录异常");
            }
        }

        /* ###############################  新增暂存后的定位预览  ################################ */

        private void OnRequisitionStaged(Requisition req) => RevealStagedRecord(req, isPlan: false);

        private void OnPlanStaged(Plan plan) => RevealStagedRecord(plan, isPlan: true);

        /// <summary>
        /// 新增窗口保存后把刚暂存的记录显示出来：切到对应页签、必要时清掉挡住它的
        /// 搜索/列筛选/临时筛选，选中并滚动到可见处，再提示「点提交保存才正式生效」。
        /// 延迟到下一个消息循环执行——刚插入的行要等布局跑一遍才能滚动到它。
        /// </summary>
        private void RevealStagedRecord(object record, bool isPlan)
        {
            if (record == null)
            {
                return;
            }
            Dispatcher.BeginInvoke(new Action(() =>
            {
                try
                {
                    if (!IsLoaded)
                    {
                        return;
                    }
                    ActivatePane(isPlan ? PanePlans : PaneRequisitions);
                    ICollectionView view = isPlan ? _vm.PlansView : _vm.RequisitionsView;
                    DataGrid grid = isPlan ? dg_plans : dg_requisitions;
                    bool cleared = false;
                    if (!view.Contains(record))
                    {
                        // 被搜索关键字 / 列筛选 / 批量登记的临时筛选挡住了：先清掉再显示
                        if (!string.IsNullOrWhiteSpace(_vm.SearchKeyword))
                        {
                            _vm.ClearSearch();
                            cleared = true;
                        }
                        if (_vm.HasFilters(isPlan))
                        {
                            _vm.ClearAllFilters(isPlan);
                            cleared = true;
                        }
                        if (!isPlan && _vm.IsQuickFilterActive)
                        {
                            _vm.SetRequisitionQuickFilter(null, null);
                            cleared = true;
                        }
                        PlansViewModel.SafeRefresh(view);
                    }
                    if (isPlan && record is Plan plan)
                    {
                        _vm.SelectedPlan = plan;
                    }
                    else if (record is Requisition req)
                    {
                        _vm.SelectedRequisition = req;
                    }
                    grid.ScrollIntoView(record);
                    grid.UpdateLayout();
                    string text = LanguageService.Get(cleared ? "Plans_StagedPreviewCleared" : "Plans_StagedPreview");
                    _vm.StatusMessage = text;
                    ToastService.Show(text, ToastType.Info);
                }
                catch (Exception ex)
                {
                    _logger.Warn($"展示暂存的新记录失败: {ex.Message}");
                }
            }), DispatcherPriority.Background);
        }

        /* ###############################  计划索引提示  ################################ */

        /// <summary>是否已经提示过建立计划索引（避免每次刷新都弹）</summary>
        private bool _indexPrompted;

        /// <summary>
        /// 扫描完成后提示建立计划索引：用户同意即后台开始（可在其他客户端断点继续）
        /// </summary>
        private async void OnReportScanCompleted(int reportCount)
        {
            if (_indexPrompted || reportCount <= 0)
            {
                return;
            }
            try
            {
                PlanIndexService indexService = App.ServiceProvider.GetRequiredService<PlanIndexService>();
                if (indexService.IsRunning || indexService.GetLatestJob(_appSettings.ReportDir) != null)
                {
                    return; // 已经有索引任务（做过或正在做）就不再打扰
                }
                _indexPrompted = true;
                MessageBoxResult choice = MessageBoxEx.Show(
                    string.Format(LanguageService.Get("Plans_Msg_IndexPrompt"), reportCount),
                    LanguageService.Get("Plans_Msg_IndexPromptTitle"),
                    MessageBoxButton.YesNo, MessageBoxImage.Question);
                if (choice != MessageBoxResult.Yes)
                {
                    return;
                }
                PlanIndexRunResult result = await indexService.RunAsync(_appSettings.ReportDir,
                    App.ServiceProvider.GetRequiredService<IPermissionService>().CurrentUser);
                ToastService.Show(result.Completed || result.Started
                    ? result.Message
                    : string.Format(LanguageService.Get("PlanIndex_Msg_IndexFailedFormat"), result.Message),
                    result.Started ? ToastType.Info : ToastType.Warning);
            }
            catch (Exception ex)
            {
                _logger.Warn($"提示建立计划索引失败: {ex.Message}");
            }
        }

        /* ###############################  视图菜单开关  ################################ */

        /// <summary>
        /// 视图菜单里的显示开关（工具栏/搜索）：勾选状态即显示状态
        /// </summary>
        private void Menu_View_Toggle_Click(object sender, RoutedEventArgs e)
        {
            if (sender is not MenuItem item)
            {
                return;
            }
            if (ReferenceEquals(item, menu_view_toolbar))
            {
                bar_toolbar.Visibility = item.IsChecked ? Visibility.Visible : Visibility.Collapsed;
            }
            else if (ReferenceEquals(item, menu_view_search))
            {
                panel_search.Visibility = item.IsChecked ? Visibility.Visible : Visibility.Collapsed;
            }
        }

        /* ###############################  表头右键：排序 + 本列筛选  ################################ */

        /// <summary>筛选项超过这个数量时，在筛选菜单里显示搜索框</summary>
        private const int FilterSearchThreshold = 10;

        /// <summary>搜索用平铺项最多创建多少个（超大表时的保护上限；分组树本身另有每层上限）</summary>
        private const int MaxSearchableFilterValues = 1000;

        /// <summary>已筛选列的列头样式（加粗+主题色，作为 Excel 漏斗的替代提示）</summary>
        private readonly Dictionary<DataGrid, Style> _filteredHeaderStyles = [];

        /// <summary>
        /// 准备「已筛选列头」样式（加粗 + 主题色，替代 Excel 的漏斗标记）
        /// </summary>
        private void SetupHeaderMenus()
        {
            Style baseStyle = TryFindResource(typeof(DataGridColumnHeader)) as Style;
            Style filtered = baseStyle != null
                ? new Style(typeof(DataGridColumnHeader), baseStyle)
                : new Style(typeof(DataGridColumnHeader));
            filtered.Setters.Add(new Setter(Control.FontWeightProperty, FontWeights.Bold));
            if (TryFindResource("PrimaryBrush") is Brush primary)
            {
                filtered.Setters.Add(new Setter(Control.ForegroundProperty, primary));
                filtered.Setters.Add(new Setter(Control.BorderBrushProperty, primary));
            }
            _filteredHeaderStyles[dg_requisitions] = filtered;
            _filteredHeaderStyles[dg_plans] = filtered;
        }

        /// <summary>
        /// 构建表头右键菜单：该列的升/降序、该列的筛选（值多选，类似资源管理器/Excel）、清除筛选
        /// </summary>
        private void BuildHeaderMenu(ContextMenu menu, DataGrid grid, DataGridColumn column)
        {
            // 菜单构建失败不该让右键变哑巴、更不该把界面带崩：兜底成一条提示项
            try
            {
                BuildHeaderMenuCore(menu, grid, column);
            }
            catch (Exception ex)
            {
                _logger.Warn($"构建列头菜单失败: {ex.Message}");
                menu.Items.Clear();
                menu.Items.Add(new MenuItem
                {
                    Header = LanguageService.Get("Menu_HeaderMenuError"),
                    IsEnabled = false
                });
            }
        }

        private void BuildHeaderMenuCore(ContextMenu menu, DataGrid grid, DataGridColumn column)
        {
            bool isPlan = ReferenceEquals(grid, dg_plans);
            string property = column.SortMemberPath;
            string label = column.Header?.ToString() ?? "?";
            List<SortKeySpec> sortKeys = GetSortKeys(grid);
            int sortIndex = string.IsNullOrWhiteSpace(property) ? -1 : FindSortKey(sortKeys, property);

            menu.Items.Clear();
            menu.Items.Add(new MenuItem
            {
                Header = label + (sortIndex >= 0
                    ? $"  [{sortIndex + 1}{(sortKeys[sortIndex].Direction == ListSortDirection.Ascending ? "↑" : "↓")}]"
                    : ""),
                IsEnabled = false,
                FontWeight = FontWeights.Bold
            });
            menu.Items.Add(new Separator());

            MenuItem ascending = new() { Header = LanguageService.Get("Common_Ascending") };
            ascending.Click += (s, args) => ApplySort(grid, property, ListSortDirection.Ascending);
            menu.Items.Add(ascending);
            MenuItem descending = new() { Header = LanguageService.Get("Common_Descending") };
            descending.Click += (s, args) => ApplySort(grid, property, ListSortDirection.Descending);
            menu.Items.Add(descending);

            // 计划表：显示/隐藏列（原先在 视图→列 与 领退表右键菜单里，现在统一放这里）
            if (isPlan)
            {
                menu.Items.Add(new Separator());
                MenuItem columns = new() { Header = LanguageService.Get("Menu_Columns") };
                BuildColumnMenu(columns, grid);
                menu.Items.Add(columns);
            }

            if (string.IsNullOrWhiteSpace(property))
            {
                return;
            }

            ColumnFilter filter = _vm.GetColumnFilter(isPlan, property);
            List<string> values = _vm.GetColumnValues(isPlan, property);
            menu.Items.Add(new Separator());

            MenuItem filterRoot = new() { Header = LanguageService.Get("Common_Filter") };
            bool allIncluded = filter == null || !filter.IsActive;
            // 惰性筛选：这里的勾选只改本地状态，点「确定」才真正应用
            //（值很多、只要一个时，不必一个个点掉——先「全不选」再点那一个即可）
            FilterEdit edit = new()
            {
                Values = values,
                Pending = allIncluded
                    ? new HashSet<string>(values, StringComparer.Ordinal)
                    : new HashSet<string>(filter.Selected, StringComparer.Ordinal),
                IsPlan = isPlan,
                Property = property,
                Label = label
            };

            if (values.Count > 0)
            {
                filterRoot.Items.Add(MakeFilterBulkItem(LanguageService.Get("Filter_SelectAll"), edit, FilterBulkMode.All));
                filterRoot.Items.Add(MakeFilterBulkItem(LanguageService.Get("Filter_SelectNone"), edit, FilterBulkMode.None));
                filterRoot.Items.Add(MakeFilterBulkItem(LanguageService.Get("Filter_Invert"), edit, FilterBulkMode.Invert));

                // 非空值按「开头相同」逐段多级合并，全部平铺成同一级菜单项、用缩进体现层级
                //（分组行点击展开/收起；不用嵌套子菜单，弹出菜单里的多级子菜单点不开）
                List<string> nonEmpty = values.Where(v => v != "").ToList();
                string tableKey = isPlan ? "plan" : "req";
                List<FilterRow> rows = BuildFilterRows(nonEmpty, tableKey, property);
                edit.Rows = rows;

                // 空/null 单元格也作为一项列出（显示为「（空白）」），排在最前
                List<MenuItem> browseExtras = [];
                if (values.Contains(""))
                {
                    MenuItem emptyItem = MakeFilterValueItem("", LanguageService.Get("Menu_FilterEmpty"), 0, edit);
                    filterRoot.Items.Add(emptyItem);
                    browseExtras.Add(emptyItem);
                }

                AddFilterRowItems(filterRoot, rows, edit);

                // 值多时提供搜索框：空查询显示分组树（默认折叠），输入关键字后切换为平铺匹配列表
                if (values.Count > FilterSearchThreshold)
                {
                    List<(MenuItem Item, string Value)> searchItems = [];
                    int flatCreated = 0;
                    foreach (string value in values)
                    {
                        if (flatCreated++ >= MaxSearchableFilterValues)
                        {
                            break;   // 超大表保护：搜索项数量封顶
                        }
                        MenuItem flat = MakeFilterValueItem(value,
                            value == "" ? LanguageService.Get("Menu_FilterEmpty") : value, 0, edit);
                        flat.Visibility = Visibility.Collapsed;
                        filterRoot.Items.Add(flat);
                        searchItems.Add((flat, value));
                    }
                    AddFilterSearchBox(filterRoot, rows, browseExtras, edit, searchItems);
                }
                else
                {
                    RefreshFilterRows(rows);
                }
            }

            filterRoot.Items.Add(new Separator());
            MenuItem applyFilter = new()
            {
                Header = LanguageService.Get("Common_OK"),
                FontWeight = FontWeights.Bold,
                ToolTip = LanguageService.Get("Filter_LazyHint")
            };
            applyFilter.Click += (s, args) =>
            {
                ApplyColumnFilter(isPlan, property, label, values, edit.Pending.ToList());
                menu.IsOpen = false;
            };
            filterRoot.Items.Add(applyFilter);
            MenuItem cancelFilter = new() { Header = LanguageService.Get("Common_Cancel") };
            cancelFilter.Click += (s, args) => menu.IsOpen = false;
            filterRoot.Items.Add(cancelFilter);

            // 「确定」上直接写清已选数量：一个都没勾时说明等于「显示全部」
            void SyncApplyText()
            {
                applyFilter.Header = edit.Pending.Count == 0
                    ? string.Format(LanguageService.Get("Filter_ApplyNoneFormat"), values.Count)
                    : string.Format(LanguageService.Get("Filter_ApplyCountFormat"), edit.Pending.Count, values.Count);
            }
            edit.Changed = SyncApplyText;
            SyncApplyText();

            menu.Items.Add(filterRoot);

            menu.Items.Add(new Separator());
            MenuItem clearColumn = new()
            {
                Header = LanguageService.Get("Menu_ClearColumnFilter"),
                IsEnabled = filter?.IsActive == true
            };
            clearColumn.Click += (s, args) => ApplyColumnFilter(isPlan, property, label, values, null);
            menu.Items.Add(clearColumn);

            MenuItem clearAll = new()
            {
                Header = LanguageService.Get("Menu_ClearAllFilters"),
                IsEnabled = _vm.HasFilters(isPlan)
            };
            clearAll.Click += (s, args) =>
            {
                _vm.ClearAllFilters(isPlan);
                RefreshHeaderStyles();
            };
            menu.Items.Add(clearAll);
        }

        /// <summary>筛选菜单的本地编辑状态：勾选只改这里，点「确定」才写回表格筛选</summary>
        private sealed class FilterEdit
        {
            public List<string> Values = [];
            public HashSet<string> Pending = new(StringComparer.Ordinal);
            public bool IsPlan;
            public string Property;
            public string Label;
            public List<FilterRow> Rows = [];
            public List<(MenuItem Item, string Value)> ValueItems = [];

            public void SelectAll()
            {
                Pending.Clear();
                Pending.UnionWith(Values);
            }

            public void SelectNone() => Pending.Clear();

            public void Invert()
            {
                HashSet<string> inverted = new(StringComparer.Ordinal);
                foreach (string value in Values)
                {
                    if (!Pending.Contains(value))
                    {
                        inverted.Add(value);
                    }
                }
                Pending.Clear();
                Pending.UnionWith(inverted);
            }

            /// <summary>勾选状态变化后的回调（刷新「确定」按钮上的已选数量）</summary>
            public Action Changed;

            /// <summary>把勾选状态同步到全部取值行与分组行</summary>
            public void RefreshAll()
            {
                foreach ((MenuItem item, string value) in ValueItems)
                {
                    if (item != null && value != null)
                    {
                        item.IsChecked = Pending.Contains(value);
                    }
                }
                foreach (FilterRow row in Rows)
                {
                    if (row.IsGroup && row.Item != null)
                    {
                        row.Item.IsChecked = row.Values.Count > 0 && row.Values.All(v => Pending.Contains(v));
                    }
                }
                Changed?.Invoke();
            }
        }

        /// <summary>全选 / 全不选 / 反选 三种批量操作</summary>
        private enum FilterBulkMode
        {
            All,
            None,
            Invert
        }

        /// <summary>批量勾选菜单项（不关菜单、不立即应用）</summary>
        private MenuItem MakeFilterBulkItem(string header, FilterEdit edit, FilterBulkMode mode)
        {
            MenuItem item = new() { Header = header, StaysOpenOnClick = true };
            item.Click += (s, args) =>
            {
                switch (mode)
                {
                    case FilterBulkMode.All:
                        edit.SelectAll();
                        break;
                    case FilterBulkMode.None:
                        edit.SelectNone();
                        break;
                    default:
                        edit.Invert();
                        break;
                }
                edit.RefreshAll();
            };
            return item;
        }

        /// <summary>
        /// 创建一个可勾选的筛选项（单个值）；value 为比较用的实际值（空值为 ""），display 为菜单显示文本；
        /// depth 为缩进层级。点击只改本地勾选（StaysOpenOnClick），不刷新表格——「确定」才应用。
        /// </summary>
        private MenuItem MakeFilterValueItem(string value, string display, int depth, FilterEdit edit)
        {
            MenuItem valueItem = new()
            {
                Header = display,
                IsCheckable = true,
                IsChecked = edit.Pending.Contains(value),
                StaysOpenOnClick = true,
                Padding = new Thickness(8 + depth * 14, 5, 8, 5)
            };
            string captured = value;
            valueItem.Click += (s, args) =>
            {
                if (valueItem.IsChecked)
                {
                    edit.Pending.Add(captured);
                }
                else
                {
                    edit.Pending.Remove(captured);
                }
                edit.RefreshAll();
            };
            edit.ValueItems.Add((valueItem, captured));
            return valueItem;
        }

        /* ---------------- 筛选树：平铺成行 + 缩进 + 展开/收起 ---------------- */

        /// <summary>
        /// 已展开的分组（key = 表|列|前缀）。跨「筛选」菜单重开保持，
        /// 这样连续勾选多个取值时不用重新一层层点开。
        /// </summary>
        private readonly HashSet<string> _expandedFilterGroups = new(StringComparer.Ordinal);

        /// <summary>
        /// 把筛选树的行写成菜单项（深度优先平铺），分组行的子行紧跟其后、靠缩进区分层级。
        /// 分组行本身可勾选（一次点击 = 切换展开/收起 + 整组勾选/取消），不再单独占一行「全选本组」。
        /// </summary>
        private void AddFilterRowItems(MenuItem filterRoot, List<FilterRow> rows, FilterEdit edit)
        {
            int created = 0;
            foreach (FilterRow row in rows)
            {
                if (created++ >= MaxFilterRows)
                {
                    filterRoot.Items.Add(new MenuItem
                    {
                        Header = string.Format(LanguageService.Get("Menu_FilterMoreFormat"), MaxFilterRows),
                        IsEnabled = false
                    });
                    break;
                }
                if (row.IsGroup)
                {
                    row.Item = MakeFilterGroupItem(row, rows, edit);
                    row.Item.Tag = row.Depth;   // 标记为分组树的行（便于区分搜索用的平铺项）
                    filterRoot.Items.Add(row.Item);
                }
                else
                {
                    row.Item = MakeFilterValueItem(row.Value, row.Value, row.Depth, edit);
                    row.Item.Tag = row.Depth;   // 标记为分组树的行
                    filterRoot.Items.Add(row.Item);
                }
            }
            RefreshFilterRows(rows);
        }

        /// <summary>
        /// 建一个分组行：本身可勾选，一次点击同时完成两件事：切换展开/收起 + 整组勾选/取消。
        /// IsChecked 反映「组内是否全部被选中」（部分选中时显示为未勾选，避免 WPF MenuItem 不支持真三态的局限）。
        /// </summary>
        private MenuItem MakeFilterGroupItem(FilterRow row, List<FilterRow> rows, FilterEdit edit)
        {
            MenuItem item = new()
            {
                IsCheckable = true,
                IsChecked = row.Values.Count > 0 && row.Values.All(v => edit.Pending.Contains(v)),
                StaysOpenOnClick = true,
                Padding = new Thickness(8 + row.Depth * 14, 5, 8, 5),
                ToolTip = LanguageService.Get("Menu_FilterGroupHint")
            };
            item.Click += (s, args) =>
            {
                // 1) 切换展开/收起（WPF 已在 Click 前翻转 IsChecked）
                if (!_expandedFilterGroups.Remove(row.Key))
                {
                    _expandedFilterGroups.Add(row.Key);
                }
                // 2) 按新 IsChecked 整组勾选/取消（只改本地状态）
                if (item.IsChecked)
                {
                    foreach (string v in row.Values)
                    {
                        edit.Pending.Add(v);
                    }
                }
                else
                {
                    edit.Pending.ExceptWith(row.Values);
                }
                // 3) 刷新所有勾选显示与树可见性
                edit.RefreshAll();
                RefreshFilterRows(rows);
            };
            SetFilterGroupHeader(item, row);
            return item;
        }

        /// <summary>按展开状态刷新分组行标题（▶ 折叠 / ▼ 展开 + 共同前缀 + 数量）</summary>
        private void SetFilterGroupHeader(MenuItem item, FilterRow row)
        {
            bool expanded = _expandedFilterGroups.Contains(row.Key);
            item.Header = string.Format(LanguageService.Get("Menu_FilterGroupFormat"),
                (expanded ? "▼ " : "▶ ") + row.Prefix, row.Count);
        }

        /// <summary>
        /// 按展开状态刷新整体可见性：某一行只有在它的所有祖先分组都展开时才可见；
        /// 分组行同时刷新标题文本（▶/▼ + 前缀 + 数量）。
        /// </summary>
        private void RefreshFilterRows(List<FilterRow> rows)
        {
            foreach (FilterRow row in rows)
            {
                if (row.Item == null)
                {
                    continue;
                }
                if (row.IsGroup)
                {
                    SetFilterGroupHeader(row.Item, row);
                }
                row.Item.Visibility = Visible(row.AncestorKeys) ? Visibility.Visible : Visibility.Collapsed;
            }
        }

        /// <summary>祖先分组都处于展开状态时该行可见</summary>
        private bool Visible(List<string> ancestorKeys)
            => ancestorKeys.All(_expandedFilterGroups.Contains);

        /* ---------------- 筛选值多级分组（「开头相同」逐段合并） ---------------- */

        /// <summary>
        /// 每一级合并的字符数：按这个宽度把取值切成一段段比较。
        /// 例如 RTAH260901 / RTAH260902 / RTAH260801 会分成
        /// RTAH26 →（RTAH2609、RTAH2608）→ 各取值。
        /// </summary>
        private const int FilterGroupSegment = 2;

        /// <summary>
        /// 分组合并阈值：某个节点下的取值个数超过这个数才产生分组行，
        /// 否则直接把整棵子树的取值平铺在同一级——避免层层点开只有一两个子项的空组。
        /// </summary>
        private const int FilterGroupMergeThreshold = 10;

        /// <summary>
        /// 分组/展开状态：一个分组下最多平铺的行数（超出只提示，靠搜索查找）
        /// </summary>
        private const int MaxFilterRows = 1000;

        /// <summary>
        /// 「筛选」菜单里的一行。所有层级都平铺成同一级菜单项、用左侧缩进体现层次
        /// （不再用嵌套子菜单——多级子菜单在弹出菜单里点不开），
        /// 分组行本身可勾选（一次点击 = 展开/收起 + 整组勾选/取消），取值行点击即勾选。
        /// </summary>
        private sealed class FilterRow
        {
            /// <summary>分组行的共同前缀；取值行为该取值本身</summary>
            public string Prefix;

            /// <summary>分组行：组内取值个数</summary>
            public int Count;

            /// <summary>取值行的实际取值（空值行为 ""）</summary>
            public string Value;

            /// <summary>缩进层级（0 起）</summary>
            public int Depth;

            /// <summary>是否是分组行</summary>
            public bool IsGroup;

            /// <summary>所属分组链的 key（取值行用来判断可见性；分组行为其祖先分组的 key）</summary>
            public List<string> AncestorKeys = [];

            /// <summary>分组行展开状态的 key（表|列|前缀）</summary>
            public string Key;

            /// <summary>该分组下的全部取值（整组勾选/取消用）</summary>
            public List<string> Values = [];

            /// <summary>对应的菜单项</summary>
            public MenuItem Item;
        }

        /// <summary>
        /// 把取值构建成"多级合并"的行列表（深度优先平铺，父行后紧跟子行）。
        /// 规则：从开头按 <see cref="FilterGroupSegment"/> 个字符一段逐段比较，
        /// 某个位置只有一条分支时继续往下并进共同前缀（不产生无意义的一层），
        /// 一旦分出多条分支就成为一组；只剩一个取值的分支直接作为取值行（不再多包一层空组）。
        /// </summary>
        private static List<FilterRow> BuildFilterRows(IReadOnlyList<string> values, string tableKey, string property)
        {
            List<FilterRow> rows = [];
            if (values.Count == 0)
            {
                return rows;
            }
            if (values.Count == 1)
            {
                rows.Add(new FilterRow { Prefix = values[0], Value = values[0], Depth = 0 });
                return rows;
            }
            string prefix = MergeCommonSegments("", values);
            List<FilterNode> children = Partition(values, prefix);
            if (prefix.Length == 0)
            {
                // 完全没有共同前缀：各分支直接平铺在最外层
                foreach (FilterNode node in children)
                {
                    AddNodeRows(rows, node, 0, [], tableKey, property);
                }
                return rows;
            }
            AddNodeRows(rows, new FilterNode { Prefix = prefix, Count = values.Count, Children = children },
                0, [], tableKey, property);
            return rows;
        }

        /// <summary>分组树节点（构建行列表时的中间结构）</summary>
        private sealed class FilterNode
        {
            public string Prefix;
            public int Count;
            public List<FilterNode> Children = [];
        }

        /// <summary>
        /// 把「所有取值都相同的下一段」并进前缀：这样只要还有共同部分就继续合并，
        /// 到真正分叉的那一段才停下（避免出现"整层只有一个孩子"的层级）。
        /// </summary>
        private static string MergeCommonSegments(string prefix, IReadOnlyList<string> values)
        {
            while (values.Count > 1)
            {
                List<string> segments = values.Select(v => Segment(v, prefix.Length))
                    .Where(s => s.Length > 0)
                    .Distinct(StringComparer.Ordinal)
                    .ToList();
                if (segments.Count != 1)
                {
                    break;
                }
                // 有取值已到末尾（例如 "ABC" 与 "ABCD"）：不再合并，让它们在这一层分开
                if (values.Any(v => v.Length == prefix.Length))
                {
                    break;
                }
                prefix += segments[0];
            }
            return prefix;
        }

        /// <summary>取下个分段（不足一段时取剩下的全部）</summary>
        private static string Segment(string value, int index)
            => index >= value.Length ? "" : value.Substring(index, Math.Min(FilterGroupSegment, value.Length - index));

        /// <summary>
        /// 按 prefix 之后的分段把取值分到各分支，并递归构建子分支
        /// （单取值的分支直接作为取值行）
        /// </summary>
        private static List<FilterNode> Partition(IReadOnlyList<string> values, string prefix)
        {
            List<FilterNode> result = [];
            foreach (IGrouping<string, string> group in values
                .GroupBy(v => Segment(v, prefix.Length))
                .OrderBy(g => g.Key, StringComparer.Ordinal))
            {
                List<string> members = [.. group];
                if (members.Count == 1)
                {
                    // 只有一个取值：直接作为取值行
                    result.Add(new FilterNode { Prefix = members[0], Count = 1 });
                    continue;
                }
                string childPrefix = MergeCommonSegments(prefix + group.Key, members);
                result.Add(new FilterNode
                {
                    Prefix = childPrefix,
                    Count = members.Count,
                    Children = Partition(members, childPrefix)
                });
            }
            return result;
        }

        /// <summary>
        /// 把一个节点写成行（深度优先平铺）：
        /// • 叶子节点 → 一条取值行；
        /// • 非叶且 <see cref="FilterGroupMergeThreshold"/> 以下 → 把整棵子树的取值平铺到当前层级（不产生分组行）；
        /// • 非叶且超阈值 → 产生分组行（本身可勾选），再对每个子节点递归。
        /// </summary>
        private static void AddNodeRows(List<FilterRow> rows, FilterNode node, int depth,
            List<string> ancestors, string tableKey, string property)
        {
            // 叶子节点：单取值分支，这一行就是取值行
            if (node.Children.Count == 0)
            {
                rows.Add(new FilterRow
                {
                    Prefix = node.Prefix,
                    Value = node.Prefix,
                    Count = node.Count,
                    Depth = depth,
                    IsGroup = false,
                    AncestorKeys = [.. ancestors]
                });
                return;
            }

            // 非叶但子项不超阈值：不包分组行，直接把子树里的取值全部平铺到当前层级
            if (node.Count <= FilterGroupMergeThreshold)
            {
                foreach (string value in CollectNodeValues(node))
                {
                    rows.Add(new FilterRow
                    {
                        Prefix = value,
                        Value = value,
                        Count = 1,
                        Depth = depth,
                        IsGroup = false,
                        AncestorKeys = [.. ancestors]
                    });
                }
                return;
            }

            // 非叶且超阈值：产生分组行（本身可勾选），子节点递归到 depth+1
            FilterRow row = new()
            {
                Prefix = node.Prefix,
                Count = node.Count,
                Depth = depth,
                IsGroup = true,
                AncestorKeys = [.. ancestors],
                Key = $"{tableKey}|{property}|{node.Prefix}",
                Values = CollectNodeValues(node)
            };
            rows.Add(row);

            List<string> childAncestors = [.. ancestors, row.Key];
            foreach (FilterNode child in node.Children)
            {
                AddNodeRows(rows, child, depth + 1, childAncestors, tableKey, property);
            }
        }

        /// <summary>取节点下的全部取值（含各层子节点）</summary>
        private static List<string> CollectNodeValues(FilterNode node)
        {
            List<string> result = [];
            void Walk(FilterNode n)
            {
                if (n.Children.Count == 0)
                {
                    result.Add(n.Prefix);
                    return;
                }
                foreach (FilterNode child in n.Children)
                {
                    Walk(child);
                }
            }
            Walk(node);
            return result;
        }

        /// <summary>
        /// 在筛选菜单里插入搜索框（筛选项多时使用）：空查询显示分组树（按各组的展开状态），
        /// 输入关键字后隐藏分组树、改为平铺显示匹配的取值（可搜到分组里的任意取值）。
        /// 说明：TextBox 放在 MenuItem 的 Header 里，宿主要设 StaysOpenOnClick 且不可聚焦，
        /// 并在子菜单打开时把焦点交给输入框，否则键盘输入会被菜单当成导航。
        /// </summary>
        private void AddFilterSearchBox(MenuItem filterRoot, List<FilterRow> rows, List<MenuItem> browseExtras,
            FilterEdit edit, List<(MenuItem Item, string Value)> searchItems)
        {
            List<(MenuItem Item, string Value)> valueItems = searchItems;
            TextBox search = new()
            {
                Width = 190,
                Padding = new Thickness(4, 1, 4, 1)
            };
            // 供无障碍与自动化识别（同时也便于测试脚本精确定位这个输入框）
            AutomationProperties.SetName(search, LanguageService.Get("Menu_FilterSearchHint"));
            TextBlock hint = new()
            {
                Text = LanguageService.Get("Menu_FilterSearchHint"),
                Margin = new Thickness(8, 0, 0, 0),
                VerticalAlignment = VerticalAlignment.Center,
                IsHitTestVisible = false,
                Foreground = TryFindResource("TextSecondaryBrush") as Brush ?? Brushes.Gray
            };
            Grid searchPanel = new() { Width = 190, Margin = new Thickness(4, 2, 4, 2) };
            searchPanel.Children.Add(search);
            searchPanel.Children.Add(hint);

            MenuItem searchHost = new()
            {
                Header = searchPanel,
                StaysOpenOnClick = true,
                Focusable = false
            };
            searchHost.PreviewMouseLeftButtonDown += (s, args) =>
            {
                search.Focus();
                args.Handled = true;
            };
            filterRoot.SubmenuOpened += (s, args) =>
                search.Dispatcher.BeginInvoke(new Action(() => search.Focus()), DispatcherPriority.Input);

            MenuItem noMatch = new()
            {
                Header = LanguageService.Get("Menu_FilterNoMatch"),
                IsEnabled = false,
                Visibility = Visibility.Collapsed
            };

            void ApplySearch()
            {
                string query = search.Text?.Trim() ?? "";
                hint.Visibility = search.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
                bool searching = query.Length > 0;
                // 空查询：恢复分组树（按展开状态）；有关键字：隐藏分组树，平铺显示匹配项
                if (searching)
                {
                    foreach (FilterRow row in rows)
                    {
                        if (row.Item != null)
                        {
                            row.Item.Visibility = Visibility.Collapsed;
                        }
                    }
                    foreach (MenuItem extra in browseExtras)
                    {
                        extra.Visibility = Visibility.Collapsed;
                    }
                }
                else
                {
                    RefreshFilterRows(rows);
                    foreach (MenuItem extra in browseExtras)
                    {
                        extra.Visibility = Visibility.Visible;
                    }
                }
                int visible = 0;
                foreach ((MenuItem item, string value) in valueItems)
                {
                    bool match = searching && value != null
                        && value.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;
                    item.Visibility = match ? Visibility.Visible : Visibility.Collapsed;
                    if (match)
                    {
                        visible++;
                    }
                }
                noMatch.Visibility = searching && visible == 0 ? Visibility.Visible : Visibility.Collapsed;
            }

            search.TextChanged += (s, args) => ApplySearch();

            // 搜索框放最上面（批量勾选按钮之下、值列表之上都由外边控制顺序）
            filterRoot.Items.Insert(0, searchHost);
            filterRoot.Items.Insert(1, new Separator());
            filterRoot.Items.Add(noMatch);
            ApplySearch();
        }

        /// <summary>
        /// 应用某列筛选并刷新表头样式（selected 为空表示该列恢复"全部"）
        /// </summary>
        private void ApplyColumnFilter(bool isPlan, string property, string label, IReadOnlyList<string> values, IReadOnlyList<string> selected)
        {
            _vm.SetColumnFilter(isPlan, property, label, values, selected ?? []);
            RefreshHeaderStyles();
        }

        /// <summary>
        /// 按当前筛选状态刷新两个表格的列头样式（已筛选的列头加粗并用主题色）
        /// </summary>
        private void RefreshHeaderStyles()
        {
            ApplyHeaderStyles(dg_requisitions, false);
            ApplyHeaderStyles(dg_plans, true);
        }

        private void ApplyHeaderStyles(DataGrid grid, bool isPlan)
        {
            if (!_filteredHeaderStyles.TryGetValue(grid, out Style filtered))
            {
                return;
            }
            foreach (DataGridColumn column in grid.Columns)
            {
                column.HeaderStyle = _vm.IsColumnFiltered(isPlan, column.SortMemberPath) ? filtered : null;
            }
        }

        /* ###############################  行号  ################################ */

        /// <summary>
        /// 当前单元格所在行的高亮改用语义资源键 TableRowSelectedBrush（动态引用，随主题切换），
        /// 不再硬编码浅灰，避免深色主题下浅色文字不可读。
        /// </summary>
        private DataGridRow _lastReqHighlightRow;
        private DataGridRow _lastPlanHighlightRow;

        /// <summary>计划表下拉列（浏览时只显示文本，双击编辑才出现下拉框）</summary>
        private static readonly System.Collections.Generic.HashSet<string> PlanComboColumns =
            new() { "Product", "Customer", "Stage", "TestItem", "Status", "ReportStatus" };

        /// <summary>下拉编辑开始时的快照（行、属性、原值），用于结束时判断是否修改并提示</summary>
        private (Plan item, string prop, string original)? _planComboEditSnapshot;

        /// <summary>工作编号编辑开始时的原值：用来判断是否改过、改重了要还原</summary>
        private (Plan item, string jobNo)? _planJobNoSnapshot;

        private static string GetPropString(object obj, string prop)
            => obj?.GetType().GetProperty(prop)?.GetValue(obj)?.ToString();

        /// <summary>
        /// 下拉列进入编辑时记录原值，供 CellEditEnding 比较是否修改
        /// </summary>
        private void Dg_Plans_BeginningEdit(object sender, DataGridBeginningEditEventArgs e)
        {
            string prop = e.Column.SortMemberPath;
            _planComboEditSnapshot = e.Row.Item is Plan plan && prop != null && PlanComboColumns.Contains(prop)
                ? (plan, prop, GetPropString(plan, prop))
                : null;
            _planJobNoSnapshot = e.Row.Item is Plan jobPlan && prop == nameof(Plan.JobNo)
                ? (jobPlan, jobPlan.JobNo)
                : null;
        }

        private void Dg_Requisitions_CurrentCellChanged(object sender, EventArgs e)
            => UpdateCurrentRowHighlight(dg_requisitions, ref _lastReqHighlightRow);

        private void Dg_Plans_CurrentCellChanged(object sender, EventArgs e)
            => UpdateCurrentRowHighlight(dg_plans, ref _lastPlanHighlightRow);

        /// <summary>
        /// 当前单元格变化时高亮其所在行（与单元格选中效果同时显示，两色区分）
        /// </summary>
        private static void UpdateCurrentRowHighlight(DataGrid grid, ref DataGridRow lastRow)
        {
            if (lastRow != null)
            {
                lastRow.ClearValue(DataGridRow.BackgroundProperty);
                lastRow = null;
            }
            if (grid.CurrentCell.IsValid && grid.CurrentCell.Item != null
                && grid.ItemContainerGenerator.ContainerFromItem(grid.CurrentCell.Item) is DataGridRow row)
            {
                // 动态资源引用：跟随当前主题的 TableRowSelectedBrush，切换主题自动刷新
                row.SetResourceReference(DataGridRow.BackgroundProperty, "TableRowSelectedBrush");
                lastRow = row;
            }
        }

        private void Dg_Requisitions_LoadingRow(object sender, DataGridRowEventArgs e)
        {
            e.Row.Header = (e.Row.GetIndex() + 1).ToString();
        }

        private void Dg_Plans_LoadingRow(object sender, DataGridRowEventArgs e)
        {
            e.Row.Header = (e.Row.GetIndex() + 1).ToString();
        }

        /* ###############################  单元格编辑结束  ################################ */

        /// <summary>
        /// 领退表开始编辑时的快照：回线RT工令列绑定是 PropertyChanged，值在输入时就已写入记录，
        /// 校验失败时单靠 e.Cancel 不会回滚，需要用它把原值还原回去
        /// </summary>
        private (Requisition item, string returnRtOrder)? _reqEditSnapshot;

        private void Dg_Requisitions_BeginningEdit(object sender, DataGridBeginningEditEventArgs e)
        {
            _reqEditSnapshot = e.Row.Item is Requisition req && e.Column.SortMemberPath == nameof(Requisition.ReturnRtOrder)
                ? (req, req.ReturnRtOrder)
                : null;
        }

        private void Dg_Requisitions_CellEditEnding(object sender, DataGridCellEditEndingEventArgs e)
        {
            if (e.Row.Item is not Requisition req)
            {
                return;
            }
            // 回线RT工令：格式（RTAH + 4位年月 + 至少2位编号，可以为空）与重号校验，
            // 不合法则还原原值并撤销本次编辑
            if (e.Column.SortMemberPath == nameof(Requisition.ReturnRtOrder))
            {
                string error = _vm.ValidateReturnRtOrder(req.ReturnRtOrder, req);
                if (error != null)
                {
                    if (_reqEditSnapshot is { } snapshot && ReferenceEquals(snapshot.item, req))
                    {
                        req.ReturnRtOrder = snapshot.returnRtOrder;
                    }
                    _reqEditSnapshot = null;
                    _ = MessageBoxEx.Show(error, LanguageService.Get("Cap_FormatValidationFailed"));
                    e.Cancel = true;
                    return;
                }
            }
            _reqEditSnapshot = null;
            _vm.NotifyPendingChanged();
            _vm.StatusMessage = _vm.PendingText;
        }

        private void Dg_Plans_CellEditEnding(object sender, DataGridCellEditEndingEventArgs e)
        {
            if (e.Row.Item is not Plan plan)
            {
                return;
            }
            // 校验字典/格式字段
            string column = e.Column.SortMemberPath;
            if (column == "JobNo")
            {
                string error = _vm.ValidateField("JobNo", plan.JobNo);
                if (error != null)
                {
                    _ = MessageBoxEx.Show(error, LanguageService.Get("Cap_FormatValidationFailed"));
                    e.Cancel = true;
                    return;
                }
                // 工作编号不能与表格里其它记录重复（含尚未提交的修改）；
                // 绑定是 PropertyChanged，值在输入时就已写进记录，改重了要还原原值
                if (_planJobNoSnapshot is { } jobNoSnap && ReferenceEquals(jobNoSnap.item, plan)
                    && !string.Equals(jobNoSnap.jobNo?.Trim(), plan.JobNo?.Trim(), StringComparison.OrdinalIgnoreCase)
                    && _vm.IsJobNoTaken(plan.JobNo, plan.Id))
                {
                    string entered = plan.JobNo?.Trim();
                    plan.JobNo = jobNoSnap.jobNo;
                    _planJobNoSnapshot = null;
                    _ = MessageBoxEx.Show(string.Format(LanguageService.Get("Msg_JobNoTakenInListFormat"), entered),
                        LanguageService.Get("Cap_Info"));
                    e.Cancel = true;
                    _vm.NotifyPendingChanged();
                    return;
                }
            }
            _planJobNoSnapshot = null;
            if (column == "Status")
            {
                string error = _vm.ValidateField("Status", plan.Status);
                if (error != null)
                {
                    _ = MessageBoxEx.Show(error, LanguageService.Get("Cap_ValidationFailed"));
                    e.Cancel = true;
                    return;
                }
            }
            if (column == "TestItem")
            {
                string error = _vm.ValidateField("TestItem", plan.TestItem);
                if (error != null)
                {
                    _ = MessageBoxEx.Show(error, LanguageService.Get("Cap_ValidationFailed"));
                    e.Cancel = true;
                    return;
                }
                // 测试项目联动：同步负责人/试验时间/结束日期
                _vm.AutoFillByTestItem(plan);
            }
            // 机种联动：修改机种名称后带出产品别/客户别（仅填充空字段）
            if (column == "ModelName")
            {
                _vm.AutoFillByModel(plan);
            }

            // 下拉列：选择与原值不同时弹出修改提示（Toast）
            if (PlanComboColumns.Contains(column)
                && _planComboEditSnapshot is { } snap
                && snap.item == plan && snap.prop == column)
            {
                string newVal = GetPropString(plan, column);
                if (!string.Equals(snap.original, newVal, StringComparison.Ordinal))
                {
                    ToastService.Show(string.Format(LanguageService.Get("Toast_ValueChanged"),
                        column, snap.original ?? "", newVal ?? ""), ToastType.Info);
                }
            }
            _planComboEditSnapshot = null;

            _vm.NotifyPendingChanged();
            _vm.StatusMessage = _vm.PendingText;
        }

        /* ###############################  右键单元格定位  ################################ */

        private void Dg_Requisitions_PreviewMouseRightButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (ShowHeaderMenuIfOnHeader(dg_requisitions, e))
            {
                return;
            }
            SelectCellUnderMouse(sender as DataGrid, e);
        }

        private void Dg_Plans_PreviewMouseRightButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (ShowHeaderMenuIfOnHeader(dg_plans, e))
            {
                return;
            }
            SelectCellUnderMouse(sender as DataGrid, e);
        }

        /// <summary>
        /// 右键落在表头上时改为弹出「该列」的排序/筛选菜单（表格自身的行菜单只用于单元格）。
        /// 说明：不通过列头样式挂 ContextMenu——那样会被 DataGrid 级右键菜单截走。
        /// </summary>
        private bool ShowHeaderMenuIfOnHeader(DataGrid grid, MouseButtonEventArgs e)
        {
            if (e.OriginalSource is not DependencyObject source)
            {
                return false;
            }
            DataGridColumnHeader header = FindAncestor<DataGridColumnHeader>(source);
            if (header?.Column == null)
            {
                return false;
            }
            ContextMenu menu = new() { PlacementTarget = header, Placement = PlacementMode.Bottom };
            BuildHeaderMenu(menu, grid, header.Column);
            menu.IsOpen = true;
            e.Handled = true;
            return true;
        }

        /// <summary>
        /// 沿可视树向上查找指定类型的祖先
        /// </summary>
        private static T FindAncestor<T>(DependencyObject node) where T : DependencyObject
        {
            while (node != null)
            {
                if (node is T match)
                {
                    return match;
                }
                node = node is Visual ? VisualTreeHelper.GetParent(node) : LogicalTreeHelper.GetParent(node);
            }
            return null;
        }

        /// <summary>
        /// 右键点击时定位到鼠标所在单元格并设为当前单元格（保证右键菜单操作针对正确的单元格）
        /// </summary>
        private static void SelectCellUnderMouse(DataGrid grid, MouseButtonEventArgs e)
        {
            if (grid == null)
            {
                return;
            }
            System.Windows.DependencyObject dep = e.OriginalSource as System.Windows.DependencyObject;
            while (dep != null && dep is not DataGridCell)
            {
                dep = VisualTreeHelper.GetParent(dep);
            }
            if (dep is DataGridCell cell && cell.DataContext == grid.CurrentItem)
            {
                cell.Focus();
                grid.CurrentCell = new DataGridCellInfo(cell);
            }
        }

        /* ###############################  右键菜单：编辑/删除  ################################ */

        private void Menu_EditRequisition_Click(object sender, RoutedEventArgs e)
        {
            // 仅选择单个单元格时也可进入：优先取右键单元格所在行
            _vm.SelectedRequisition = (dg_requisitions.CurrentCell.Item as Requisition)
                ?? dg_requisitions.SelectedItem as Requisition;
            if (_vm.EditRequisitionCommand.CanExecute(null))
            {
                _vm.EditRequisitionCommand.Execute(null);
            }
        }

        private void Menu_EditPlan_Click(object sender, RoutedEventArgs e)
        {
            _vm.SelectedPlan = (dg_plans.CurrentCell.Item as Plan)
                ?? dg_plans.SelectedItem as Plan;
            if (_vm.EditPlanCommand.CanExecute(null))
            {
                _vm.EditPlanCommand.Execute(null);
            }
        }

        private void Menu_DeleteRequisition_Click(object sender, RoutedEventArgs e)
        {
            if (dg_requisitions.SelectedItem is Requisition req)
            {
                _vm.DeleteRequisitionCommand.Execute(req);
            }
        }

        private void Menu_DeletePlan_Click(object sender, RoutedEventArgs e)
        {
            if (dg_plans.SelectedItem is Plan plan)
            {
                _vm.DeletePlanCommand.Execute(plan);
            }
        }

        /* ###############################  批量登记（工具菜单 + 表格点选）  ################################ */

        /// <summary>
        /// 当前正打开的批量窗口（一次只允许一个批量会话）：
        /// 批量会话期间表格进入「点选」状态——左键单击记录即加入清单，窗口关掉才结束
        /// </summary>
        private Window _batchWindow;

        /// <summary>
        /// 批量动作前的表格编辑权限检查（与单元格编辑、单条动作同一权限），无权限时提示并返回 false
        /// </summary>
        private bool EnsureGridEditPermission()
        {
            if (_vm.CanGridEdit)
            {
                return true;
            }
            _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_NoEditPermission"), LanguageService.Get("Cap_Info"));
            return false;
        }

        /// <summary>工具菜单「批量回线」</summary>
        private void Menu_BatchReturn_Click(object sender, RoutedEventArgs e) => StartRequisitionBatch(RequisitionBatchMode.Return);

        /* ###############################  外部入口（托盘菜单）  ################################ */

        /// <summary>
        /// 窗口首次显示完成后执行外部排队的一次性动作（只执行一次；抛错只记日志，不影响窗口）
        /// </summary>
        private void RunPendingActionOnce()
        {
            Action action = _pendingAction;
            _pendingAction = null;
            if (action == null)
            {
                return;
            }
            try
            {
                action();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "执行托盘菜单排队动作失败");
            }
        }

        /// <summary>外部入口：新增领用（等价于操作菜单的「新增领用」）</summary>
        public void InvokeAddRequisition() => _vm.AddRequisitionCommand.Execute(null);

        /// <summary>外部入口：新增计划（等价于操作菜单的「新增计划」）</summary>
        public void InvokeAddPlan() => _vm.AddPlanCommand.Execute(null);

        /// <summary>外部入口：批量回线（等价于工具菜单的「批量回线」）</summary>
        public void InvokeBatchReturn() => StartRequisitionBatch(RequisitionBatchMode.Return);

        /// <summary>外部入口：回线转移单</summary>
        public void InvokeReturnTransfer() => Btn_ReturnLine_Click(this, new RoutedEventArgs());

        /// <summary>
        /// 工具菜单「筛选待入库」：只把领退表筛成还需要登记入库的记录（含还没回线的），
        /// 不打开批量窗口 —— 逐条在「入库」登记窗口里处理，窗口里点「下一个待入库」接着下一条
        /// </summary>
        private void Menu_FilterStockInPending_Click(object sender, RoutedEventArgs e)
        {
            if (_batchWindow != null)
            {
                // 批量点选进行中：先结束当前批量会话（它的筛选口径不同），避免两套口径混在一起
                _batchWindow.Activate();
                _vm.StatusMessage = LanguageService.Get("Plans_Batch_AlreadyOpen");
                return;
            }
            ActivatePane(PaneRequisitions);
            ApplyPendingStockInFilter();
        }

        /// <summary>「筛选待入库」是否正生效（生效时每登记完一条就重筛，已登记的记录自动退出列表）</summary>
        private bool _stockInPendingFilterActive;

        /// <summary>套用「待入库」筛选（含重新筛选：登记完一条后调用，顺带刷新提示条里的条数）</summary>
        private void ApplyPendingStockInFilter()
        {
            _stockInPendingFilterActive = true;
            _vm.SetRequisitionQuickFilter(r => RequisitionBatchRules.NeedsStockIn(r),
                LanguageService.Get("Plans_Batch_FilterStockInFormat"));
        }

        /// <summary>工具菜单「批量删除」：按当前页签决定删领退记录还是计划记录</summary>
        private void Menu_BatchDelete_Click(object sender, RoutedEventArgs e)
        {
            if (_activePane == PanePlans)
            {
                StartPlanBatchDelete();
                return;
            }
            StartRequisitionBatch(RequisitionBatchMode.Delete);
        }

        /// <summary>
        /// 工具菜单「回线工令编号检查」：扫描领退表的回线RT工令，列出月段与领用日期不符、
        /// 以及不是编号形状的记录（只读提示，不改数据）。
        /// </summary>
        /// <summary>
        /// 工具菜单「ORT 报告检查与打包」：把报告文件夹做两层校验（TestStatus 数量、
        /// Report 齐全且 F6 不早于 Waterfall）→ 打 zip → 出上传清单，供后续上传使用。
        /// 入口放在工具菜单，领退表与计划表共用；默认目录取设置里的报告根目录。
        /// </summary>
        private void Menu_OrtReportCheck_Click(object sender, RoutedEventArgs e)
        {
            if (!_permission.Can("plan.view"))
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_OrtSettingsNeedRole"),
                    LanguageService.Get("Cap_NoPermission"), MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            WindowOrtReportCheck window = new(_appSettings.ReportDir) { Owner = this };
            _ = window.ShowDialog();
        }

        /// <summary>
        /// 工具菜单「ORT 报告上传…」：查 SAP和BAP 的 ORT 测试记录 → 选 zip → 上传到共享并写回 SIM621 → 呈核。
        /// 相当于老程式 C_SIM529 的 Test Report 窗口。
        /// </summary>
        private void Menu_OrtUpload_Click(object sender, RoutedEventArgs e)
        {
            if (!_permission.Can("plan.view"))
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_OrtSettingsNeedRole"),
                    LanguageService.Get("Cap_NoPermission"), MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            Services.OrtUploadService service = App.ServiceProvider.GetRequiredService<Services.OrtUploadService>();
            DatabaseService db = App.ServiceProvider.GetRequiredService<DatabaseService>();
            WindowOrtUpload window = new(service, db) { Owner = this };
            _ = window.ShowDialog();
        }

        /// <summary>工具菜单「ORT e-Lab 主畫面…」：仿 C_SIM529 的 SIM621 记录管理主窗口。</summary>
        private void Menu_OrtElab_Click(object sender, RoutedEventArgs e)
        {
            if (!_permission.Can("plan.view"))
            {
                _ = MessageBoxEx.Show(this, LanguageService.Get("Msg_OrtSettingsNeedRole"),
                    LanguageService.Get("Cap_NoPermission"), MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            // ORT e-Lab 已收进 SAP和BAP 程式統一介面（SAP 環境分組），直接聚焦並選中它
            WindowSpPrograms.ShowSingle(this, ORT一键报告.Models.SpProgramCatalog.OrtElabId);
        }

        /// <summary>
        /// 计划表右键「查找测试记录」：跳到 SAP和BAP 程序的 ORT e-Lab 页面，只按该机种
        /// 查近一年（今天往前一年 ~ 今天）的测试记录，其它查询条件清空、包含未上传的记录。
        /// </summary>
        private void Menu_FindElabRecords_Click(object sender, RoutedEventArgs e)
        {
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                ToastService.Show("请先右键选中一条计划", ToastType.Warning);
                return;
            }
            string model = (plan.ModelName ?? "").Trim();
            if (model.Length == 0)
            {
                ToastService.Show("这条计划没有机种，无法查找测试记录", ToastType.Warning);
                return;
            }
            DateTime today = DateTime.Today;
            WindowSpPrograms.ShowOrtElabSearch(this, model, today.AddYears(-1), today);
        }

        private void Menu_ReturnRtCheck_Click(object sender, RoutedEventArgs e)
        {
            DatabaseService db = App.ServiceProvider.GetRequiredService<DatabaseService>();
            (int scanned, List<ReturnRtCodeIssue> issues) = ReturnRtCodeCheck.Find(db);
            WindowReturnRtCheck window = new(issues, scanned)
            {
                Owner = this
            };
            _ = window.ShowDialog();
        }

        /// <summary>
        /// 工具菜单「看板平台配置」：直接改 ORT 看板的取数条件（日期 / MoType）与高级链接配置。
        /// 权限开放到技术员及以上，与「设置 → ORT 看板取数」是同一份配置（同一个控件、同一份存储）。
        /// </summary>
        private void Menu_OrtSettings_Click(object sender, RoutedEventArgs e)
        {
            if (!_permission.Can("ort.settings"))
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_OrtSettingsNeedRole"),
                    LanguageService.Get("Cap_NoPermission"), MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            WindowOrtSettings window = new() { Owner = this };
            _ = window.ShowDialog();
        }

        /// <summary>
        /// 工具菜单「导入领退表」：选文件 → 导入前自动备份数据库 → 导入 → 刷新。
        /// 权限放到技术员及以上（plan.import），与管理模块里的同名入口效果一致。
        /// </summary>
        private void Menu_ImportRequisition_Click(object sender, RoutedEventArgs e)
        {
            if (!CheckImportAllowed())
            {
                return;
            }
            string file = _pathService.OpenPathDialog(LanguageService.Get("Dlg_SelectReqFile"),
                initPath: _appSettings.RequisitionDir);
            if (file == null)
            {
                return;
            }
            if (!BackupBeforeImport(LanguageService.Get("Plans_Menu_ImportRequisition")))
            {
                return;
            }
            try
            {
                (int added, int updated) = _planExcel.ImportRequisition(file);
                _logger.Info($"导入领退表完成：新增 {added} 条、更新 {updated} 条（{file}）");
                ToastService.Show(string.Format(LanguageService.Get("Plans_ImportRequisitionDone"), added, updated),
                    ToastType.Info);
                _vm.Refresh();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "导入领退表失败");
                _ = MessageBoxEx.Show($"导入领退表失败:\n{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>
        /// 工具菜单「导入计划表」：选文件 → 导入前自动备份数据库 → 导入计划 + 同步字典 → 刷新。
        /// 字典同步（客户 / 产品别 / 机种映射 / 测试项目 / 负责人）与管理模块里的导入保持同一套行为。
        /// </summary>
        private void Menu_ImportSchedule_Click(object sender, RoutedEventArgs e)
        {
            if (!CheckImportAllowed())
            {
                return;
            }
            string file = _pathService.OpenPathDialog(LanguageService.Get("Dlg_SelectPlanFile2"),
                initPath: _appSettings.ScheduleDir);
            if (file == null)
            {
                return;
            }
            if (!BackupBeforeImport(LanguageService.Get("Plans_Menu_ImportSchedule")))
            {
                return;
            }
            try
            {
                (int added, int updated, List<string> unmatched) = _planExcel.ImportSchedule(file);
                (int customers, int products, int mappings) = _adminService.SyncCatalogsFromScheduleFile(file);
                int testItems = _adminService.SyncTestItemsFromScheduleFile(file);
                (int technicians, int rolesAdded) = _adminService.SyncTechniciansFromTestItemOwners();
                _logger.Info($"导入计划表完成：新增 {added} 条、更新 {updated} 条（{file}）");

                string message = $"计划表导入完成: 新增{added}条, 更新{updated}条\n"
                    + $"字典同步: 客户+{customers}, 产品别+{products}, 机种映射+{mappings}, 测试项目+{testItems}";
                if (technicians > 0)
                {
                    message += $"\n已自动登记负责人账号 {technicians} 个";
                }
                if (rolesAdded > 0)
                {
                    message += $"\n已补上技术员身份 {rolesAdded} 个";
                }
                if (unmatched.Count > 0)
                {
                    string list = unmatched.Count > 30
                        ? string.Join("\n", unmatched.GetRange(0, 30)) + $"\n...等共{unmatched.Count}条"
                        : string.Join("\n", unmatched);
                    message += $"\n\n以下 {unmatched.Count} 条备注中未找到工令且工作編號非 Q 开头，未关联到领用数据:\n{list}";
                }
                _ = MessageBoxEx.Show(message, LanguageService.Get("Cap_ImportResult"));
                _vm.Refresh();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "导入计划表失败");
                _ = MessageBoxEx.Show($"导入计划表失败:\n{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>导入前的通用检查：权限 + 没有未提交的表格修改</summary>
        private bool CheckImportAllowed()
        {
            if (!_permission.Can("plan.import"))
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_ImportNeedRole"), LanguageService.Get("Cap_NoPermission"),
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return false;
            }
            if (_vm.HasPendingChanges)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_ImportWithPendingChanges"), LanguageService.Get("Cap_Info"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
            return true;
        }

        /// <summary>
        /// 导入前自动备份数据库：做增量（没有可用基准时服务会自动改做全量）。
        /// 备份失败时默认不继续导入（问一句，用户明确要继续才放行）。
        /// </summary>
        private bool BackupBeforeImport(string actionName)
        {
            try
            {
                DatabaseBackupService backup = App.ServiceProvider.GetRequiredService<DatabaseBackupService>();
                DatabaseBackupResult result = backup.CreateIncrementalBackup($"{actionName}前自动备份");
                if (result.Success)
                {
                    if (result.Created)
                    {
                        ToastService.Show(result.Message, ToastType.Info);
                    }
                    return true;
                }
                _logger.Warn($"导入前自动备份失败：{result.Message}");
                return MessageBoxEx.Show(string.Format(LanguageService.Get("Msg_ImportBackupFailedFormat"), result.Message),
                    LanguageService.Get("Cap_BackupFailed"), MessageBoxButton.YesNo, MessageBoxImage.Warning)
                    == MessageBoxResult.Yes;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "导入前自动备份失败");
                return MessageBoxEx.Show(string.Format(LanguageService.Get("Msg_ImportBackupFailedFormat"), ex.Message),
                    LanguageService.Get("Cap_BackupFailed"), MessageBoxButton.YesNo, MessageBoxImage.Warning)
                    == MessageBoxResult.Yes;
            }
        }

        /// <summary>临时筛选提示条上的「取消筛选」</summary>
        private void Btn_ClearQuickFilter_Click(object sender, RoutedEventArgs e)
        {
            _stockInPendingFilterActive = false;
            _vm.SetRequisitionQuickFilter(null, null);
        }

        /* ###############################  搜索栏（清空 / 最近搜索）  ################################ */

        /// <summary>搜索框里按回车：把当前关键字记进「最近搜索」</summary>
        private void Txt_Search_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                _vm.RememberSearch();
                e.Handled = true;
            }
        }

        /// <summary>「清除」：清空搜索关键字，回到显示全部记录</summary>
        private void Btn_ClearSearch_Click(object sender, RoutedEventArgs e)
        {
            _vm.ClearSearch();
            txt_search.Focus();
        }

        /// <summary>搜索栏右侧「进行中 / 预排测试 / 已结案」徽章：点击按对应状况筛选计划表，再点取消。</summary>
        private void Btn_PlanStatusFilter_Click(object sender, RoutedEventArgs e)
        {
            string kind = (sender as FrameworkElement)?.Tag as string ?? "";
            if (kind.Length == 0)
            {
                return;
            }
            // 徽章在搜索栏右侧，领退表/预领页签也看得到；点击后直接切到计划表，让筛选结果马上可见
            ActivatePane(PanePlans);
            _vm.TogglePlanStatusFilter(kind);
            RefreshHeaderStyles();
        }

        /// <summary>「最近搜索」：点开列出本机保存的历史关键字，选中即套用</summary>
        private void Btn_SearchHistory_Click(object sender, RoutedEventArgs e)
        {
            ContextMenu menu = new();
            if (_vm.SearchHistory.Count == 0)
            {
                menu.Items.Add(new MenuItem
                {
                    Header = LanguageService.Get("Plans_SearchHistoryEmpty"),
                    IsEnabled = false
                });
            }
            else
            {
                foreach (string keyword in _vm.SearchHistory)
                {
                    MenuItem item = new() { Header = keyword, ToolTip = keyword };
                    item.Click += (s, args) =>
                    {
                        _vm.ApplySearchHistory(keyword);
                        txt_search.Focus();
                    };
                    menu.Items.Add(item);
                }
            }
            menu.PlacementTarget = btn_searchHistory;
            menu.Placement = PlacementMode.Bottom;
            menu.IsOpen = true;
        }

        /// <summary>
        /// 开始批量回线/删除：切到领退表 → 把待办记录筛出来（删除不筛）→ 打开批量窗口，
        /// 之后在表格里左键单击记录即逐条加入清单，点窗口「确认」整批写入
        /// </summary>
        private void StartRequisitionBatch(RequisitionBatchMode mode)
        {
            if (!EnsureGridEditPermission())
            {
                return;
            }
            if (_batchWindow != null)
            {
                // 已有批量会话：切过去继续点选（一次只处理一个清单，避免两批记录混在一起）
                _batchWindow.Activate();
                _vm.StatusMessage = LanguageService.Get("Plans_Batch_AlreadyOpen");
                return;
            }
            ActivatePane(PaneRequisitions);
            WindowRequisitionBatch window = new(mode);
            window.Confirmed += ApplyRequisitionBatch;
            window.Closed += (s, e) => EndRequisitionBatch();
            _batchWindow = window;
            SetQuickFilterForBatch(mode);
            dg_requisitions.SelectionChanged += Dg_Requisitions_BatchPick;
            dg_requisitions.PreviewMouseLeftButtonDown += Dg_Requisitions_BatchPickMouse;
            // 打开前表格里已经选中的记录直接带进清单
            window.AddRecords(dg_requisitions.SelectedItems.OfType<Requisition>());
            window.PlaceNearOwner(this);
            window.Show();
            _vm.StatusMessage = _vm.QuickFilterHint ?? LanguageService.Get("Plans_Batch_DeletePickHint");
        }

        /// <summary>开始批量标记删除计划记录（计划表没有待办筛选，直接点选）</summary>
        private void StartPlanBatchDelete()
        {
            if (!EnsureGridEditPermission())
            {
                return;
            }
            if (_batchWindow != null)
            {
                _batchWindow.Activate();
                _vm.StatusMessage = LanguageService.Get("Plans_Batch_AlreadyOpen");
                return;
            }
            ActivatePane(PanePlans);
            WindowPlanBatchDelete window = new();
            window.Confirmed += ApplyPlanBatchDelete;
            window.Closed += (s, e) => EndPlanBatchDelete();
            _batchWindow = window;
            dg_plans.SelectionChanged += Dg_Plans_BatchPick;
            dg_plans.PreviewMouseLeftButtonDown += Dg_Plans_BatchPickMouse;
            window.AddRecords(dg_plans.SelectedItems.OfType<Plan>());
            window.PlaceNearOwner(this);
            window.Show();
            _vm.StatusMessage = LanguageService.Get("Plans_Batch_PlanDeletePickHint");
        }

        /// <summary>
        /// 批量登记时表格自动筛选的口径：只留「真正还缺这一步」的记录
        /// （待回线 = 单体去向入库且还没登记回线日期）
        /// </summary>
        private void SetQuickFilterForBatch(RequisitionBatchMode mode)
        {
            // 批量会话改用它自己的口径，逐条登记用的「待入库」筛选随之作废
            _stockInPendingFilterActive = false;
            if (mode == RequisitionBatchMode.Delete)
            {
                // 删除没有「待办」口径：清单里点哪条标记哪条，不改变表格筛选
                _vm.SetRequisitionQuickFilter(null, null);
                return;
            }
            _vm.SetRequisitionQuickFilter(
                r => RequisitionBatchRules.MatchesQuickFilter(mode, r),
                LanguageService.Get("Plans_Batch_FilterReturnFormat"));
        }

        /// <summary>表格里左键选中的记录立即加入批量清单（同一条只加一次）</summary>
        private void Dg_Requisitions_BatchPick(object sender, SelectionChangedEventArgs e)
        {
            if (_batchWindow is WindowRequisitionBatch window)
            {
                window.AddRecords(dg_requisitions.SelectedItems.OfType<Requisition>());
            }
        }

        /// <summary>计划表里左键选中的记录立即加入批量删除清单</summary>
        private void Dg_Plans_BatchPick(object sender, SelectionChangedEventArgs e)
        {
            if (_batchWindow is WindowPlanBatchDelete window)
            {
                window.AddRecords(dg_plans.SelectedItems.OfType<Plan>());
            }
        }

        /// <summary>
        /// 批量点选（鼠标兜底）：左键单击表格里的任意位置都按「点中那一行」加入清单，
        /// 不依赖表格的选中语义（单元格选中、行头选中都命中同一条记录）
        /// </summary>
        private void Dg_Requisitions_BatchPickMouse(object sender, MouseButtonEventArgs e)
        {
            if (_batchWindow is not WindowRequisitionBatch window || e.OriginalSource is not DependencyObject source)
            {
                return;
            }
            DataGridRow row = FindAncestor<DataGridRow>(source);
            if (row?.Item is Requisition req)
            {
                window.AddRecords([req]);
            }
        }

        /// <summary>批量点选（鼠标兜底，计划表）</summary>
        private void Dg_Plans_BatchPickMouse(object sender, MouseButtonEventArgs e)
        {
            if (_batchWindow is not WindowPlanBatchDelete window || e.OriginalSource is not DependencyObject source)
            {
                return;
            }
            DataGridRow row = FindAncestor<DataGridRow>(source);
            if (row?.Item is Plan plan)
            {
                window.AddRecords([plan]);
            }
        }

        /// <summary>批量窗口确认：把窗口里填的值写到清单中的每条记录（暂存，「提交保存」后生效）</summary>
        private void ApplyRequisitionBatch(WindowRequisitionBatch window)
        {
            switch (window.Mode)
            {
                case RequisitionBatchMode.Return:
                    foreach (Requisition req in window.Targets)
                    {
                        req.ReturnDate = window.ReturnDate;
                        // 回线数量：没登记过的按领用数量记（与单条回线窗口的默认值一致）
                        if (string.IsNullOrWhiteSpace(req.ReturnQty))
                        {
                            req.ReturnQty = req.OutQty;
                        }
                    }
                    _vm.StatusMessage = string.Format(LanguageService.Get("Plans_Msg_BatchReturnAppliedFormat"),
                        window.Targets.Count, window.SkippedCount);
                    _logger.Info($"批量回线登记：写入 {window.Targets.Count} 条，跳过 {window.SkippedCount} 条，回线日期={window.ReturnDate:yyyy/M/d}");
                    break;
                default:
                    _vm.DeleteRequisitions(window.Targets);
                    _vm.StatusMessage = string.Format(LanguageService.Get("Plans_Msg_BatchDeleteAppliedFormat"), window.Targets.Count);
                    _logger.Info($"批量标记删除领退记录：{window.Targets.Count} 条");
                    break;
            }
            _vm.NotifyPendingChanged();
        }

        /// <summary>批量窗口确认：整批标记删除计划记录</summary>
        private void ApplyPlanBatchDelete(WindowPlanBatchDelete window)
        {
            _vm.DeletePlans(window.Targets);
            _vm.StatusMessage = string.Format(LanguageService.Get("Plans_Msg_BatchDeleteAppliedFormat"), window.Targets.Count);
            _logger.Info($"批量标记删除计划记录：{window.Targets.Count} 条");
        }

        /// <summary>批量会话结束（窗口关闭/取消/确认后都会走到）：退订点选、清掉临时筛选与表格选中</summary>
        private void EndRequisitionBatch()
        {
            dg_requisitions.SelectionChanged -= Dg_Requisitions_BatchPick;
            dg_requisitions.PreviewMouseLeftButtonDown -= Dg_Requisitions_BatchPickMouse;
            _batchWindow = null;
            _stockInPendingFilterActive = false;
            // 表格里可能还留着没结束的单元格编辑，先收掉再刷新（否则 CollectionView 拒绝 Refresh）
            EndGridEdit(dg_requisitions);
            _vm.SetRequisitionQuickFilter(null, null);
            dg_requisitions.UnselectAll();
        }

        /// <summary>计划表批量删除会话结束</summary>
        private void EndPlanBatchDelete()
        {
            dg_plans.SelectionChanged -= Dg_Plans_BatchPick;
            dg_plans.PreviewMouseLeftButtonDown -= Dg_Plans_BatchPickMouse;
            _batchWindow = null;
            EndGridEdit(dg_plans);
            dg_plans.UnselectAll();
        }

        /// <summary>
        /// 收掉表格上还没结束的单元格编辑事务：处于 AddNew/EditItem 事务时刷新视图会被拒绝
        /// （批量窗口关闭会触发一次刷新，此时若用户刚点开过单元格编辑器就会抛异常）
        /// </summary>
        private void EndGridEdit(DataGrid grid)
        {
            try
            {
                if (grid == null)
                {
                    return;
                }
                _ = grid.CancelEdit(DataGridEditingUnit.Cell);
                _ = grid.CancelEdit(DataGridEditingUnit.Row);
            }
            catch (Exception ex)
            {
                _logger.Warn($"结束表格编辑事务失败: {ex.Message}");
            }
        }

        /* ###############################  右键菜单：回线 / 入库（仅领退表）  ################################ */

        /// <summary>右键命中的领退记录（优先当前单元格所在行，其次选中行）</summary>
        private Requisition CurrentRequisition
            => (dg_requisitions.CurrentCell.Item as Requisition) ?? dg_requisitions.SelectedItem as Requisition;

        /// <summary>
        /// 右键「回线」：打开回线登记窗口，确认后把日期写入该条领退记录的回线日期。
        /// 只改内存里的记录（暂存），点「提交保存」时才入库并写变更日志。
        /// </summary>
        private void Menu_RequisitionReturn_Click(object sender, RoutedEventArgs e)
        {
            Requisition req = CurrentRequisition;
            if (!CanApplyInlineEdit(req))
            {
                return;
            }
            // 单体去向与操作分支一致：报废的记录不能回线（回线属于入库分支）
            if (req.Disposition != RequisitionDispositionKind.StockIn)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_OpBlockedDispositionScrap"), LanguageService.Get("Cap_Info"));
                return;
            }
            WindowRequisitionReturn window = new(req) { Owner = this };
            if (window.ShowDialog() != true)
            {
                return;
            }
            _vm.SelectedRequisition = req;
            req.ReturnDate = window.ReturnDate;
            // 回线数量：窗口里可编辑，默认为领用数量（留空时也按领用数量记）
            req.ReturnQty = string.IsNullOrWhiteSpace(window.ReturnQty) ? req.OutQty : window.ReturnQty;
            _vm.NotifyPendingChanged();
            _vm.StatusMessage = string.Format(LanguageService.Get("Plans_Msg_ReturnAppliedFormat"),
                window.ReturnDate.ToString("yyyy/M/d"));
            _logger.Info($"回线登记：{req.RequisitionNo} 回线日期={window.ReturnDate:yyyy/M/d} 回线数量={req.ReturnQty}");
        }

        /// <summary>
        /// 右键「入库」：打开入库登记窗口，确认后把入库单据/数量/日期写入该条领退记录（同样走暂存）。
        /// 窗口里点「下一个待入库」时接着选中并打开下一条待入库记录的登记窗口，直到取消或没有下一条。
        /// </summary>
        private void Menu_RequisitionStockIn_Click(object sender, RoutedEventArgs e)
        {
            Requisition req = CurrentRequisition;
            if (!CanApplyInlineEdit(req))
            {
                return;
            }
            while (req != null)
            {
                if (!RegisterStockIn(req, out bool goNext) || !goNext)
                {
                    return;
                }
                req = NextPendingStockIn(req);
                if (req == null)
                {
                    _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_StockInNoMorePending"), LanguageService.Get("Cap_Info"));
                    return;
                }
                // 下一条先选中并滚动到可见处，再打开它的入库窗口
                _vm.SelectedRequisition = req;
                dg_requisitions.ScrollIntoView(req);
            }
        }

        /// <summary>
        /// 打开入库登记窗口并写回该条记录：返回 false 表示窗口被取消或这条不能入库（结束流程）；
        /// <paramref name="goNext"/> 为 true 表示用户点了窗口里的「下一个待入库」
        /// </summary>
        private bool RegisterStockIn(Requisition req, out bool goNext)
        {
            goNext = false;
            // 报废去向/已报废/未回线都不能入库：与单条分支限制、批量窗口同一套判定
            if (RequisitionBatchRules.StockInBlockReason(req) is string blocked)
            {
                _ = MessageBoxEx.Show(blocked, LanguageService.Get("Cap_Info"));
                return false;
            }
            // S/N 为附件形式时展示文件名/路径，便于确认是哪一笔
            string snText = !string.IsNullOrWhiteSpace(req.SN) ? req.SN : req.SnFilePath;
            WindowRequisitionStockIn window = new(req, snText) { Owner = this };
            if (window.ShowDialog() != true)
            {
                return false;
            }
            _vm.SelectedRequisition = req;
            req.StockInNo = window.StockInNo;
            req.StockInQty = window.StockInQty;
            req.StockInDate = window.StockInDate;
            _vm.NotifyPendingChanged();
            _vm.StatusMessage = string.Format(LanguageService.Get("Plans_Msg_StockInAppliedFormat"),
                $"{window.StockInNo} / {window.StockInQty} / {window.StockInDate:yyyy/M/d}");
            _logger.Info($"入库登记：{req.RequisitionNo} 单号={window.StockInNo} 数量={window.StockInQty} 日期={window.StockInDate:yyyy/M/d}");
            goNext = window.NextRequested;
            // 正在用「筛选待入库」：重筛一次，刚登记完的记录就退出列表，提示条里的条数同步刷新
            if (_stockInPendingFilterActive)
            {
                ApplyPendingStockInFilter();
            }
            return true;
        }

        /// <summary>
        /// 表格当前视图里的「下一条待入库记录」：从当前这条往后找，找不到再从视图开头绕一圈
        /// （视图顺序与用户看到的一致；未回线/已报废的记录登记不了，不算待入库，会被跳过）
        /// </summary>
        private Requisition NextPendingStockIn(Requisition current)
        {
            List<Requisition> rows = [.. dg_requisitions.Items.OfType<Requisition>()];
            int index = current == null ? -1 : rows.IndexOf(current);
            for (int i = index + 1; i < rows.Count; i++)
            {
                if (RequisitionBatchRules.CanRegisterStockIn(rows[i]))
                {
                    return rows[i];
                }
            }
            for (int i = 0; i <= index && i < rows.Count; i++)
            {
                if (RequisitionBatchRules.CanRegisterStockIn(rows[i]))
                {
                    return rows[i];
                }
            }
            return null;
        }

        /// <summary>
        /// 回线/入库这类"直接改表格记录"的操作要先有表格编辑权限（与单元格编辑、删除一致），
        /// 并已选中一条记录；不满足时给出提示并返回 false
        /// </summary>
        private bool CanApplyInlineEdit(Requisition req)
        {
            if (req == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_SelectRequisition"), LanguageService.Get("Cap_Info"));
                return false;
            }
            return EnsureGridEditPermission();
        }

        /* ###############################  右键菜单：报废登记 / 查看流程  ################################ */

        /// <summary>
        /// 右键「报废登记」：打开报废登记窗口（必须提供序列号清单并与领用清单完全核对，
        /// 异常不能继续）。技术员及以上把报废字段写入记录（暂存，“提交保存”后生效）；
        /// 普通用户克隆记录填入报废字段后提交审核（审核通过时由 ReviewService 写回）。
        /// </summary>
        private void Menu_RequisitionScrap_Click(object sender, RoutedEventArgs e)
        {
            Requisition req = CurrentRequisition;
            if (req == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_SelectRequisition"), LanguageService.Get("Cap_Info"));
                return;
            }
            if (!_vm.CanEdit)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_NoEditPermission"), LanguageService.Get("Cap_Info"));
                return;
            }
            // 单体去向与操作分支一致：入库的记录不能报废
            if (req.Disposition != RequisitionDispositionKind.Scrap)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_OpBlockedDispositionStockIn"), LanguageService.Get("Cap_Info"));
                return;
            }
            // 流程依赖：报废与回线入库是分开的（整笔只走一条分支），已登记入库不能再报废
            if (req.StockInDate != null || !string.IsNullOrWhiteSpace(req.StockInNo))
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_ScrapAfterStockIn"), LanguageService.Get("Cap_Info"));
                return;
            }
            bool needsReview = _vm.NeedsReview;
            if (needsReview && req.Id <= 0)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Msg_SaveBeforeScrapReview"), LanguageService.Get("Cap_Info"));
                return;
            }
            string snText = !string.IsNullOrWhiteSpace(req.SN) ? req.SN : req.SnFilePath;
            WindowRequisitionScrap window = new(App.ServiceProvider.GetRequiredService<DatabaseService>(), req, needsReview, snText)
            {
                Owner = this
            };
            if (window.ShowDialog() != true)
            {
                return;
            }
            _vm.SelectedRequisition = req;
            if (needsReview)
            {
                // 普通用户：克隆记录填入报废字段后提交审核（报废物料清单随 payload 一起流转）
                Requisition payload = CloneRequisition(req);
                payload.ScrapNo = window.ScrapNo;
                payload.ScrapQty = window.ScrapQty;
                payload.ScrapDate = window.ScrapDate;
                payload.ScrapSnText = window.ScrapSnText;
                payload.ScrapSnFilePath = window.ScrapSnFilePath;
                App.ServiceProvider.GetRequiredService<ReviewService>()
                    .SubmitRequisitionRequest("报废", payload, req.Id,
                        App.ServiceProvider.GetRequiredService<IPermissionService>().CurrentUser);
                _vm.StatusMessage = LanguageService.Get("Plans_Msg_ScrapSubmitted");
                _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_ScrapSubmitted"), LanguageService.Get("Cap_SubmitSuccess"));
            }
            else
            {
                req.ScrapNo = window.ScrapNo;
                req.ScrapQty = window.ScrapQty;
                req.ScrapDate = window.ScrapDate;
                req.ScrapSnText = window.ScrapSnText;
                req.ScrapSnFilePath = window.ScrapSnFilePath;
                _vm.NotifyPendingChanged();
                _vm.StatusMessage = string.Format(LanguageService.Get("Plans_Msg_ScrapAppliedFormat"),
                    window.ScrapQty, window.ScrapDate.ToString("yyyy/M/d"), window.ScrapSnCount);
                _logger.Info($"报废登记：{req.RequisitionNo} 数量={window.ScrapQty} 日期={window.ScrapDate:yyyy/M/d} 序列号={window.ScrapSnCount}个");
            }
        }

        /// <summary>
        /// 右键「查看流程」（领退表）：一般流程，关联计划/报告夹/报废审核请求一并带上
        /// </summary>
        private void Menu_ViewReqFlow_Click(object sender, RoutedEventArgs e)
        {
            Requisition req = CurrentRequisition;
            if (req == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_SelectRequisition"), LanguageService.Get("Cap_Info"));
                return;
            }
            Plan plan = _vm.FindPlanForRequisition(req);
            FlowViewModel flow = FlowViewModel.BuildGeneral(req, plan,
                plan == null ? null : _vm.FindReportLink(plan.JobNo),
                _vm.FindLatestScrapRequest(req.Id),
                App.ServiceProvider.GetRequiredService<DatabaseService>().ResolveAttachmentPath);
            new WindowFlow(flow) { Owner = this }.ShowDialog();
        }

        /// <summary>
        /// 右键「查看流程」（计划表）：QRT 前缀走其他部门申请测试流程；RT 反查领用记录后走一般流程
        /// </summary>
        private void Menu_ViewPlanFlow_Click(object sender, RoutedEventArgs e)
        {
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_TemplateSelectPlan"), LanguageService.Get("Cap_Info"));
                return;
            }
            FlowViewModel flow;
            if ((plan.JobNo ?? "").StartsWith("QRT", StringComparison.OrdinalIgnoreCase))
            {
                flow = FlowViewModel.BuildExternalTest(plan);
            }
            else
            {
                Requisition req = _vm.FindRequisitionForPlan(plan);
                flow = FlowViewModel.BuildGeneral(req, plan,
                    _vm.FindReportLink(plan.JobNo),
                    _vm.FindLatestScrapRequest(req?.Id ?? 0),
                    App.ServiceProvider.GetRequiredService<DatabaseService>().ResolveAttachmentPath);
            }
            new WindowFlow(flow) { Owner = this }.ShowDialog();
        }

        /* ###############################  右键菜单：单体归还（其他部门申请测试，QRT）  ################################ */

        /// <summary>
        /// 右键「单体归还」：仅其他部门申请测试流程（QRT 工作编号）的计划可用。
        /// 打开归还登记窗口，确认后把归还日期写入该计划记录（暂存，「提交保存」后生效），
        /// 流程查看里「单体归还」步骤随之判定为已完成。
        /// </summary>
        private void Menu_PlanUnitReturn_Click(object sender, RoutedEventArgs e)
        {
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_TemplateSelectPlan"), LanguageService.Get("Cap_Info"));
                return;
            }
            if (!(plan.JobNo ?? "").StartsWith("QRT", StringComparison.OrdinalIgnoreCase))
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_UnitReturnNotQrt"), LanguageService.Get("Cap_Info"));
                return;
            }
            if (!_vm.CanGridEdit)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_NoEditPermission"), LanguageService.Get("Cap_Info"));
                return;
            }
            WindowPlanUnitReturn window = new(plan) { Owner = this };
            if (window.ShowDialog() != true)
            {
                return;
            }
            _vm.SelectedPlan = plan;
            plan.UnitReturnDate = window.UnitReturnDate;
            _vm.NotifyPendingChanged();
            _vm.StatusMessage = string.Format(LanguageService.Get("Plans_Msg_UnitReturnAppliedFormat"),
                window.UnitReturnDate.ToString("yyyy/M/d"));
            _logger.Info($"单体归还登记：{plan.JobNo} 归还日期={window.UnitReturnDate:yyyy/M/d}");
        }

        /* ###############################  右键菜单：转到对应记录（领退表 ↔ 计划表）  ################################ */

        /// <summary>
        /// 右键「转到计划表」（领退表）：按 回线RT工令 / WorkOrder / 机种+日期 匹配对应计划，
        /// 切到计划表 Tab 并定位选中；目标被当前搜索/列筛选隐藏时先清除再定位。
        /// </summary>
        private void Menu_GoToPlan_Click(object sender, RoutedEventArgs e)
        {
            Requisition req = CurrentRequisition;
            if (req == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_SelectRequisition"), LanguageService.Get("Cap_Info"));
                return;
            }
            Plan plan = _vm.FindPlanForRequisition(req);
            if (plan == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_GoToPlanNotFound"), LanguageService.Get("Cap_Info"));
                return;
            }
            if (!_vm.PlansView.Contains(plan))
            {
                // 被当前搜索或列筛选隐藏：显式「转到」应能看到目标，清掉后再定位
                _vm.SearchKeyword = "";
                _vm.ClearAllFilters(true);
                _vm.PlansView.Refresh();
                _vm.UpdateStatusCounts();
                RefreshHeaderStyles();
            }
            ActivatePane(PanePlans);
            _vm.SelectedPlan = plan;
            SelectAndReveal(dg_plans, plan);
        }

        /// <summary>
        /// 右键「转到领退表」（计划表）：按 回线RT工令 / WorkOrder / 机种+日期 匹配对应领退记录，
        /// 切到领退表 Tab 并定位选中；目标被当前搜索/列筛选隐藏时先清除再定位。
        /// </summary>
        private void Menu_GoToReq_Click(object sender, RoutedEventArgs e)
        {
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_TemplateSelectPlan"), LanguageService.Get("Cap_Info"));
                return;
            }
            Requisition req = _vm.FindRequisitionForPlan(plan);
            if (req == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_GoToReqNotFound"), LanguageService.Get("Cap_Info"));
                return;
            }
            if (!_vm.RequisitionsView.Contains(req))
            {
                _vm.SearchKeyword = "";
                _vm.ClearAllFilters(false);
                _vm.RequisitionsView.Refresh();
                RefreshHeaderStyles();
            }
            ActivatePane(PaneRequisitions);
            _vm.SelectedRequisition = req;
            SelectAndReveal(dg_requisitions, req);
        }

        /// <summary>
        /// 选中并定位目标记录：切 Tab 后表格可能尚未布局/虚拟化，滚动与焦点放到 Loaded 优先级回调里执行，
        /// 并同步 CurrentCell，让行选中与单元格选中高亮都可见
        /// </summary>
        private static void SelectAndReveal(DataGrid grid, object item)
        {
            grid.SelectedItem = item;
            grid.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
            {
                grid.SelectedItem = item;
                if (grid.Columns.Count > 0)
                {
                    grid.ScrollIntoView(item, grid.Columns[0]);
                    grid.CurrentCell = new DataGridCellInfo(item, grid.Columns[0]);
                }
                else
                {
                    grid.ScrollIntoView(item);
                }
                grid.Focus();
            }));
        }

        /// <summary>克隆领退记录（报废提审 payload 用）</summary>
        private static Requisition CloneRequisition(Requisition source)
            => Newtonsoft.Json.JsonConvert.DeserializeObject<Requisition>(
                Newtonsoft.Json.JsonConvert.SerializeObject(source));

        /* ###############################  右键菜单：报告对应  ################################ */

        private Plan CurrentPlan => (dg_plans.CurrentCell.Item as Plan) ?? dg_plans.SelectedItem as Plan;

        /// <summary>
        /// 右键「筛选同机种系列」：取所点机种的前 6 个字符填进搜索栏（等同直接在搜索栏输入机种系列），
        /// 由公共搜索同时筛选计划表和领退表。不再只给计划表加后台列筛选，否则领退表不会跟着筛。
        /// </summary>
        private void Menu_FilterSameModelSeries_Click(object sender, RoutedEventArgs e)
        {
            Plan plan = CurrentPlan;
            string series = OrtPlanPairRules.ModelSeriesKey(plan?.ModelName);
            if (series.Length == 0)
            {
                return;
            }
            // 清掉之前可能在计划表生效的「机种名称」列筛选，让搜索栏成为这次同系列筛选的唯一依据；
            // 其它列的筛选保持不动。
            _vm.ClearColumnFilter(true, nameof(Plan.ModelName));
            _vm.SearchKeyword = series;
            _vm.RememberSearch();
            txt_search.Focus();
            txt_search.CaretIndex = txt_search.Text.Length;
            RefreshHeaderStyles();
        }

        private void Menu_CheckPlanCompletion_Click(object sender, RoutedEventArgs e)
        {
            if (_vm.HasPendingChanges)
            {
                ToastService.Show("请先提交保存，再检查报告完成情况", ToastType.Warning);
                return;
            }
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                ToastService.Show("请先右键选中一条计划记录", ToastType.Warning);
                return;
            }
            RunCompletionCheckAsync(new[] { plan }, $"计划 {plan.JobNo} / {plan.ModelName}");
        }

        private void Menu_CheckRequisitionCompletion_Click(object sender, RoutedEventArgs e)
        {
            if (_vm.HasPendingChanges)
            {
                ToastService.Show("请先提交保存，再检查报告完成情况", ToastType.Warning);
                return;
            }
            Requisition current = CurrentRequisition;
            if (current == null)
            {
                ToastService.Show("请先右键选中一条领退记录", ToastType.Warning);
                return;
            }
            List<Plan> plans = _autoUpload.LoadPlans();
            List<Requisition> reqs = _autoUpload.LoadRequisitions();
            Requisition req = reqs.FirstOrDefault(r => r.Id == current.Id);
            if (req == null)
            {
                ToastService.Show("领退记录已不存在", ToastType.Warning);
                return;
            }
            List<Plan> matches = OrtPlanPairing.ResolvedPlansForRequisition(req, plans, reqs);
            if (matches.Count == 0)
            {
                ToastService.Show("这条领退没有对应计划，无法检查报告完成情况", ToastType.Warning);
                return;
            }
            RunCompletionCheckAsync(matches,
                $"领退 {req.RequisitionNo} / {req.ModelName}" + (matches.Count > 1 ? $"（{matches.Count} 条计划）" : ""));
        }

        private void RunCompletionCheckAsync(IReadOnlyList<Plan> plans, string sourceLabel)
        {
            if (plans == null || plans.Count == 0)
            {
                return;
            }
            string key = string.Join(",", plans.Select(p => p.Id));
            if (_completionWindows.TryGetValue(key, out WindowOrtReportCompletion existing))
            {
                if (existing.WindowState == WindowState.Minimized)
                {
                    existing.WindowState = WindowState.Normal;
                }
                existing.Activate();
                return;
            }
            try
            {
                // 只做轻量快照，窗口立即打开；检查/打包/eLab 查询在窗口内异步执行并显示进度
                List<CompletionSnapshot> snapshots = plans.Select(p => new CompletionSnapshot
                {
                    Plan = new Plan { Id = p.Id, JobNo = p.JobNo, ModelName = p.ModelName, TestItem = p.TestItem },
                    Link = _vm.FindReportLink(p.JobNo)
                }).ToList();
                Func<OrtReportCompletionItem, Task> refreshElab = async item =>
                {
                    try
                    {
                        item.ElabPackageExists = false;
                        item.ElabPackageName = "";
                        item.ElabPackageVersion = "";
                        Plan snapshot = plans.FirstOrDefault(p => p.Id == item?.PlanId);
                        if (snapshot == null)
                        {
                            return;
                        }
                        Dictionary<long, OrtReportRecord> latest = await FindElabUploadedPackagesAsync(new[] { snapshot });
                        if (latest.TryGetValue(item.PlanId, out OrtReportRecord existing) && existing != null)
                        {
                            item.ElabPackageExists = true;
                            item.ElabPackageName = existing.FileName ?? "";
                            item.ElabPackageVersion = existing.FileVer ?? "";
                        }
                    }
                    catch (Exception ex)
                    {
                        _logger.Warn(ex, "刷新报告检查时查询 eLab 压缩包失败：planId={0}", item?.PlanId);
                    }
                };
                Func<IProgress<string>, CancellationToken, Task<OrtReportCompletionLoadResult>> loader =
                    (progress, ct) => LoadCompletionResultsAsync(snapshots, progress, ct);
                WindowOrtReportCompletion window = new(sourceLabel, loader, refreshElab);
                window.AutoUploadRequested += async (upload, overwrite) =>
                {
                    if (_silentAutoRunning.Contains(upload.PlanId))
                    {
                        window.AppendUploadLog(upload.PlanId, false, "这条记录正在自动上传，请稍候");
                        return;
                    }
                    window.SetUploading(true, $"正在自动上传：{upload.JobNo}…");
                    try
                    {
                        (bool ok, string message) = await RunSilentAutoAsync(upload.PlanId, null,
                            _vm.FindReportLink(upload.JobNo), overwrite, window);
                        // 成功/失败原因都写进本窗口底部日志；失败原因不再只在会消失的 Toast 里
                        window.AppendUploadLog(upload.PlanId, ok, message);
                        if (ok)
                        {
                            try { await refreshElab(upload); } catch { }
                        }
                    }
                    catch (Exception ex)
                    {
                        _logger.Error(ex, "检查完成情况窗口自动上传异常");
                        window.AppendUploadLog(upload.PlanId, false, "自动上传异常：" + ex.Message);
                    }
                    finally
                    {
                        window.SetUploading(false);
                    }
                };
                window.Closed += async (_, _) =>
                {
                    try
                    {
                        // 若用户在加载途中关闭窗口，等后台检查收尾后再释放，避免同一计划被并发检查两次
                        Task initialLoad = window.InitialLoadTask;
                        if (initialLoad != null)
                        {
                            try { await initialLoad; } catch { }
                        }
                        if (window.ReportStatusChanged)
                        {
                            _vm.Refresh();
                        }
                    }
                    catch (Exception ex)
                    {
                        _logger.Error(ex, "检查报告完成情况失败");
                        ToastService.Show("检查报告完成情况失败：" + ex.Message, ToastType.Warning);
                    }
                    finally
                    {
                        _completionWindows.Remove(key);
                    }
                };
                _completionWindows[key] = window;
                // 非模态显示：检查期间仍可操作计划表/领退表、打开其他记录的检查窗口
                window.Show();
            }
            catch (Exception ex)
            {
                _completionWindows.Remove(key);
                _logger.Error(ex, "检查报告完成情况失败");
                ToastService.Show("检查报告完成情况失败：" + ex.Message, ToastType.Warning);
            }
        }

        /// <summary>窗口异步加载的轻量计划快照（避免在创建窗口前做文件/网络检查）。</summary>
        private sealed class CompletionSnapshot
        {
            public Plan Plan { get; set; }
            public ReportLink Link { get; set; }
        }

        /// <summary>
        /// 窗口打开后才执行的原「打开前检查」逻辑：缓存结果 → 逐条检查/打包 → 回写未通过状态 → 查询 eLab。
        /// 进度文字通过 IProgress 回到窗口 UI；取消时阶段/条目之间立即停止，不把结果应用到已关闭窗口。
        /// </summary>
        private async Task<OrtReportCompletionLoadResult> LoadCompletionResultsAsync(
            IReadOnlyList<CompletionSnapshot> snapshots, IProgress<string> progress, CancellationToken ct)
        {
            var result = new OrtReportCompletionLoadResult();
            OrtReportCompletionItem[] itemSlots = new OrtReportCompletionItem[snapshots.Count];
            List<int> pending = new();
            progress?.Report("正在读取上次检查结果…");
            for (int i = 0; i < snapshots.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                CompletionSnapshot snap = snapshots[i];
                string folder = OrtReportCheckService.ResolveReportFolder(snap.Link);
                if (folder.Length > 0 && System.IO.Directory.Exists(folder))
                {
                    StoredOrtReportCheck cached = OrtReportCheckStore.Load(folder, _db.FreeSql);
                    if (cached?.Result != null)
                    {
                        itemSlots[i] = new OrtReportCompletionItem
                        {
                            PlanId = snap.Plan.Id,
                            JobNo = snap.Plan.JobNo ?? "",
                            Model = snap.Plan.ModelName ?? "",
                            TestProject = snap.Plan.TestItem ?? "",
                            ReportFolder = folder,
                            FolderExists = true,
                            Result = cached.Result,
                            CheckedAt = cached.CheckedAt,
                            CheckedBy = cached.CheckedBy ?? "",
                            FromCache = true,
                        };
                        continue;
                    }
                }
                pending.Add(i);
            }
            if (pending.Count > 0)
            {
                SapSettings completionSettings = SapService.ReadSettings();
                List<OrtReportCompletionItem> freshItems = new();
                for (int j = 0; j < pending.Count; j++)
                {
                    ct.ThrowIfCancellationRequested();
                    int index = pending[j];
                    CompletionSnapshot snap = snapshots[index];
                    progress?.Report($"正在检查并打包报告（{j + 1}/{pending.Count}）：{snap.Plan.JobNo} / {snap.Plan.ModelName}");
                    OrtReportCompletionItem fresh = await Task.Run(() =>
                        OrtReportCheckService.CheckCompletion(snap.Plan, snap.Link, completionSettings), ct);
                    itemSlots[index] = fresh;
                    freshItems.Add(fresh);
                }
                ct.ThrowIfCancellationRequested();
                // 检查完成情况为 No Pass：把对应计划的报告状态改为「进行中」、状况改为 Ongoing。
                // 用数据库里旧记录直接显示时不重复改状态（当时保存检查结果后已经处理过）。
                result.ReportStatusChanged = MarkFailedCompletionStatus(freshItems);
            }
            List<OrtReportCompletionItem> items = itemSlots.Where(x => x != null).ToList();
            ct.ThrowIfCancellationRequested();
            progress?.Report(items.Count > 1
                ? $"正在查询 eLab 已有压缩包（{items.Count} 条计划）…"
                : "正在查询 eLab 已有压缩包…");
            Dictionary<long, OrtReportRecord> existingPackages =
                await FindElabUploadedPackagesAsync(snapshots.Select(s => s.Plan).ToList());
            ct.ThrowIfCancellationRequested();
            foreach (OrtReportCompletionItem item in items)
            {
                if (existingPackages.TryGetValue(item.PlanId, out OrtReportRecord existing) && existing != null)
                {
                    item.ElabPackageExists = true;
                    item.ElabPackageName = existing.FileName ?? "";
                    item.ElabPackageVersion = existing.FileVer ?? "";
                }
            }
            result.Items = items;
            return result;
        }

        /// <summary>
        /// 检查完成情况为 No Pass 的计划：把计划表「报告状态」改成「进行中」（对应 Ongoing），
        /// 完成状况改成 Ongoing；成功/人工通过的计划不动。
        /// </summary>
        private bool MarkFailedCompletionStatus(IReadOnlyList<OrtReportCompletionItem> items)
        {
            List<long> failedIds = (items ?? Array.Empty<OrtReportCompletionItem>())
                .Where(i => i != null && i.PlanId > 0 && i.Result != null && !i.Result.Ok)
                .Select(i => i.PlanId).Distinct().ToList();
            if (failedIds.Count == 0)
            {
                return false;
            }
            try
            {
                OrtReportStatusService status = App.ServiceProvider.GetRequiredService<OrtReportStatusService>();
                status.MarkLocalCheckNotPass(failedIds);
                return true;
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "检查完成情况未通过后更新计划报告状态失败");
                return false;
            }
        }

        /// <summary>
        /// 查 eLab：这些计划里哪些已有压缩包（已上传记录）。查不到/未登录/查询失败时返回空，
        /// 窗口按钮按普通「自动上传」处理；真正的上传前服务还会再查一次 eLab。
        /// </summary>
        private async Task<Dictionary<long, OrtReportRecord>> FindElabUploadedPackagesAsync(IReadOnlyList<Plan> plans)
        {
            var result = new Dictionary<long, OrtReportRecord>();
            try
            {
                if (!_sap.IsLoggedIn)
                {
                    await Task.Run(() => _sap.TryAutoLogin(out _));
                }
                if (!_sap.IsLoggedIn || plans == null || plans.Count == 0)
                {
                    return result;
                }
                HashSet<long> ids = plans.Select(p => p.Id).ToHashSet();
                int tolerance = OrtStartDateRules.NormalizeGraceDays(SapService.ReadSettings().OrtPlanStartToleranceDays);
                return await Task.Run(() =>
                {
                    List<Plan> allPlans = _autoUpload.LoadPlans();
                    List<Requisition> allReqs = _autoUpload.LoadRequisitions();
                    List<Plan> targets = allPlans.Where(p => ids.Contains(p.Id)).ToList();
                    if (targets.Count == 0)
                    {
                        return new Dictionary<long, OrtReportRecord>();
                    }
                    List<DateTime> dates = targets.Where(p => p.StartDate.HasValue)
                        .Select(p => p.StartDate.Value.Date).ToList();
                    string dateFrom = dates.Count > 0 ? dates.Min().ToString("yyyyMMdd") : "";
                    string dateTo = dates.Count > 0 ? dates.Max().AddDays(tolerance).ToString("yyyyMMdd") : "";
                    List<OrtReportRecord> elabRows = OrtReportStatusService.QueryElabByModels(_sap,
                        targets.Select(p => p.ModelName), dateFrom, dateTo, out string error);
                    if (error.Length > 0)
                    {
                        _logger.Warn("检查完成情况时查询 eLab 失败：" + error);
                        return new Dictionary<long, OrtReportRecord>();
                    }
                    return OrtReportCompletionElabRules.UploadedRecords(targets, allReqs, elabRows, tolerance);
                });
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "检查完成情况时查询 eLab 是否已有压缩包失败");
                return result;
            }
        }

        private async void Menu_AutoUploadPlan_Click(object sender, RoutedEventArgs e)
        {
            if (_vm.HasPendingChanges)
            {
                ToastService.Show("请先提交保存，再自动上传报告", ToastType.Warning);
                return;
            }
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                ToastService.Show("请先右键选中一条计划记录", ToastType.Warning);
                return;
            }
            await RunSilentAutoAsync(plan.Id, null, _vm.FindReportLink(plan.JobNo));
        }

        private async void Menu_AutoUploadRequisition_Click(object sender, RoutedEventArgs e)
        {
            if (_vm.HasPendingChanges)
            {
                ToastService.Show("请先提交保存，再自动上传报告", ToastType.Warning);
                return;
            }
            Requisition current = CurrentRequisition;
            if (current == null)
            {
                ToastService.Show("请先右键选中一条领退记录", ToastType.Warning);
                return;
            }
            List<Plan> plans = _autoUpload.LoadPlans();
            List<Requisition> reqs = _autoUpload.LoadRequisitions();
            Requisition req = reqs.FirstOrDefault(r => r.Id == current.Id);
            if (req == null)
            {
                ToastService.Show("领退记录已不存在", ToastType.Warning);
                return;
            }
            List<Plan> matches = OrtPlanPairing.ResolvedPlansForRequisition(req, plans, reqs);
            if (matches.Count == 0)
            {
                ToastService.Show("这条领退没有对应计划，不能自动上传报告", ToastType.Warning);
                return;
            }
            if (matches.Count > 1)
            {
                new WindowOrtAutoUpload(null, matches.Select(p => p.Id))
                {
                    Owner = this
                }.ShowDialog();
                return;
            }
            Plan plan = matches[0];
            await RunSilentAutoAsync(plan.Id, req.Id, _vm.FindReportLink(plan.JobNo));
        }

        private void Menu_PlanRequisitionPair_Click(object sender, RoutedEventArgs e)
        {
            if (_vm.HasPendingChanges)
            {
                ToastService.Show("请先提交保存，再指定领退配对", ToastType.Warning);
                return;
            }
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                ToastService.Show("请先右键选中一条计划记录", ToastType.Warning);
                return;
            }
            WindowOrtPlanPairing dialog = new(_autoUpload, plan.Id) { Owner = this };
            dialog.ShowDialog();
            if (dialog.Changed)
            {
                _vm.Refresh();
                ToastService.Show($"已更新 {plan.JobNo} 的领退配对", ToastType.Success);
            }
        }

        private void Menu_PlanPairingCheck_Click(object sender, RoutedEventArgs e)
        {
            if (_vm.HasPendingChanges)
            {
                ToastService.Show("请先提交保存，再检查领退配对", ToastType.Warning);
                return;
            }
            WindowOrtPlanPairing dialog = new(_autoUpload) { Owner = this };
            dialog.ShowDialog();
            if (dialog.Changed)
            {
                _vm.Refresh();
            }
        }

        private async void Menu_PlanElabRecord_Click(object sender, RoutedEventArgs e)
        {
            if (_vm.HasPendingChanges)
            {
                ToastService.Show("请先提交保存，再指定 eLab 报告", ToastType.Warning);
                return;
            }
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                ToastService.Show("请先右键选中一条计划记录", ToastType.Warning);
                return;
            }
            if (!_autoUpload.IsLoggedIn && !await Task.Run(() => _sap.TryAutoLogin(out _)))
            {
                ToastService.Show("请先登录 SAP和BAP，再指定 eLab 报告", ToastType.Warning);
                return;
            }
            try
            {
                var state = await Task.Run(() =>
                {
                    List<Plan> plans = _autoUpload.LoadPlans();
                    List<Requisition> reqs = _autoUpload.LoadRequisitions();
                    Plan fresh = plans.FirstOrDefault(p => p.Id == plan.Id);
                    if (fresh == null) return new { Plan = (Plan)null, Candidates = new List<OrtReportRecord>(), Error = "计划记录已不存在" };
                    OrtPlanPairingResult pairing = OrtPlanPairing.Resolve(fresh, plans, reqs);
                    string sn = pairing.IsResolved ? OrtPlanPairRules.FirstLine(pairing.Requisition.SN) : "";
                    List<OrtReportRecord> rows = _sap.QueryElabRecords(fresh.ModelName, "", "", "", sn, "",
                        "00000000", "99999999", false, 5000);
                    if (rows.Count == 0 && sn.Length > 0)
                    {
                        rows = _sap.QueryElabRecords(fresh.ModelName, "", "", "", "", "",
                            "00000000", "99999999", false, 5000);
                    }
                    List<OrtReportRecord> candidates = rows
                        .Where(r => r != null && OrtPlanPairRules.SameText(r.PartNo, fresh.ModelName))
                        .OrderByDescending(r => OrtElabMatchRules.ReportMentionsJob(r, fresh.JobNo))
                        .ThenByDescending(r => r.StartDate, StringComparer.Ordinal)
                        .Take(500).ToList();
                    return new { Plan = fresh, Candidates = candidates, Error = candidates.Count == 0 ? "没有查到该机种可选的 eLab 报告" : "" };
                });
                if (state.Plan == null || state.Error.Length > 0)
                {
                    ToastService.Show("无法指定 eLab 报告：" + state.Error, ToastType.Warning);
                    return;
                }
                WindowOrtElabRecordPicker picker = new(state.Plan, state.Candidates) { Owner = this };
                if (picker.ShowDialog() != true)
                {
                    return;
                }
                bool saved = _autoUpload.SaveManualElabRow(plan.Id,
                    picker.ClearRequested ? null : picker.ChosenRowId, out string error);
                if (!saved)
                {
                    ToastService.Show("保存 eLab 报告选择失败：" + error, ToastType.Warning);
                    return;
                }
                _vm.Refresh();
                ToastService.Show(picker.ClearRequested
                    ? $"已清除 {plan.JobNo} 的人工 eLab 记录，恢复自动匹配"
                    : $"已为 {plan.JobNo} 指定 eLab 记录 ROWID {picker.ChosenRowId}", ToastType.Success);
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "指定 eLab 报告失败");
                ToastService.Show("指定 eLab 报告失败：" + ex.Message, ToastType.Warning);
            }
        }

        private async Task<(bool ok, string message)> RunSilentAutoAsync(long planId, long? requisitionId,
            ReportLink link, bool overwrite = false, Window dialogOwner = null)
        {
            if (_silentAutoRunning.Contains(planId))
            {
                ToastService.Show("这条记录正在自动上传，请稍候", ToastType.Info);
                return (false, "这条记录正在自动上传，请稍候");
            }
            if (!_autoUpload.IsLoggedIn)
            {
                // 首次打开计划表时后台自动登录可能还没完成/被跳过：真正上传前再试一次本机凭据
                bool autoLoggedIn = await Task.Run(() => _sap.TryAutoLogin(out _));
                if (!autoLoggedIn)
                {
                    ToastService.Show("请先登录 SAP和BAP，再自动上传报告", ToastType.Warning);
                    return (false, "请先登录 SAP和BAP，再自动上传报告");
                }
            }
            SapSettings settings = SapService.ReadSettings();
            if (!OrtUploadSettingsRules.IsComplete(settings))
            {
                // 不是只弹提示：直接打开「ORT 上传预设」窗口，用户填好并按保存后继续本次自动上传
                string missing = OrtUploadSettingsRules.MissingUsers(settings);
                ToastService.Show($"请先填写{missing}，已为你打开「ORT 上传预设」窗口", ToastType.Info);
                WindowOrtUploadSettings dialog = new() { Owner = dialogOwner ?? this };
                if (dialog.ShowDialog() != true)
                {
                    ToastService.Show("未保存上传预设，自动上传已取消", ToastType.Warning);
                    return (false, "未保存上传预设，自动上传已取消");
                }
                settings = SapService.ReadSettings();
                if (!OrtUploadSettingsRules.IsComplete(settings))
                {
                    string stillMissing = OrtUploadSettingsRules.MissingUsers(settings);
                    ToastService.Show($"已保存，但{stillMissing}仍未填写，自动上传没有执行", ToastType.Warning);
                    return (false, $"已保存，但{stillMissing}仍未填写，自动上传没有执行");
                }
            }
            _ = _silentAutoRunning.Add(planId);
            try
            {
                bool elabChoiceAsked = false;
                while (true)
                {
                    var prep = await Task.Run(() =>
                    {
                        List<Plan> plans = _autoUpload.LoadPlans();
                        List<Requisition> reqs = _autoUpload.LoadRequisitions();
                        Plan found = plans.FirstOrDefault(p => p.Id == planId);
                        OrtPlanPairingResult pairing = found == null
                            ? new OrtPlanPairingResult { State = OrtPlanPairingState.NoCandidate, Reason = "计划记录已不存在" }
                            : OrtPlanPairing.Resolve(found, plans, reqs);
                        return new { Plan = found, Pairing = pairing };
                    });
                    if (prep.Plan == null)
                    {
                        ToastService.Show("自动上传未完成：" + prep.Pairing.Reason, ToastType.Warning);
                        return (false, prep.Pairing.Reason);
                    }
                    if (!prep.Pairing.IsResolved)
                    {
                        WindowOrtPlanPairing pairingDialog = new(_autoUpload, planId) { Owner = dialogOwner ?? this };
                        pairingDialog.ShowDialog();
                        if (pairingDialog.Changed)
                        {
                            _vm.Refresh();
                            continue;   // 保存人工绑定后重新解析，再继续这次上传
                        }
                        ToastService.Show("领退配对未明确：" + prep.Pairing.Reason, ToastType.Warning);
                        return (false, "领退配对未明确：" + prep.Pairing.Reason);
                    }
                    Requisition chosenReq = prep.Pairing.Requisition;
                    if (requisitionId.HasValue && chosenReq.Id != requisitionId.Value)
                    {
                        string mismatch = $"计划 {prep.Plan.JobNo} 当前配对到领退 {chosenReq.RequisitionNo}，与所选领退不一致；请先在「领退配对…」确认";
                        ToastService.Show(mismatch, ToastType.Warning);
                        return (false, mismatch);
                    }
                    OrtAutoRunOutcome outcome = null;
                    for (int attempt = 0; ; attempt++)
                    {
                        try
                        {
                            outcome = await Task.Run(() =>
                                _autoUpload.RunSinglePlan(prep.Plan, chosenReq, link, settings, overwrite: overwrite));
                            break;
                        }
                        catch (Exception ex) when (attempt == 0 && DatabaseService.IsRecoverableSqliteError(ex))
                        {
                            // 网络共享偶发中断会留下失效的数据库连接句柄：清理连接池、重新打开（会自动回滚热日志）后重试一次
                            _logger.Warn(ex, $"右键自动上传遇到数据库 I/O 错误，正在恢复数据库连接并重试一次：planId={planId}");
                            ToastService.Show("数据库连接刚被中断，正在自动重新连接并重试上传…", ToastType.Info);
                            bool recovered = await Task.Run(() => _db.TryRecoverFromIoError(ex.Message));
                            if (!recovered)
                            {
                                throw;
                            }
                        }
                    }
                    if (outcome.ElabAmbiguous && !elabChoiceAsked && outcome.ElabCandidates.Count > 0)
                    {
                        elabChoiceAsked = true;
                        WindowOrtElabRecordPicker picker = new(prep.Plan, outcome.ElabCandidates) { Owner = dialogOwner ?? this };
                        if (picker.ShowDialog() != true)
                        {
                            ToastService.Show("未选择 eLab 报告，已取消自动上传：" + outcome.Message, ToastType.Warning);
                            return (false, "未选择 eLab 报告，已取消自动上传：" + outcome.Message);
                        }
                        bool saved = _autoUpload.SaveManualElabRow(planId,
                            picker.ClearRequested ? null : picker.ChosenRowId, out string saveError);
                        if (!saved)
                        {
                            ToastService.Show("保存 eLab 报告选择失败：" + saveError, ToastType.Warning);
                            return (false, "保存 eLab 报告选择失败：" + saveError);
                        }
                        _vm.Refresh();
                        continue;   // 用刚选定的 ROWID 重新走一次上传
                    }
                    _logger.Info($"右键自动上传 {planId}：ok={outcome.Ok} inserted={outcome.Inserted} "
                                 + $"uploaded={outcome.Uploaded}，{outcome.Message}");
                    ToastService.Show(outcome.Ok ? "自动上传完成：" + outcome.Message : "自动上传未完成：" + outcome.Message,
                        outcome.Ok ? ToastType.Success : ToastType.Warning);
                    _vm.Refresh();
                    return (outcome.Ok, outcome.Message);
                }
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "右键自动上传异常");
                string message = DatabaseService.IsRecoverableSqliteError(ex)
                    ? "数据库连接暂时中断，已自动重新连接仍失败；请稍后重试，或关闭本程序重新打开。"
                    : ex.Message;
                ToastService.Show("自动上传失败：" + message, ToastType.Warning);
                return (false, message);
            }
            finally
            {
                _ = _silentAutoRunning.Remove(planId);
            }
        }

        /// <summary>
        /// 指定目录作为当前计划记录的报告文件夹：打开文件夹选择框 → 校验确为该记录的报告文件夹 → 保存为手动指定。
        /// 校验规则见 ReportFolderBinding（Report 子目录 / 顶层概览 Excel / 机种 / RT 工令）。
        /// </summary>
        private void Menu_AssignReportFolder_Click(object sender, RoutedEventArgs e)
        {
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                _ = MessageBoxEx.Show("请先选择一条计划记录。", "指定报告文件夹", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            ReportLink current = _vm.FindReportLink(plan.JobNo);
            string init = null;
            if (current != null && !string.IsNullOrWhiteSpace(current.ReportDir))
            {
                string parent = System.IO.Path.GetDirectoryName(current.ReportDir);
                init = System.IO.Directory.Exists(parent) ? parent : current.ReportDir;
            }
            if (string.IsNullOrWhiteSpace(init) || !System.IO.Directory.Exists(init))
            {
                init = _appSettings.ReportDir;
            }
            string dir = _pathService.OpenPathDialog("指定目录作为报告文件夹", "", init, true);
            if (string.IsNullOrWhiteSpace(dir))
            {
                return;
            }
            ReportLink assigned = _vm.SetManualReportLink(plan, dir, out string error);
            if (assigned == null)
            {
                _ = MessageBoxEx.Show(error ?? "所选目录不是这条记录的报告文件夹。", "指定报告文件夹",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            string folder = System.IO.Path.GetDirectoryName(assigned.ReportDir) ?? assigned.ReportDir;
            ToastService.Show($"已将 {plan.JobNo} 的报告文件夹指定为：{folder}", ToastType.Success);
        }

        private void Menu_OpenReportFolder_Click(object sender, RoutedEventArgs e)
        {
            ToastService.WarnIfReportPathEmpty();
            Plan plan = CurrentPlan;
            ReportLink link = plan == null ? null : _vm.FindReportLink(plan.JobNo);
            if (link == null || !System.IO.Directory.Exists(link.ReportDir))
            {
                _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_FolderNotFound"), LanguageService.Get("Cap_Info"));
                return;
            }
            try
            {
                System.Diagnostics.Process.Start("explorer.exe", $"\"{link.ReportDir}\"");
            }
            catch (Exception ex)
            {
                _ = MessageBoxEx.Show($"打开失败:\n{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        private void Menu_OpenReportOverview_Click(object sender, RoutedEventArgs e)
        {
            ToastService.WarnIfReportPathEmpty();
            Plan plan = CurrentPlan;
            ReportLink link = plan == null ? null : _vm.FindReportLink(plan.JobNo);
            if (link == null || !System.IO.File.Exists(link.OverviewFile))
            {
                _ = MessageBoxEx.Show(LocalizationHelper.Get("Msg_OverviewNotFound"), LanguageService.Get("Cap_Info"));
                return;
            }
            try
            {
                System.Diagnostics.Process.Start(link.OverviewFile);
            }
            catch (Exception ex)
            {
                _ = MessageBoxEx.Show($"打开失败:\n{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>
        /// 打开一键报告，并将选中的计划记录（含对应领退数据）携带到报告服务；
        /// 同时构建预填的 BurnInReportModel 实例，下游生成报告时可直接使用该模型。
        /// </summary>
        private void Menu_OpenMainReport_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Plan plan = CurrentPlan;
                if (plan == null)
                {
                    return;
                }
                ReportService reportService = App.ServiceProvider.GetRequiredService<ReportService>();
                reportService.MatchedPlan = plan;
                Requisition req = _vm.FindRequisitionForPlan(plan);
                reportService.MatchedRequisition = req;
                // 该计划绑定的报告文件夹：报告页的测试信息/测试图片改为从这里按报告类型读取
                reportService.MatchedReportDir = _vm.FindReportLink(plan.JobNo)?.ReportDir;
                // 标记"从计划表进入"，并清掉上一次的预填结果，避免残留串味
                reportService.EnteredFromPlan = true;
                reportService.UUTInfos = null;
                reportService.PrefilledReportModel = null;

                // 报告类型文件检查：缺失的类型提示用户；表头信息随后只用报告文件夹里读到的，
                // 读不到就置空（只保留计划表+领用表能提供的 序列号/工令/周期/版本）
                List<string> missingTypes = [];
                if (string.IsNullOrWhiteSpace(reportService.MatchedReportDir))
                {
                    missingTypes.AddRange(["Thermal Shock", "Burn In", "EMI"]);
                    _ = MessageBoxEx.Show(
                        "该计划还没有绑定的报告文件夹，表头信息（测试人/审核人/项目名/阶段/图片等）将留空。\n"
                        + "请在设置里配置报告路径后，在计划表界面刷新以重新扫描报告文件夹。",
                        LanguageService.Get("Cap_Warning"), MessageBoxButton.OK, MessageBoxImage.Warning);
                }
                else
                {
                    foreach (string type in new[] { "Thermal Shock", "Burn In", "EMI" })
                    {
                        string typeFile = ORT一键报告.Utils.Report.GetTemplatePath(reportService.MatchedReportDir, type);
                        if (string.IsNullOrWhiteSpace(typeFile) || !File.Exists(typeFile))
                        {
                            missingTypes.Add(type);
                        }
                    }
                    if (missingTypes.Count > 0)
                    {
                        _ = MessageBoxEx.Show(
                            $"绑定的报告文件夹里缺少以下报告：{string.Join("、", missingTypes)}。\n"
                            + "这些报告的表头信息（测试人/审核人/项目名/阶段/图片等）将留空，只填序列号/工令/周期/版本。\n"
                            + $"文件夹：{reportService.MatchedReportDir}",
                            LanguageService.Get("Cap_Warning"), MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }
                _logger.Info($"一键报告：报告文件夹={reportService.MatchedReportDir ?? "(未绑定)"}，缺少的报告={string.Join(",", missingTypes)}");

                // 预填 UUTInfos（用户未读取报告概览时也能让 Tab 有数据）
                // 只携带计划表+领用表能提供的信息：序列号/工令/周期/版本(DC)/测试项目，
                // 表头文字（测试人/审核人/项目名/阶段/描述/图片）一律以绑定的报告文件夹里的报告为准
                List<string> snList = ParseSnLines(req?.SN);
                reportService.UUTInfos = new UUTInfoFromExcel
                {
                    SNs = snList,
                    WorkOrder = req?.WorkOrder ?? "",
                    Revision = req?.Rev ?? "",
                    DC = req?.DC ?? "",
                    // 测试周期：报告文件夹里没有该报告时，表头的"测试周期"用计划表的起止日期
                    TestStart = plan.StartDate,
                    TestItems = string.IsNullOrWhiteSpace(plan.TestItem)
                        ? []
                        : [new TestItemInfo { TestItemName = plan.TestItem, Date = plan.StartDate?.ToString("yyyy/M/d") ?? "" }]
                };

                // 构建 BurnInReportModel（ORT 最常用的 Burn In 报告类型）：
                // 表头只保留计划表能给的"测试周期"（StartDate/EndDate），其余（测试人/审核人/项目名/阶段/
                // 描述/图片）一律以绑定的报告文件夹里的本地报告文件为准，读不到就置空 —— 不再用计划表文案兜底
                int testTimeDays = 7; // Burn In 默认 7 天
                DateTime periodStart = plan.StartDate ?? DateTime.Now;
                ReportHeaderData planHeader = new()
                {
                    TestStart = periodStart,
                    TestEnd = plan.EndDate ?? periodStart.AddDays(testTimeDays)
                };
                string burnInReportFile = ORT一键报告.Utils.Report.GetTemplatePath(reportService.MatchedReportDir, "Burn In");
                ReportHeaderData reportFolderHeader = ORT一键报告.Utils.Report.ReadHeaderData(burnInReportFile, testTimeDays, planHeader);
                if (reportFolderHeader != null)
                {
                    // 报告文件里没写周期时，仍用计划表的周期
                    reportFolderHeader.TestStart = reportFolderHeader.TestStart == default ? planHeader.TestStart : reportFolderHeader.TestStart;
                    _logger.Info($"一键报告表头取自本地报告文件：{burnInReportFile}");
                }
                else
                {
                    _logger.Info("未读到本地报告文件表头，表头除周期外留空");
                }
                BurnInReportModel prefilled = new()
                {
                    Header = reportFolderHeader ?? planHeader,
                    UUTSource = new UUTSourceData
                    {
                        SNs = snList,
                        WorkOrder = req?.WorkOrder,
                        Revision = req?.Rev,
                        DC = req?.DC,
                        TestItems = string.IsNullOrWhiteSpace(plan.TestItem)
                            ? []
                            : [new TestItemInfo { TestItemName = plan.TestItem, Date = plan.StartDate?.ToString("yyyy/M/d") ?? "" }]
                    },
                    RootReportPath = reportService.RootPath,
                    TempPath = reportService.TempPath
                };
                reportService.PrefilledReportModel = prefilled;

                ToastService.WarnIfReportPathEmpty();
                WindowMainReport window = new();
                window.Show();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "从计划表打开一键报告失败");
                _ = MessageBoxEx.Show($"打开一键报告失败：{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>
        /// 右键菜单打开前：该记录已经有报告文件夹时，把入口文案改成「查看报告模板」
        /// </summary>
        private void UpdateTemplateMenuItem()
        {
            Plan plan = CurrentPlan;
            bool hasReport = plan != null
                && !string.IsNullOrWhiteSpace(plan.JobNo)
                && _vm.FindReportLink(plan.JobNo) != null;
            menu_buildTemplate.Header = LanguageService.Get(hasReport ? "Plans_Menu_ViewTemplate" : "Plans_Menu_BuildTemplate");
            menu_buildTemplate.ToolTip = LanguageService.Get(hasReport ? "Plans_ToolTip_ViewTemplate" : "Plans_ToolTip_BuildTemplate");
        }

        /// <summary>
        /// 右键「建立报告模板 / 查看报告模板」：
        /// 还没有报告的记录 → 打开报告模板工具（带该行机种）；
        /// 已经有报告的记录 → 直接打开报告文件夹里的报告文件（多个时让用户选一个）
        /// </summary>
        private void Menu_BuildReportTemplate_Click(object sender, RoutedEventArgs e)
        {
            Plan plan = CurrentPlan;
            if (plan == null)
            {
                _ = MessageBoxEx.Show(LanguageService.Get("Plans_Msg_TemplateSelectPlan"), LanguageService.Get("Cap_Info"));
                return;
            }
            ReportLink link = string.IsNullOrWhiteSpace(plan.JobNo) ? null : _vm.FindReportLink(plan.JobNo);
            if (link != null)
            {
                ViewExistingReportTemplate(plan, link);
                return;
            }
            OpenReportTemplateWindow(plan);
        }

        /// <summary>
        /// 查看已有报告：打开报告文件夹里的报告文件（Excel）；
        /// 文件夹里有多个时弹窗让用户选一个。
        /// </summary>
        private void ViewExistingReportTemplate(Plan plan, ReportLink link)
        {
            List<string> files = FindReportFiles(link.ReportDir);
            if (files.Count == 0)
            {
                _ = MessageBoxEx.Show(string.Format(LanguageService.Get("Plans_Msg_TemplateFileMissing"), link.ReportDir),
                    LanguageService.Get("Cap_Info"));
                return;
            }
            string chosen;
            if (files.Count == 1)
            {
                chosen = files[0];
            }
            else
            {
                chosen = ORT一键报告.Main.Views.WindowListPicker.Pick(this,
                    LanguageService.Get("Dlg_PickReportFile"),
                    string.Format(LanguageService.Get("Dlg_PickReportFileHint"), link.ReportDir),
                    files.Select(f => new ORT一键报告.Main.Views.WindowListPicker.ListItem
                    {
                        Display = Path.GetFileName(f),
                        Value = f
                    }));
            }
            if (string.IsNullOrWhiteSpace(chosen))
            {
                return;
            }
            try
            {
                Process.Start(new ProcessStartInfo(chosen) { UseShellExecute = true });
                _logger.Info($"查看报告模板（{plan.JobNo}）：{chosen}");
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "打开报告文件失败");
                _ = MessageBoxEx.Show($"打开报告文件失败：{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>
        /// 找出报告文件夹里的报告文件：优先 ReportDir 本身，其次其下的 Report 子文件夹；
        /// 排除临时/隐藏文件。
        /// </summary>
        private static List<string> FindReportFiles(string reportDir)
        {
            List<string> result = [];
            if (string.IsNullOrWhiteSpace(reportDir))
            {
                return result;
            }
            string[] extensions = [".xlsx", ".xls", ".xlsm"];
            void Collect(string dir)
            {
                if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir))
                {
                    return;
                }
                try
                {
                    foreach (string file in Directory.GetFiles(dir))
                    {
                        if (Path.GetFileName(file).StartsWith("~$", StringComparison.Ordinal))
                        {
                            continue;   // Excel 打开时的临时文件
                        }
                        if (extensions.Contains(Path.GetExtension(file).ToLowerInvariant()))
                        {
                            result.Add(file);
                        }
                    }
                }
                catch (Exception ex)
                {
                    LogManager.GetCurrentClassLogger().Warn($"枚举报告文件失败 {dir}：{ex.Message}");
                }
            }
            Collect(reportDir);
            if (result.Count == 0)
            {
                Collect(Path.Combine(reportDir, "Report"));
            }
            return result.OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToList();
        }

        /// <summary>
        /// 工具菜单/工具栏的通用入口：打开报告模板工具（不带机种，由用户在窗口里选择）
        /// </summary>
        private void Menu_ReportTemplate_Click(object sender, RoutedEventArgs e) => OpenReportTemplateWindow(null);

        /// <summary>
        /// 工具菜单/工具栏：更新报告状态（重新扫描报告根目录，按两层校验刷新计划表的报告状态与完成狀況）
        /// </summary>
        private async void Menu_RefreshReportLinks_Click(object sender, RoutedEventArgs e)
        {
            if (!_sap.IsLoggedIn && !await Task.Run(() => _sap.TryAutoLogin(out _)))
            {
                ToastService.Show("请先登录 SAP和BAP，再从 eLab 更新报告状态", ToastType.Warning);
                return;
            }
            ToastService.Show("正在从 eLab 更新报告状态…", ToastType.Info);
            try
            {
                OrtReportStatusService status = App.ServiceProvider.GetRequiredService<OrtReportStatusService>();
                (int count, string error) = await Task.Run(() =>
                {
                    int n = status.SyncAll(CancellationToken.None, out string err);
                    return (n, err);
                });
                if (!string.IsNullOrWhiteSpace(error))
                {
                    ToastService.Show("从 eLab 更新报告状态失败：" + error, ToastType.Warning);
                    return;
                }
                _vm.Refresh();
                ToastService.Show($"已从 eLab 更新报告状态：更新 {count} 条", ToastType.Success);
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "从 eLab 更新报告状态失败");
                ToastService.Show("从 eLab 更新报告状态失败：" + ex.Message, ToastType.Warning);
            }
        }

        /// <summary>
        /// 打开报告模板工具；关掉窗口后自动更新一次报告文件夹
        /// （新生成的报告模板文件夹要立刻出现在计划表的"报告"标记上）
        /// </summary>
        private void OpenReportTemplateWindow(Plan plan)
        {
            try
            {
                WindowReportTemplate window = new();
                if (plan != null)
                {
                    window.PrefillFromPlan(plan, _vm.FindRequisitionForPlan(plan));
                }
                window.Closed += (s, e) =>
                {
                    try
                    {
                        _vm.RequestReportScan();
                    }
                    catch (Exception ex)
                    {
                        _logger.Warn($"自动更新报告文件夹失败: {ex.Message}");
                    }
                };
                window.Show();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "打开报告模板工具失败");
                _ = MessageBoxEx.Show($"打开报告模板工具失败：{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>
        /// 工具菜单/工具栏：建立计划索引（后台执行，可在其他客户端断点继续）。
        /// 走高耗时任务协调器：若报告扫描/一键报告正在跑，先中断并等其结束再启动。
        /// </summary>
        private async void Menu_PlanIndex_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                PlanIndexService indexService = App.ServiceProvider.GetRequiredService<PlanIndexService>();
                if (indexService.IsRunning)
                {
                    ToastService.Show(LanguageService.Get("PlanIndex_Msg_IndexRunning"), ToastType.Info);
                    return;
                }
                string root = _appSettings.ReportDir;
                if (string.IsNullOrWhiteSpace(root))
                {
                    ToastService.Show(LanguageService.Get("PlanIndex_NoRoot"), ToastType.Warning);
                    return;
                }
                HighCostTaskCoordinator coordinator = App.ServiceProvider.GetRequiredService<HighCostTaskCoordinator>();
                string user = App.ServiceProvider.GetRequiredService<IPermissionService>().CurrentUser;
                PlanIndexRunResult result = null;
                await coordinator.RequestStartAsync(LanguageService.Get("PlanIndex_Build"), async ct =>
                {
                    // 计划索引自身有落库的断点继续机制，这里仅在其执行期间持有协调器占用；
                    // 用户点「停止」或别的任务要抢占时，通过 indexService.RequestStop 让它收尾
                    using System.Threading.CancellationTokenRegistration registration = ct.Token.Register(indexService.RequestStop);
                    result = await indexService.RunAsync(root, user);
                });
                if (result != null)
                {
                    ToastService.Show(string.IsNullOrWhiteSpace(result.Message)
                        ? LanguageService.Get("PlanIndex_Msg_OtherClient")
                        : result.Message, result.Started ? ToastType.Info : ToastType.Warning);
                }
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "建立计划索引失败");
                _ = MessageBoxEx.Show(string.Format(LanguageService.Get("PlanIndex_Msg_IndexFailedFormat"), ex.Message),
                    LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>
        /// 解析 SN 字符串（支持多行换行）为 SN 列表
        /// </summary>
        private static List<string> ParseSnLines(string snText)
        {
            if (string.IsNullOrWhiteSpace(snText))
            {
                return [];
            }
            return snText.Split(['\n', '\r'], StringSplitOptions.RemoveEmptyEntries)
                .Select(s => s.Trim())
                .Where(s => s.Length > 0)
                .ToList();
        }

        /* ###############################  右键菜单：复制/粘贴  ################################ */

        private void Menu_CopyReqRow_Click(object sender, RoutedEventArgs e)
        {
            if (dg_requisitions.SelectedItem is Requisition req)
            {
                Clipboard.SetText(RequisitionToTsv(req));
            }
        }

        private void Menu_CopyPlanRow_Click(object sender, RoutedEventArgs e)
        {
            if (dg_plans.SelectedItem is Plan plan)
            {
                Clipboard.SetText(PlanToTsv(plan));
            }
        }

        private void Menu_CopyReqCell_Click(object sender, RoutedEventArgs e)
        {
            if (dg_requisitions.CurrentCell.Column != null && CurrentRequisition is { } req)
            {
                Clipboard.SetText(PlanFieldText.RequisitionText(req, dg_requisitions.CurrentCell.Column.SortMemberPath) ?? "");
            }
        }

        private void Menu_CopyPlanCell_Click(object sender, RoutedEventArgs e)
        {
            if (dg_plans.CurrentCell.Column != null && CurrentPlan is { } plan)
            {
                Clipboard.SetText(PlanFieldText.PlanText(plan, dg_plans.CurrentCell.Column.SortMemberPath) ?? "");
            }
        }

        private void Menu_PasteReq_Click(object sender, RoutedEventArgs e)
        {
            if (!_vm.CanGridEdit)
            {
                return;
            }
            string text = Clipboard.GetText();
            if (string.IsNullOrWhiteSpace(text))
            {
                return;
            }
            if (dg_requisitions.CurrentItem is not Requisition start)
            {
                return;
            }
            string[][] rows = ParseTsv(text);
            List<DataGridColumn> columns = dg_requisitions.Columns.ToList();
            int startCol = dg_requisitions.CurrentCell.Column?.DisplayIndex ?? 0;
            int startRow = dg_requisitions.Items.IndexOf(start);
            for (int i = 0; i < rows.Length; i++)
            {
                int rowIndex = startRow + i;
                if (rowIndex >= dg_requisitions.Items.Count)
                {
                    break;
                }
                if (dg_requisitions.Items[rowIndex] is not Requisition target)
                {
                    continue;
                }
                for (int j = 0; j < rows[i].Length; j++)
                {
                    int colIndex = startCol + j;
                    if (colIndex >= columns.Count)
                    {
                        break;
                    }
                    string field = columns[colIndex].SortMemberPath;
                    string oldReturnRt = target.ReturnRtOrder;
                    string error = SetRequisitionFieldValue(target, field, rows[i][j]);
                    if (error != null)
                    {
                        // 校验不通过的值不留在记录里（回线RT工令还原为粘贴前的值）
                        if (field == nameof(Requisition.ReturnRtOrder))
                        {
                            target.ReturnRtOrder = oldReturnRt;
                        }
                        _ = MessageBoxEx.Show($"{columns[colIndex].Header}: {error}", LanguageService.Get("Cap_PasteValidationFailed"));
                    }
                }
            }
            _vm.NotifyPendingChanged();
        }

        private void Menu_PastePlan_Click(object sender, RoutedEventArgs e)
        {
            if (!_vm.CanGridEdit)
            {
                return;
            }
            string text = Clipboard.GetText();
            if (string.IsNullOrWhiteSpace(text))
            {
                return;
            }
            if (dg_plans.CurrentItem is not Plan start)
            {
                return;
            }
            string[][] rows = ParseTsv(text);
            List<DataGridColumn> columns = dg_plans.Columns.ToList();
            int startCol = dg_plans.CurrentCell.Column?.DisplayIndex ?? 0;
            int startRow = dg_plans.Items.IndexOf(start);
            for (int i = 0; i < rows.Length; i++)
            {
                int rowIndex = startRow + i;
                if (rowIndex >= dg_plans.Items.Count)
                {
                    break;
                }
                if (dg_plans.Items[rowIndex] is not Plan target)
                {
                    continue;
                }
                for (int j = 0; j < rows[i].Length; j++)
                {
                    int colIndex = startCol + j;
                    if (colIndex >= columns.Count)
                    {
                        break;
                    }
                    string error = SetPlanFieldValue(target, columns[colIndex].SortMemberPath, rows[i][j]);
                    if (error != null)
                    {
                        _ = MessageBoxEx.Show($"{columns[colIndex].Header}: {error}", LanguageService.Get("Cap_PasteValidationFailed"));
                    }
                }
            }
            _vm.NotifyPendingChanged();
        }

        private static string[][] ParseTsv(string text)
        {
            string[] lines = text.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
            string[][] rows = new string[lines.Length][];
            for (int i = 0; i < lines.Length; i++)
            {
                rows[i] = lines[i].Split('\t');
            }
            return rows;
        }

        private static string RequisitionToTsv(Requisition r)
            => string.Join("\t",
                r.RequisitionDate?.ToString("yyyy/M/d"), r.RequisitionNo, r.ModelName, r.OutQty,
                r.SN ?? r.SnFilePath, r.DC, r.Rev, r.WorkOrder, r.ReturnRtOrder, r.ReturnQty,
                r.LineNo, r.ReturnDate?.ToString("yyyy/M/d"), r.StockInNo, r.StockInQty,
                r.StockInDate?.ToString("yyyy/M/d"), r.Remark);

        private static string PlanToTsv(Plan p)
            => string.Join("\t",
                p.JobNo, p.Product, p.Customer, p.ModelName, p.Stage, p.TestItem, p.SampleSize,
                p.TestPeriod, p.Owner, p.StartDate?.ToString("yyyy/M/d"), p.EndDate?.ToString("yyyy/M/d"),
                p.Status, p.Remark);

        private string SetRequisitionFieldValue(Requisition r, string field, string value)
        {
            if (value == "")
            {
                value = null;
            }
            switch (field)
            {
                case nameof(Requisition.RequisitionDate): r.RequisitionDate = ParseDate(value); break;
                case nameof(Requisition.RequisitionNo): r.RequisitionNo = value; break;
                case nameof(Requisition.ModelName): r.ModelName = value; break;
                case nameof(Requisition.OutQty): r.OutQty = value; break;
                case nameof(Requisition.SN): r.SN = value; break;
                case nameof(Requisition.DC): r.DC = value; break;
                case nameof(Requisition.Rev): r.Rev = value; break;
                case nameof(Requisition.WorkOrder): r.WorkOrder = value; break;
                case nameof(Requisition.ReturnRtOrder): r.ReturnRtOrder = value; break;
                case nameof(Requisition.ReturnQty): r.ReturnQty = value; break;
                case nameof(Requisition.LineNo): r.LineNo = value; break;
                case nameof(Requisition.ReturnDate): r.ReturnDate = ParseDate(value); break;
                case nameof(Requisition.StockInNo): r.StockInNo = value; break;
                case nameof(Requisition.StockInQty): r.StockInQty = value; break;
                case nameof(Requisition.StockInDate): r.StockInDate = ParseDate(value); break;
                case nameof(Requisition.Remark): r.Remark = value; break;
            }
            // 回线RT工令粘贴后同样要过格式与重号校验
            return field == nameof(Requisition.ReturnRtOrder) ? _vm.ValidateReturnRtOrder(value, r) : null;
        }

        private string SetPlanFieldValue(Plan p, string field, string value)
        {
            if (value == "")
            {
                value = null;
            }
            switch (field)
            {
                case nameof(Plan.JobNo): p.JobNo = value; break;
                case nameof(Plan.Product): p.Product = value; break;
                case nameof(Plan.Customer): p.Customer = value; break;
                case nameof(Plan.ModelName): p.ModelName = value; break;
                case nameof(Plan.Stage): p.Stage = value; break;
                case nameof(Plan.TestItem): p.TestItem = value; break;
                case nameof(Plan.SampleSize): p.SampleSize = value; break;
                case nameof(Plan.TestPeriod): p.TestPeriod = value; break;
                case nameof(Plan.Owner): p.Owner = value; break;
                case nameof(Plan.StartDate): p.StartDate = ParseDate(value); break;
                case nameof(Plan.EndDate): p.EndDate = ParseDate(value); break;
                case nameof(Plan.Status): p.Status = value; break;
                case nameof(Plan.ReportStatus): p.ReportStatus = value; break;
                case nameof(Plan.Remark): p.Remark = value; break;
            }
            return _vm.ValidateField(field switch
            {
                nameof(Plan.JobNo) => "JobNo",
                nameof(Plan.Status) => "Status",
                nameof(Plan.TestItem) => "TestItem",
                nameof(Plan.Product) => "Product",
                nameof(Plan.Customer) => "Customer",
                nameof(Plan.Stage) => "Stage",
                _ => ""
            }, value);
        }

        private static DateTime? ParseDate(string text)
        {
            if (text == null)
            {
                return null;
            }
            return DateTime.TryParseExact(text, ["yyyy/M/d", "yyyy/M/d H:mm:ss", "yyyy-M-d"],
                CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime dt) ? dt : null;
        }

        /* ###############################  排序（列头点击已关闭，统一走菜单）  ################################ */

        /// <summary>领退表当前的用户排序键（空 = 默认顺序）；按列表顺序逐列比较，多列并存。</summary>
        private readonly List<SortKeySpec> _reqSortKeys = new();

        /// <summary>计划表当前的用户排序键（空 = 默认顺序：按 RT/工作编号数字部分降序）；多列并存。</summary>
        private readonly List<SortKeySpec> _planSortKeys = new();

        private List<SortKeySpec> GetSortKeys(DataGrid grid) =>
            ReferenceEquals(grid, dg_plans) ? _planSortKeys : _reqSortKeys;

        private static int FindSortKey(IReadOnlyList<SortKeySpec> keys, string property)
        {
            for (int i = 0; i < keys.Count; i++)
            {
                if (string.Equals(keys[i].Property, property, StringComparison.OrdinalIgnoreCase))
                {
                    return i;
                }
            }
            return -1;
        }

        /// <summary>右键菜单「排序」：只有计划表有（领退表的排序/列菜单已并入表头右键）</summary>
        private void Menu_ContextSort_SubmenuOpened(object sender, RoutedEventArgs e)
        {
            if (sender is MenuItem item)
            {
                BuildSortMenu(item, (item.Tag as string) == "plan" ? dg_plans : dg_requisitions);
            }
        }

        /// <summary>
        /// 构建排序菜单：默认顺序 + 各可排序字段 + 多列排序提示。
        /// 点未排序的字段 = 追加到排序末尾（先点的列优先）；点已排序的字段 = 切换该列升降序、位置不变；
        /// 「默认顺序」清除所有排序键。改方向/追加不会清掉其它列。
        /// 字段来自列的 SortMemberPath，菜单文字直接用已本地化的列头，已选字段后面显示 [第几列↑/↓]。
        /// </summary>
        private void BuildSortMenu(MenuItem parent, DataGrid grid)
        {
            if (parent == null)
            {
                return;
            }
            if (grid == null)
            {
                // 当前是「预领」页签：窗口菜单里的排序不适用（各表格有自己的右键菜单）
                parent.Items.Clear();
                return;
            }
            List<SortKeySpec> keys = GetSortKeys(grid);

            parent.Items.Clear();
            MenuItem defaultItem = new()
            {
                Header = LanguageService.Get("Sort_Default"),
                IsCheckable = true,
                IsChecked = keys.Count == 0
            };
            defaultItem.Click += (s, e) => ApplySort(grid, null, ListSortDirection.Descending);
            parent.Items.Add(defaultItem);
            parent.Items.Add(new Separator());

            foreach (DataGridColumn column in grid.Columns)
            {
                string property = column.SortMemberPath;
                if (string.IsNullOrWhiteSpace(property))
                {
                    continue;
                }
                int index = FindSortKey(keys, property);
                string suffix = index >= 0
                    ? $"  [{index + 1}{(keys[index].Direction == ListSortDirection.Ascending ? "↑" : "↓")}]"
                    : "";
                MenuItem item = new()
                {
                    Header = (column.Header?.ToString() ?? property) + suffix,
                    IsCheckable = true,
                    IsChecked = index >= 0
                };
                string captured = property;
                item.Click += (s, e) => ToggleColumnSort(grid, captured);
                parent.Items.Add(item);
            }
        }

        /// <summary>
        /// 在排序列表末尾追加一列，或更新已存在列的升降序（位置保持不变）。
        /// 已排序列不会被清掉，所以连续点不同列 = 多列并存排序，先点的列优先。
        /// </summary>
        private void ApplySort(DataGrid grid, string property, ListSortDirection direction)
        {
            List<SortKeySpec> keys = GetSortKeys(grid);
            if (string.IsNullOrWhiteSpace(property))
            {
                keys.Clear();
            }
            else
            {
                int index = FindSortKey(keys, property);
                if (index >= 0)
                {
                    keys[index] = new SortKeySpec(keys[index].Property, direction);
                }
                else
                {
                    keys.Add(new SortKeySpec(property, direction));
                }
            }
            ApplySortKeys(grid);
        }

        /// <summary>窗口排序菜单里点一列：未排序则追加（升序），已排序则只切换该列升降序。</summary>
        private void ToggleColumnSort(DataGrid grid, string property)
        {
            List<SortKeySpec> keys = GetSortKeys(grid);
            int index = FindSortKey(keys, property);
            if (index < 0)
            {
                ApplySort(grid, property, ListSortDirection.Ascending);
                return;
            }
            ListSortDirection next = keys[index].Direction == ListSortDirection.Ascending
                ? ListSortDirection.Descending
                : ListSortDirection.Ascending;
            ApplySort(grid, property, next);
        }

        private void ApplySortKeys(DataGrid grid)
        {
            if (ReferenceEquals(grid, dg_plans))
            {
                _vm.SetPlanSort(_planSortKeys);
            }
            else
            {
                _vm.SetRequisitionSort(_reqSortKeys);
            }
        }

        /* ###############################  显示/隐藏列  ################################ */

        private void Menu_PlanColumns_SubmenuOpened(object sender, RoutedEventArgs e)
        {
            BuildColumnMenu(menu_plan_columns, dg_plans);
        }

        private static void BuildColumnMenu(MenuItem parent, DataGrid grid)
        {
            if (parent == null)
            {
                return;
            }
            if (grid == null)
            {
                // 当前是「预领」页签：列显示/隐藏不适用
                parent.Items.Clear();
                return;
            }
            parent.Items.Clear();
            foreach (DataGridColumn column in grid.Columns)
            {
                MenuItem item = new()
                {
                    Header = column.Header?.ToString(),
                    IsCheckable = true,
                    IsChecked = column.Visibility == Visibility.Visible
                };
                DataGridColumn captured = column;
                item.Click += (s, e) =>
                    captured.Visibility = item.IsChecked ? Visibility.Visible : Visibility.Collapsed;
                parent.Items.Add(item);
            }
        }

        /* ###############################  回线转移单  ################################ */

        private void Btn_ReturnLine_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                WindowReturnLine window = new() { Topmost = true };
                window.Show();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "打开回线转移单失败");
                _ = MessageBoxEx.Show($"打开回线转移单失败:\n{ex.Message}", LanguageService.Get("Cap_Error"));
            }
        }

        /// <summary>
        /// 备注列编辑：回车不插入换行（AcceptsReturn=False，回车交给表格提交并下移），
        /// Alt+回车 在光标处插入一个换行符（多行备注用）。
        /// </summary>
        private void RemarkEdit_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter
                && (Keyboard.Modifiers & ModifierKeys.Alt) == ModifierKeys.Alt
                && sender is TextBox tb)
            {
                int caret = tb.CaretIndex;
                tb.Text = (tb.Text ?? "").Insert(caret, "\n");
                tb.CaretIndex = caret + 1;
                e.Handled = true;   // 不让回车再被表格当作提交处理
            }
        }

        /* ###############################  可浮动 / 可固定的页签  ################################ */

        private const string PaneRequisitions = "requisitions";
        private const string PanePlans = "plans";
        private const string PanePreIssue = "preissue";

        private static readonly string[] AllPanes = [PaneRequisitions, PanePlans, PanePreIssue];

        /// <summary>当前显示在窗口里的页签（按页签条上的排列顺序）</summary>
        private readonly List<string> _visiblePanes = [];

        /// <summary>页签的排列顺序（拖动页签可改；记在本机设置里，下次打开照原样）</summary>
        private readonly List<string> _tabOrder = [];

        /// <summary>浮在窗口外的页签窗口</summary>
        private readonly Dictionary<string, Window> _floatingPanes = new(StringComparer.Ordinal);

        /* 页签拖动：按住页签左右拖 = 改顺序；拖出页签条松手 = 浮出去 */
        private string _dragTabId;
        private Point _dragTabStart;
        private bool _draggingTab;

        /// <summary>当前活动页签</summary>
        private string _activePane = PanePlans;

        /// <summary>窗口正在关闭：浮动窗口被收回时不要再写布局（否则会丢掉记下的浮动状态）</summary>
        private bool _closing;

        /// <summary>预领页签的视图模型</summary>
        private PreIssueViewModel _preVm;

        /// <summary>上次记住的浮动窗口位置（页签 id → "x,y,w,h"）</summary>
        private Dictionary<string, string> _savedBounds = [];

        private FrameworkElement PaneElement(string id) => id switch
        {
            PaneRequisitions => pane_requisitions,
            PanePlans => pane_plans,
            PanePreIssue => pane_preissue,
            _ => null
        };

        private string PaneTitle(string id) => id switch
        {
            PaneRequisitions => LanguageService.Get("Plans_RequisitionTab"),
            PanePlans => LanguageService.Get("Plans_PlanTab"),
            PanePreIssue => LanguageService.Get("PreIssue_Tab"),
            _ => id
        };

        private MenuItem PaneMenu(string id) => id switch
        {
            PaneRequisitions => menu_tab_req,
            PanePlans => menu_tab_plan,
            PanePreIssue => menu_tab_pre,
            _ => null
        };

        /// <summary>
        /// 恢复页签布局：默认只显示计划表，其余从「视图-页签」打开；
        /// 上次浮在窗口外的页签照原位置重新浮出来（记在本机设置里，每台电脑各记各的）。
        /// </summary>
        private void InitTabs()
        {
            PlansTabsLayout layout = null;
            try
            {
                layout = LocalSettingsStore.Read().PlansTabs;
            }
            catch (Exception ex)
            {
                _logger.Warn($"读取页签布局失败（按默认布局）：{ex.Message}");
            }
            _visiblePanes.Clear();
            foreach (string id in layout?.Visible ?? [])
            {
                if (AllPanes.Contains(id) && !_visiblePanes.Contains(id))
                {
                    _visiblePanes.Add(id);
                }
            }
            if (_visiblePanes.Count == 0)
            {
                _visiblePanes.Add(PanePlans);   // 默认只显示计划表
            }
            // 页签顺序：上次拖动的顺序优先，缺的/认不出的按默认顺序补在后面
            _tabOrder.Clear();
            foreach (string id in layout?.Order ?? [])
            {
                if (AllPanes.Contains(id) && !_tabOrder.Contains(id))
                {
                    _tabOrder.Add(id);
                }
            }
            foreach (string id in AllPanes)
            {
                if (!_tabOrder.Contains(id))
                {
                    _tabOrder.Add(id);
                }
            }
            _savedBounds = layout?.Bounds ?? new Dictionary<string, string>();
            _activePane = layout?.Active != null && _visiblePanes.Contains(layout.Active)
                ? layout.Active
                : _visiblePanes[0];

            ApplyPaneVisibility();
            BuildTabBar();

            // 浮出去的页签：重新浮出来（位置用上次记下的）
            foreach (string id in layout?.Floating ?? [])
            {
                if (!AllPanes.Contains(id))
                {
                    continue;
                }
                _savedBounds.TryGetValue(id, out string bounds);
                FloatPane(id, bounds);
            }
            ActivatePane(_activePane, save: false);
        }

        /// <summary>按「显示中 + 是否活动」刷新三个页签元素的可见性</summary>
        private void ApplyPaneVisibility()
        {
            foreach (string id in AllPanes)
            {
                FrameworkElement element = PaneElement(id);
                if (element == null)
                {
                    continue;
                }
                // 浮在窗口外的那一个不在 pane_host 里，这里只管留在窗口里的
                if (_floatingPanes.ContainsKey(id))
                {
                    continue;
                }
                element.Visibility = _visiblePanes.Contains(id) && id == _activePane
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }

        /// <summary>重建页签条（每个页签一件：标题 + 浮动 + 关闭）</summary>
        private void BuildTabBar()
        {
            try
            {
                tabbar.Visibility = _visiblePanes.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
                tabbar_items.Children.Clear();
                // _tabOrder 在 InitTabs 里按上次拖动的顺序填好；万一还没初始化就按默认顺序
                IEnumerable<string> order = _tabOrder.Count > 0 ? _tabOrder : AllPanes;
                foreach (string id in order.Where(p => _visiblePanes.Contains(p) || _floatingPanes.ContainsKey(p)))
                {
                    bool floating = _floatingPanes.ContainsKey(id);
                    bool active = id == _activePane && !floating;
                    Border chip = new()
                    {
                        Tag = id,
                        CornerRadius = new CornerRadius(4, 4, 0, 0),
                        Padding = new Thickness(8, 2, 4, 2),
                        Margin = new Thickness(0, 0, 2, 0),
                        Background = active ? FindBrush("CardBackgroundBrush") : Brushes.Transparent,
                        BorderBrush = active ? FindBrush("BorderSubtleBrush") : Brushes.Transparent,
                        BorderThickness = new Thickness(1, 1, 1, 0),
                        ToolTip = LanguageService.Get("Plans_View_TabDragHint")
                    };
                    chip.PreviewMouseLeftButtonDown += TabChip_MouseDown;
                    chip.PreviewMouseMove += TabChip_MouseMove;
                    chip.PreviewMouseLeftButtonUp += TabChip_MouseUp;
                    StackPanel panel = new() { Orientation = Orientation.Horizontal };
                    string capturedId = id;
                    TextBlock label = new()
                    {
                        // 浮在窗口外的页签前面带 ⇱ 标记，点它就切到那个浮动窗口
                        Text = (floating ? "⇱ " : "") + PaneTitle(id),
                        VerticalAlignment = VerticalAlignment.Center,
                        Margin = new Thickness(2, 0, 8, 0),
                        Cursor = Cursors.Hand,
                        FontWeight = active ? FontWeights.Bold : FontWeights.Normal,
                        Foreground = active ? FindBrush("TextPrimaryBrush") : FindBrush("TextSecondaryBrush"),
                        ToolTip = floating ? LanguageService.Get("Plans_View_Dock") : PaneTitle(id)
                    };
                    label.MouseLeftButtonDown += (s, e) =>
                    {
                        // 双击页签 = 浮动出去（和 VS/浏览器里的页签手势一致）
                        if (e.ClickCount == 2)
                        {
                            FloatPane(capturedId);
                        }
                        else
                        {
                            ActivatePane(capturedId);
                        }
                    };
                    panel.Children.Add(label);
                    if (floating)
                    {
                        panel.Children.Add(BuildChipButton("⇲", LanguageService.Get("Plans_View_Dock"),
                            () => DockPane(capturedId)));
                    }
                    else
                    {
                        panel.Children.Add(BuildChipButton("⇱", LanguageService.Get("Plans_View_Float"),
                            () => FloatPane(capturedId)));
                    }
                    panel.Children.Add(BuildChipButton("✕", LanguageService.Get("Plans_View_Hide"),
                        () => HidePane(capturedId)));
                    chip.Child = panel;
                    tabbar_items.Children.Add(chip);
                }
                SyncTabMenuChecks();
            }
            catch (Exception ex)
            {
                _logger.Warn($"重建页签条失败: {ex.Message}");
            }
        }

        /* ------------------ 页签拖动：左右拖改顺序 / 拖出页签条浮空 ------------------ */

        /// <summary>页签按下：只记起点，先不捕获鼠标（否则 ⇱ / ✕ 按钮的点击会被抢掉）</summary>
        private void TabChip_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (sender is FrameworkElement chip && chip.Tag is string id)
            {
                _dragTabId = id;
                _dragTabStart = e.GetPosition(tabbar_items);
                _draggingTab = false;
            }
        }

        /// <summary>移动超过 6px 才算拖动；一旦开始拖动就捕获鼠标，移出页签条也收得到事件</summary>
        private void TabChip_MouseMove(object sender, MouseEventArgs e)
        {
            if (_dragTabId == null || e.LeftButton != MouseButtonState.Pressed)
            {
                return;
            }
            Point now = e.GetPosition(tabbar_items);
            if (!_draggingTab)
            {
                if (Math.Abs(now.X - _dragTabStart.X) < 6 && Math.Abs(now.Y - _dragTabStart.Y) < 6)
                {
                    return;
                }
                _draggingTab = true;
                if (sender is FrameworkElement chip)
                {
                    chip.Cursor = Cursors.SizeAll;
                    chip.Opacity = 0.6;
                    chip.CaptureMouse();
                }
            }
        }

        /// <summary>松手：落在页签条里 = 换顺序；拖到页签条外面 = 浮出去</summary>
        private void TabChip_MouseUp(object sender, MouseButtonEventArgs e)
        {
            if (_dragTabId == null)
            {
                return;
            }
            string id = _dragTabId;
            bool dragging = _draggingTab;
            _dragTabId = null;
            _draggingTab = false;
            // 先算落点再释放鼠标捕获（释放会触发 LostMouseCapture）
            Point point = e.GetPosition(tabbar_items);
            if (sender is FrameworkElement chip && dragging)
            {
                chip.ReleaseMouseCapture();
                chip.Opacity = 1;
                chip.Cursor = Cursors.Hand;
            }
            if (!dragging)
            {
                return;
            }
            if (point.Y < -12 || point.Y > tabbar_items.ActualHeight + 12)
            {
                FloatPane(id);
                return;
            }
            MoveTab(id, TabDropIndex(id, point.X));
        }

        /// <summary>落下位置 → 新的插入下标（按各页签中线判断左右）</summary>
        private int TabDropIndex(string id, double x)
        {
            int index = 0;
            foreach (object child in tabbar_items.Children)
            {
                if (child is not FrameworkElement chip
                    || chip.Tag is not string chipId
                    || chipId == id)
                {
                    continue;
                }
                Point center = chip.TranslatePoint(new Point(chip.ActualWidth / 2, 0), tabbar_items);
                if (x > center.X)
                {
                    index++;
                }
            }
            return index;
        }

        /// <summary>把页签挪到指定位置并记住顺序</summary>
        private void MoveTab(string id, int index)
        {
            List<string> order = _tabOrder.Where(t => t != id).ToList();
            index = Math.Max(0, Math.Min(index, order.Count));
            order.Insert(index, id);
            _tabOrder.Clear();
            _tabOrder.AddRange(order);
            BuildTabBar();
            SaveTabsLayout();
        }

        /// <summary>页签上的小图标按钮（浮动 / 关闭）</summary>
        private Button BuildChipButton(string content, string toolTip, Action click)
        {
            Button button = new()
            {
                Content = content,
                ToolTip = toolTip,
                Padding = new Thickness(3, 0, 3, 0),
                FontSize = 10,
                VerticalAlignment = VerticalAlignment.Center,
                Background = Brushes.Transparent,
                BorderThickness = new Thickness(0),
                Cursor = Cursors.Hand,
                Focusable = false
            };
            button.Click += (s, e) => click();
            return button;
        }

        private Brush FindBrush(string key) => TryFindResource(key) as Brush ?? Brushes.Transparent;

        /// <summary>切到某个页签（浮在窗口外的就先激活它的窗口）</summary>
        private void ActivatePane(string id, bool save = true)
        {
            if (string.IsNullOrEmpty(id) || !AllPanes.Contains(id))
            {
                return;
            }
            if (_floatingPanes.TryGetValue(id, out Window window))
            {
                window.Activate();
                return;
            }
            if (!_visiblePanes.Contains(id))
            {
                _visiblePanes.Add(id);
            }
            _activePane = id;
            ApplyPaneVisibility();
            BuildTabBar();
            if (save && !_closing)
            {
                SaveTabsLayout();
            }
        }

        /// <summary>隐藏页签（至少保留一个；浮在窗口外的先收回再隐藏）</summary>
        private void HidePane(string id)
        {
            if (_floatingPanes.ContainsKey(id))
            {
                DockPane(id);
            }
            if (_visiblePanes.Count <= 1 && _visiblePanes.Contains(id))
            {
                ToastService.Show(LanguageService.Get("Plans_Tabs_KeepOne"), ToastType.Warning);
                return;
            }
            _visiblePanes.Remove(id);
            if (_activePane == id)
            {
                _activePane = _visiblePanes.FirstOrDefault() ?? PanePlans;
            }
            ApplyPaneVisibility();
            BuildTabBar();
            SaveTabsLayout();
        }

        /// <summary>
        /// 页签浮出窗口：把页签内容从窗口里摘下来放进一个独立窗口（仍属于本窗口），
        /// 关掉浮动窗口就自动回到窗口里。
        /// </summary>
        private void FloatPane(string id, string boundsText = null)
        {
            if (!AllPanes.Contains(id) || _floatingPanes.ContainsKey(id))
            {
                if (_floatingPanes.TryGetValue(id, out Window existing))
                {
                    existing.Activate();
                }
                return;
            }
            FrameworkElement element = PaneElement(id);
            if (element == null)
            {
                return;
            }
            pane_host.Children.Remove(element);
            _visiblePanes.Remove(id);

            Window window = new()
            {
                Title = $"{PaneTitle(id)} — {Title}",
                Content = element,
                DataContext = DataContext,
                Owner = this,
                WindowStartupLocation = WindowStartupLocation.Manual,
                Width = 1100,
                Height = 700,
                MinWidth = 640,
                MinHeight = 360,
                ShowInTaskbar = true
            };
            ApplyFloatingBounds(window, boundsText ?? (_savedBounds.TryGetValue(id, out string saved) ? saved : null));
            window.Closing += (s, e) =>
            {
                if (_closing)
                {
                    return;   // 主窗口正在关闭：不用收回
                }
                window.Content = null;
                DockPane(id);
            };
            _floatingPanes[id] = window;
            if (_activePane == id)
            {
                _activePane = _visiblePanes.FirstOrDefault() ?? PanePlans;
            }
            ApplyPaneVisibility();
            BuildTabBar();
            window.Show();
            SaveTabsLayout();
        }

        /// <summary>把浮出去的页签收回窗口</summary>
        private void DockPane(string id)
        {
            if (!_floatingPanes.TryGetValue(id, out Window window))
            {
                return;
            }
            _floatingPanes.Remove(id);
            FrameworkElement element = PaneElement(id);
            window.Content = null;
            if (element != null && element.Parent == null && !pane_host.Children.Contains(element))
            {
                pane_host.Children.Add(element);
            }
            if (!_visiblePanes.Contains(id))
            {
                _visiblePanes.Add(id);
            }
            ActivatePane(id);
        }

        /// <summary>恢复浮动窗口的位置与大小（"x,y,w,h"；认不出就用默认位置）</summary>
        private void ApplyFloatingBounds(Window window, string boundsText)
        {
            Rect screen = SystemParameters.WorkArea;
            double width = Math.Min(1100, screen.Width);
            double height = Math.Min(700, screen.Height);
            double left = screen.Left + (screen.Width - width) / 2;
            double top = screen.Top + (screen.Height - height) / 2;
            if (!string.IsNullOrWhiteSpace(boundsText))
            {
                string[] parts = boundsText.Split(',');
                if (parts.Length == 4
                    && double.TryParse(parts[0], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double x)
                    && double.TryParse(parts[1], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double y)
                    && double.TryParse(parts[2], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double w)
                    && double.TryParse(parts[3], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double h)
                    && w > 200 && h > 150)
                {
                    left = Math.Max(screen.Left, Math.Min(x, screen.Right - 200));
                    top = Math.Max(screen.Top, Math.Min(y, screen.Bottom - 150));
                    width = w;
                    height = h;
                }
            }
            window.Width = width;
            window.Height = height;
            window.Left = left;
            window.Top = top;
        }

        /// <summary>视图菜单里的「页签」勾选状态</summary>
        private void SyncTabMenuChecks()
        {
            foreach (string id in AllPanes)
            {
                MenuItem item = PaneMenu(id);
                if (item != null)
                {
                    item.IsChecked = _visiblePanes.Contains(id) || _floatingPanes.ContainsKey(id);
                }
            }
        }

        /// <summary>视图菜单「页签」：勾选=显示在窗口里，取消=隐藏（至少保留一个）</summary>
        private void Menu_TabToggle_Click(object sender, RoutedEventArgs e)
        {
            if (sender is not MenuItem item || item.Tag is not string id)
            {
                return;
            }
            // IsCheckable 的菜单项在 Click 之前已经把 IsChecked 取反：勾上 = 打开，取消 = 隐藏
            bool shown = _visiblePanes.Contains(id) || _floatingPanes.ContainsKey(id);
            if (item.IsChecked && !shown)
            {
                ActivatePane(id);
            }
            else if (!item.IsChecked && _floatingPanes.ContainsKey(id))
            {
                DockPane(id);           // 浮在窗口外的先收回窗口
            }
            else if (!item.IsChecked && shown)
            {
                HidePane(id);
            }
            else
            {
                SyncTabMenuChecks();
            }
        }

        /// <summary>把页签布局（显示中/活动/浮动位置）记到本机设置</summary>
        private void SaveTabsLayout()
        {
            try
            {
                Dictionary<string, string> bounds = [];
                foreach (KeyValuePair<string, Window> pair in _floatingPanes)
                {
                    Rect rect = pair.Value.WindowState == WindowState.Normal
                        ? new Rect(pair.Value.Left, pair.Value.Top, pair.Value.Width, pair.Value.Height)
                        : pair.Value.RestoreBounds;
                    bounds[pair.Key] = string.Format(System.Globalization.CultureInfo.InvariantCulture,
                        "{0},{1},{2},{3}", (int)rect.X, (int)rect.Y, (int)rect.Width, (int)rect.Height);
                }
                LocalSettingsStore.Update(s => s.PlansTabs = new PlansTabsLayout
                {
                    Order = [.. _tabOrder],
                    Visible = [.. _visiblePanes],
                    Active = _activePane,
                    Floating = [.. _floatingPanes.Keys],
                    Bounds = bounds
                });
            }
            catch (Exception ex)
            {
                _logger.Warn($"保存页签布局失败: {ex.Message}");
            }
        }
        /* ###############################  列顺序与可见性持久化  ################################ */

        private void SaveColumnState()
        {
            try
            {
                Dictionary<string, List<string>> state = new()
                {
                    ["requisitions"] = dg_requisitions.Columns.Select(ColumnKey).ToList(),
                    ["plans"] = dg_plans.Columns.Select(ColumnKey).ToList()
                };
                // 列布局属于"本机设置"，与数据文件夹/登录信息一起存在本机设置文件里
                LocalSettingsStore.Update(s => s.PlansLayout = state);
            }
            catch (Exception ex)
            {
                _logger.Warn($"保存列布局失败: {ex.Message}");
            }
        }

        private static string ColumnKey(DataGridColumn column)
        {
            string order = column.DisplayIndex.ToString("D3");
            string visible = column.Visibility == Visibility.Visible ? "V" : "H";
            string name = column.Header?.ToString() ?? "?";
            // 列宽：只记「绝对像素宽」（XAML 固定宽或用户拖动改过的宽）；星号/自动列留空，恢复时保持其自适应。
            // 宽度追加在末尾，旧的三段式记录（order|visible|name）仍能解析（向后兼容）。
            string width = column.Width.IsAbsolute
                ? ((int)Math.Round(column.Width.Value)).ToString(System.Globalization.CultureInfo.InvariantCulture)
                : "";
            return $"{order}|{visible}|{name}|{width}";
        }

        private void RestoreColumnState()
        {
            try
            {
                Dictionary<string, List<string>> state = LocalSettingsStore.Read().PlansLayout;
                if (state == null || state.Count == 0)
                {
                    return;
                }
                RestoreColumns(state.TryGetValue("requisitions", out List<string> reqKeys) ? reqKeys : null, dg_requisitions);
                RestoreColumns(state.TryGetValue("plans", out List<string> planKeys) ? planKeys : null, dg_plans);
            }
            catch (Exception ex)
            {
                _logger.Warn($"恢复列布局失败: {ex.Message}");
            }
        }

        private static void RestoreColumns(List<string> keys, DataGrid grid)
        {
            if (keys == null)
            {
                return;
            }
            // 解析保存的布局：列名 →（可见性, 显示序号, 列宽）；隐藏列保存的序号是 -1，列宽缺省为 0（表示不设置）。
            // 兼容旧的三段式记录（无列宽）。
            Dictionary<string, (bool Visible, int Order, double Width)> saved = new();
            foreach (string key in keys)
            {
                string[] parts = key.Split('|');
                if (parts.Length < 3)
                {
                    continue;
                }
                _ = int.TryParse(parts[0], out int order);
                double width = parts.Length >= 4
                    && double.TryParse(parts[3], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double w)
                    ? w : 0;
                saved[parts[2]] = (parts[1] == "V", order, width);
            }

            // 1) 先恢复可见性与列宽：保存过的列按其记录设置，新增列（保存里没有）保持默认。
            //    折叠列由 WPF 自动把 DisplayIndex 置为 -1——绝不能手动给列写 DisplayIndex = -1，
            //    否则该列会在下次测量（例如首次切到本页签）时触发 DataGrid 的
            //    ArgumentOutOfRangeException（ValidateDisplayIndex 不接受 -1）。
            foreach (DataGridColumn column in grid.Columns)
            {
                if (saved.TryGetValue(column.Header?.ToString() ?? "?", out (bool Visible, int Order, double Width) s))
                {
                    column.Visibility = s.Visible ? Visibility.Visible : Visibility.Collapsed;
                    if (s.Width > 0)
                    {
                        column.Width = new DataGridLength(s.Width);
                    }
                }
            }

            // 2) 再为所有「可见列」重排 DisplayIndex：保存过的按原显示序号、新增列排在后面，
            //    连续升序赋值，确保可见列序号是 0..可见列数-1（无空洞、无重复、无 -1）。
            //    这一步同时纠正了旧布局序号与升级后列集合错位的问题。
            List<DataGridColumn> visible = grid.Columns
                .Where(c => c.Visibility == Visibility.Visible)
                .OrderBy(c => saved.TryGetValue(c.Header?.ToString() ?? "?", out (bool Visible, int Order, double Width) s) && s.Order >= 0
                    ? s.Order
                    : int.MaxValue)
                .ToList();
            for (int i = 0; i < visible.Count; i++)
            {
                if (visible[i].DisplayIndex != i)
                {
                    visible[i].DisplayIndex = i;
                }
            }
        }
    }
}
