using ORT一键报告.Services;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 预领「导出」的选项框（月排程 / ORT看板 共用）：
    /// 勾选要导出的内容，可以多选，每勾一项就多导出一张工作表。
    /// 互斥只发生在勾选框之间——「全部记录」是不过滤的整份，与其余三项互相取消（勾谁就取消另一方，
    /// 不置灰、也不影响「确定」）；「可领用」与「不领用」是黑名单的两半，可同时勾。
    /// 「确定」只在一条都没勾时不可点，勾了几项都照常可点。
    /// </summary>
    public partial class WindowPreIssueExport : Window
    {
        /// <summary>勾选状态与互斥规则都在这（规则本身有单元测试）</summary>
        private readonly PreIssueExportSelection _selection = new();

        /// <summary>正在按互斥规则回写勾选框，避免相互触发形成回环</summary>
        private bool _applying;

        public WindowPreIssueExport(string kind, string monthText)
        {
            InitializeComponent();
            Title = kind;
            txt_title.Text = $"{kind} · {monthText}";
            txt_hint.Text = LanguageService.Get("PreIssue_ExportOptionsHint");
            // 默认「全部记录」；放到 InitializeComponent 之后设，避免 Checked 事件里其它控件还没建好
            _selection[PreIssueExportScope.All] = true;
            SyncBoxes();
        }

        /// <summary>勾选的导出条件（按固定的展示顺序）</summary>
        public IReadOnlyList<PreIssueExportScope> Scopes => _selection.Scopes;

        /// <summary>把勾选框的改动写进状态（互斥由状态自己处理），再同步回界面并刷新「确定」按钮</summary>
        private void Chk_State_Changed(object sender, RoutedEventArgs e)
        {
            if (_applying || chk_all == null || sender is not CheckBox box)
            {
                return; // 初始化过程中控件还没建好 / 正在按规则回写
            }
            if (!TryScopeOf(box, out PreIssueExportScope scope))
            {
                return;
            }
            _selection[scope] = box.IsChecked == true;
            SyncBoxes();
        }

        /// <summary>按状态回写四个勾选框（期间屏蔽事件）</summary>
        private void SyncBoxes()
        {
            _applying = true;
            try
            {
                SetBox(chk_all, PreIssueExportScope.All);
                SetBox(chk_current, PreIssueExportScope.Current);
                SetBox(chk_usable, PreIssueExportScope.Usable);
                SetBox(chk_unusable, PreIssueExportScope.Unusable);
            }
            finally
            {
                _applying = false;
            }
            if (btn_ok != null)
            {
                btn_ok.IsEnabled = !_selection.IsEmpty;
            }
        }

        private void SetBox(CheckBox box, PreIssueExportScope scope)
        {
            if (box != null)
            {
                box.IsChecked = _selection[scope];
            }
        }

        /// <summary>勾选框 → 导出条件</summary>
        private bool TryScopeOf(CheckBox box, out PreIssueExportScope scope)
        {
            if (ReferenceEquals(box, chk_all))
            {
                scope = PreIssueExportScope.All;
                return true;
            }
            if (ReferenceEquals(box, chk_current))
            {
                scope = PreIssueExportScope.Current;
                return true;
            }
            if (ReferenceEquals(box, chk_usable))
            {
                scope = PreIssueExportScope.Usable;
                return true;
            }
            if (ReferenceEquals(box, chk_unusable))
            {
                scope = PreIssueExportScope.Unusable;
                return true;
            }
            scope = PreIssueExportScope.All;
            return false;
        }

        private void Btn_Ok_Click(object sender, RoutedEventArgs e)
        {
            if (_selection.IsEmpty)
            {
                return;
            }
            DialogResult = true;
        }
    }
}
