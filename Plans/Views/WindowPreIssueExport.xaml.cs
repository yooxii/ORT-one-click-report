using ORT一键报告.Services;
using System.Collections.Generic;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 预领「导出」的选项框（月排程 / ORT看板 共用）：
    /// 勾选要导出的内容，可以多选，每勾一项就多导出一张工作表。
    /// 条件互斥的自动互斥——「全部记录」是不过滤的整份，勾上它会取消并停用
    /// 「当前表里显示的」「可领用」「不领用」；「可领用」与「不领用」是黑名单的两半，可同时勾。
    /// </summary>
    public partial class WindowPreIssueExport : Window
    {
        public WindowPreIssueExport(string kind, string monthText)
        {
            InitializeComponent();
            Title = kind;
            txt_title.Text = $"{kind} · {monthText}";
            txt_hint.Text = LanguageService.Get("PreIssue_ExportOptionsHint");
            // 默认「全部记录」；放到 InitializeComponent 之后设，避免 Checked 事件里其它控件还没建好
            chk_all.IsChecked = true;
            UpdateState();
        }

        /// <summary>勾选的导出条件（按固定的展示顺序）</summary>
        public IReadOnlyList<PreIssueExportScope> Scopes
        {
            get
            {
                List<PreIssueExportScope> scopes = [];
                if (chk_all.IsChecked == true)
                {
                    scopes.Add(PreIssueExportScope.All);
                }
                if (chk_current.IsChecked == true)
                {
                    scopes.Add(PreIssueExportScope.Current);
                }
                if (chk_usable.IsChecked == true)
                {
                    scopes.Add(PreIssueExportScope.Usable);
                }
                if (chk_unusable.IsChecked == true)
                {
                    scopes.Add(PreIssueExportScope.Unusable);
                }
                return scopes;
            }
        }

        /// <summary>「全部记录」勾上时其它条件取消并停用（全部 = 不过滤，与它们互斥）</summary>
        private void Chk_All_Changed(object sender, RoutedEventArgs e) => UpdateState();

        private void UpdateState()
        {
            if (chk_current == null)
            {
                return; // 初始化过程中还没建好其它控件
            }
            bool all = chk_all.IsChecked == true;
            foreach (System.Windows.Controls.CheckBox box in new[] { chk_current, chk_usable, chk_unusable })
            {
                box.IsEnabled = !all;
                if (all)
                {
                    box.IsChecked = false;
                }
            }
            btn_ok.IsEnabled = Scopes.Count > 0;
        }

        private void Btn_Ok_Click(object sender, RoutedEventArgs e)
        {
            if (Scopes.Count == 0)
            {
                return;
            }
            DialogResult = true;
        }
    }
}
