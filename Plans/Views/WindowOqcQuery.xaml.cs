using ORT一键报告.Plans.Views;
using System;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// OQC 测试记录查询的独立窗口入口（薄包装）：内容已经搬到 <see cref="OqcQueryPage"/>，
    /// 与 SAP 和 BAP 统一界面里内嵌的是同一份页面。
    /// </summary>
    public partial class WindowOqcQuery : Window
    {
        public WindowOqcQuery()
        {
            InitializeComponent();
            OqcQueryPage page = new();
            page.CloseRequested += (_, _) => Close();
            Content = page;
        }
    }
}
