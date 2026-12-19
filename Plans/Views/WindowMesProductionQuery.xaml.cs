using ORT一键报告.Services;
using System.Windows;
using System.Windows.Controls;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// 舊的「生產查詢」三頁籤獨立視窗入口（薄包裝）：內容已拆成 <see cref="ProductionPlanPage"/>、
    /// <see cref="PreIssuePage"/>、<see cref="StockPage"/>，與 SAP 和 BAP 統一介面裡內嵌的是同一份頁面。
    /// 保留給習慣舊入口的地方呼叫。
    /// </summary>
    public partial class WindowMesProductionQuery : Window
    {
        public WindowMesProductionQuery(int initialTab = 0)
        {
            InitializeComponent();
            TabControl tabs = new();
            tabs.Items.Add(new TabItem
            {
                Header = LanguageService.Get("ProdQuery_TabSchedule"),
                Content = new ProductionPlanPage(),
            });
            tabs.Items.Add(new TabItem
            {
                Header = LanguageService.Get("ProdQuery_TabPreIssue"),
                Content = new PreIssuePage(),
            });
            tabs.Items.Add(new TabItem
            {
                Header = LanguageService.Get("ProdQuery_TabStock"),
                Content = new StockPage(),
            });
            tabs.SelectedIndex = initialTab is 0 or 1 or 2 ? initialTab : 0;
            Content = tabs;
        }
    }
}
