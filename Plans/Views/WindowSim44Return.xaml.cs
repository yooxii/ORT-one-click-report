using ORT一键报告.Services.Mes;
using System;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// SAP和BAP 回线工令（SIM44）维护的独立窗口入口（薄包装）：内容已经搬到 <see cref="Sim44ReturnPage"/>，
    /// 与 SAP 和 BAP 统一界面里内嵌的是同一份页面。
    /// </summary>
    public partial class WindowSim44Return : Window
    {
        private readonly Sim44ReturnPage _page;

        /// <summary>最近一次操作是否成功（回线窗口据此决定要不要提示）</summary>
        public bool AnyChangeSaved => _page.AnyChangeSaved;

        public WindowSim44Return(MesService service, Sim44Row prefill = null, string modelHint = null)
        {
            InitializeComponent();
            _page = new Sim44ReturnPage(service, prefill, modelHint);
            _page.CloseRequested += (_, _) => Close();
            Content = _page;
        }
    }
}
