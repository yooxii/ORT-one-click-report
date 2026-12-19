using ORT一键报告.Services.Mes;
using System;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// ORT e-Lab 管理系統的独立窗口入口（薄包装）：内容已经搬到 <see cref="OrtElabPage"/>，
    /// 与 SAP 和 BAP 统一界面里内嵌的是同一份页面。
    /// </summary>
    public partial class WindowOrtElab : Window
    {
        private static WindowOrtElab _instance;

        public WindowOrtElab(MesService mes)
        {
            InitializeComponent();
            OrtElabPage page = new(mes);
            page.CloseRequested += (_, _) => Close();
            Content = page;
            Closed += (_, _) =>
            {
                if (ReferenceEquals(_instance, this))
                {
                    _instance = null;
                }
            };
        }

        /// <summary>打开（或聚焦）唯一的 ORT e-Lab 主窗口。</summary>
        public static void ShowSingle(Window owner, MesService mes)
        {
            if (_instance != null)
            {
                if (_instance.WindowState == WindowState.Minimized)
                {
                    _instance.WindowState = WindowState.Normal;
                }
                _instance.Activate();
                return;
            }
            _instance = new WindowOrtElab(mes) { Owner = owner };
            _instance.Show();
        }
    }
}
