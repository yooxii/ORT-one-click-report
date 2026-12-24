using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Input;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// eLab 报告记录人工选择窗口：当同一计划有多条候选 eLab 记录（例如同一领退多条计划共用同一工令/条码）时，
    /// 让用户明确选定一条 ROWID，保存到 Plan.ManualElabRowId；也支持清除人工指定、回到自动匹配。
    /// </summary>
    public partial class WindowOrtElabRecordPicker : Window
    {
        public string ChosenRowId { get; private set; }
        public bool ClearRequested { get; private set; }

        public WindowOrtElabRecordPicker(Plan plan, IEnumerable<OrtReportRecord> candidates)
        {
            InitializeComponent();
            txt_plan.Text = $"计划 {plan?.JobNo} ｜ 机种 {plan?.ModelName} ｜ 开始日期 {plan?.StartDate:yyyy/MM/dd}"
                            + (string.IsNullOrWhiteSpace(plan?.ManualElabRowId) ? "" : $" ｜ 当前人工指定：{plan.ManualElabRowId}");
            var rows = (candidates ?? Enumerable.Empty<OrtReportRecord>()).Where(r => r != null).Select(r => new ElabRow(r)).ToList();
            grid_rows.ItemsSource = rows;
            if (rows.Count == 0)
            {
                txt_hint.Text = "没有可选的 eLab 报告候选。";
            }
            else
            {
                txt_hint.Text = $"共 {rows.Count} 条候选。请确认报告文件名/版本/开始日期/工令后选定；不确定时请点「取消」并核对 eLab 原资料。";
                ElabRow pick = rows.FirstOrDefault(r => OrtPlanPairRules.SameText(r.Record.RowId, plan?.ManualElabRowId))
                               ?? rows.FirstOrDefault();
                if (pick != null)
                {
                    grid_rows.SelectedItem = pick;
                    grid_rows.ScrollIntoView(pick);
                }
            }
        }

        private ElabRow CurrentRow => grid_rows.SelectedItem as ElabRow;

        private void Btn_Select_Click(object sender, RoutedEventArgs e)
        {
            ElabRow row = CurrentRow;
            if (row == null || string.IsNullOrWhiteSpace(row.Record.RowId))
            {
                MessageBoxEx.Show(this, "请先选中一条有 ROWID 的 eLab 报告记录。", "指定 eLab 报告",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            ChosenRowId = row.Record.RowId.Trim();
            ClearRequested = false;
            DialogResult = true;
        }

        private void Grid_Rows_MouseDoubleClick(object sender, MouseButtonEventArgs e) => Btn_Select_Click(sender, e);

        private void Btn_ClearManual_Click(object sender, RoutedEventArgs e)
        {
            ChosenRowId = null;
            ClearRequested = true;
            DialogResult = true;
        }

        private void Btn_Cancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
        }

        public sealed class ElabRow
        {
            public ElabRow(OrtReportRecord record)
            {
                Record = record;
            }

            public OrtReportRecord Record { get; }
            public string RowId => Record.RowId ?? "";
            public string StartDate => Record.StartDate ?? "";
            public string MoNo => Record.MoNo ?? "";
            public string BarcodeText => string.IsNullOrWhiteSpace(Record.BarCode) ? Record.InternalSr ?? "" : Record.BarCode;
            public string FileName => Record.FileName ?? "";
            public string FileVer => Record.FileVer ?? "";
            public string Result => Record.Result ?? "";
            public string FilePath => Record.FilePath ?? "";
            public string UploadState => Record.UploadState;
        }
    }
}
