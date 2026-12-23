using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System.Collections.Generic;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    public partial class WindowOrtUploadSettings : Window
    {
        public WindowOrtUploadSettings()
        {
            InitializeComponent();
            foreach (string value in OrtRecordRules.TestTypes) cb_testType.Items.Add(value);
            foreach (string value in new[] { "H", "P", "E" }) cb_division.Items.Add(value);
            SapSettings settings = SapService.ReadSettings();
            txt_testUser.Text = settings.OrtTestUser ?? "";
            txt_uploadUser.Text = settings.OrtUploadUser ?? "";
            txt_reportVersion.Text = string.IsNullOrWhiteSpace(settings.OrtReportVersion) ? "A01" : settings.OrtReportVersion;
            txt_packageOutDir.Text = OrtReportCheckService.ResolvePackageOutDir(settings);
            cb_testType.Text = string.IsNullOrWhiteSpace(settings.OrtTestType) ? "Reliability" : settings.OrtTestType;
            cb_division.Text = string.IsNullOrWhiteSpace(settings.OrtDivisionCode) ? "H" : settings.OrtDivisionCode;
            txt_planStartTolerance.Text = OrtStartDateRules.NormalizeGraceDays(settings.OrtPlanStartToleranceDays).ToString();
        }

        private void Btn_BrowsePackageDir_Click(object sender, RoutedEventArgs e)
        {
            using var dialog = new System.Windows.Forms.FolderBrowserDialog
            {
                Description = "选择报告检查通过后的 zip 打包输出目录",
                ShowNewFolderButton = true
            };
            string current = (txt_packageOutDir.Text ?? "").Trim();
            if (System.IO.Directory.Exists(current))
            {
                dialog.SelectedPath = current;
            }
            if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                txt_packageOutDir.Text = dialog.SelectedPath;
            }
        }

        private void Btn_Save_Click(object sender, RoutedEventArgs e)
        {
            string testUser = txt_testUser.Text.Trim();
            string uploadUser = txt_uploadUser.Text.Trim();
            string version = txt_reportVersion.Text.Trim().ToUpperInvariant();
            string packageOutDir = (txt_packageOutDir.Text ?? "").Trim();
            string testType = (cb_testType.Text ?? "").Trim();
            string division = (cb_division.Text ?? "").Trim();
            if (version.Length == 0) version = "A01";
            if (packageOutDir.Length == 0) packageOutDir = OrtReportCheckService.DefaultPackageOutDir;
            if (testType.Length == 0) testType = "Reliability";
            if (division.Length == 0) division = "H";
            int startTolerance = OrtStartDateRules.DefaultGraceDays;
            if (int.TryParse((txt_planStartTolerance.Text ?? "").Trim(), out int parsedTolerance) && parsedTolerance >= 0)
            {
                startTolerance = OrtStartDateRules.NormalizeGraceDays(parsedTolerance);
            }
            SapService.SaveSettings(s =>
            {
                s.OrtTestUser = testUser;
                s.OrtUploadUser = uploadUser;
                s.OrtReportVersion = version;
                s.OrtPackageOutDir = packageOutDir;
                s.OrtTestType = testType;
                s.OrtDivisionCode = division;
                s.OrtPlanStartToleranceDays = startTolerance;
            });
            DialogResult = true;
        }
    }
}
