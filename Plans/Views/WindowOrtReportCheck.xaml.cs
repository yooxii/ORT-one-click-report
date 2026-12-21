using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace ORT一键报告.Plans.Views
{
    /// <summary>
    /// ORT 报告「检查 / 打包 / 上传清单」窗口。
    ///
    /// 原来这套活是在 Python 工具 UploadTools（check.py）里做的：两层校验（TestStatus 数量、
    /// Report 齐全且 F6 不早于 Waterfall）→ 打 zip → 出上传清单。这里把它搬进本程序，
    /// 让「检查完就能接着做上传」在同一个地方完成。
    ///
    /// 本窗口只做检查与打包（纯本地文件 + Excel），不碰数据库；上传由后续的 SAP和BAP 通道负责。
    /// </summary>
    public partial class WindowOrtReportCheck : Window
    {
        /// <summary>已完成清单的默认文件名（与老工具、后续上传侧共用同一份归档）</summary>
        private const string LedgerFileName = "ORT已完成清单.json";

        /// <summary>上传清单的文件名前缀（续接旧清单时按它扫）</summary>
        private const string ManifestPrefix = "ORT上传清单_";

        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly ObservableCollection<ResultRow> _rows = new ObservableCollection<ResultRow>();
        private readonly ObservableCollection<ItemRow> _items = new ObservableCollection<ItemRow>();

        private CancellationTokenSource _cts;
        private bool _running;

        /// <summary>最后一次生成的清单行（导出口令用）</summary>
        private List<OrtReportRow> _summaryRows = new List<OrtReportRow>();

        public WindowOrtReportCheck()
        {
            InitializeComponent();
            grid_results.ItemsSource = _rows;
            grid_items.ItemsSource = _items;
            txt_outDir.Text = OrtReportCheckService.ResolvePackageOutDir(SapService.ReadSettings());
            Loaded += (s, e) => txt_paths.Focus();
        }

        /// <summary>带初始目录打开（从计划表的报告根目录直接进来）</summary>
        public WindowOrtReportCheck(string initialFolder) : this()
        {
            if (!string.IsNullOrWhiteSpace(initialFolder))
            {
                txt_paths.Text = initialFolder;
            }
        }

        // ─────────────────────────────────────────── 界面事件

        private void Btn_AddFolder_Click(object sender, RoutedEventArgs e)
        {
            using (var dialog = new System.Windows.Forms.FolderBrowserDialog())
            {
                dialog.Description = LanguageService.Get("OrtCheck_PickFolder");
                dialog.ShowNewFolderButton = false;
                if (Directory.Exists(txt_paths.Text.Trim()))
                {
                    dialog.SelectedPath = txt_paths.Text.Trim();
                }
                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    AppendPaths(new[] { dialog.SelectedPath });
                }
            }
        }

        private void Btn_RemoveFolder_Click(object sender, RoutedEventArgs e)
        {
            string selected = txt_paths.SelectedText;
            if (string.IsNullOrWhiteSpace(selected))
            {
                return;
            }
            var keep = SplitPaths(txt_paths.Text)
                .Where(p => !string.Equals(p, selected.Trim(), StringComparison.OrdinalIgnoreCase));
            txt_paths.Text = string.Join(Environment.NewLine, keep);
        }

        private void Btn_ClearFolders_Click(object sender, RoutedEventArgs e) => txt_paths.Clear();

        private void Btn_BrowseOut_Click(object sender, RoutedEventArgs e)        {
            using (var dialog = new System.Windows.Forms.FolderBrowserDialog())
            {
                dialog.Description = LanguageService.Get("OrtCheck_PickOutDir");
                dialog.ShowNewFolderButton = true;
                string current = txt_outDir.Text.Trim();
                if (Directory.Exists(current))
                {
                    dialog.SelectedPath = current;
                }
                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    txt_outDir.Text = dialog.SelectedPath;
                }
            }
        }

        private void Btn_OpenOutDir_Click(object sender, RoutedEventArgs e)
        {
            string dir = ResolveOutDir();
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
            {
                AppendLog(LanguageService.Get("OrtCheck_Msg_OutDirMissing"));
                return;
            }
            try
            {
                Process.Start("explorer.exe", "\"" + dir + "\"");
            }
            catch (Exception ex)
            {
                AppendLog(string.Format(LanguageService.Get("OrtCheck_Msg_OpenFail"), ex.Message));
            }
        }

        private void Btn_Start_Click(object sender, RoutedEventArgs e)
        {
            if (_running)
            {
                return;
            }

            string[] paths = SplitPaths(txt_paths.Text).ToArray();
            if (paths.Length == 0)
            {
                MessageBoxEx.Show(LanguageService.Get("OrtCheck_Msg_NoPath"),
                    LanguageService.Get("Cap_NoPermission"), MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            string missing = paths.FirstOrDefault(p => !Directory.Exists(p));
            if (missing != null)
            {
                MessageBoxEx.Show(string.Format(LanguageService.Get("OrtCheck_Msg_PathMissing"), missing),
                    Title, MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            OrtReportCheckOptions options = BuildOptions();
            _rows.Clear();
            _items.Clear();
            txt_log.Clear();
            _summaryRows = new List<OrtReportRow>();
            _cts = new CancellationTokenSource();
            SetRunning(true);
            bar_progress.Value = 0;

            Task.Run(() => RunCheck(paths, options));
        }

        private void Btn_Stop_Click(object sender, RoutedEventArgs e)
        {
            _cts?.Cancel();
            AppendLog(LanguageService.Get("OrtCheck_Msg_Stopping"));
        }

        private void Btn_Export_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string dir = ResolveOutDir();
                if (!Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }
                string prefix = Path.Combine(dir, ManifestPrefix + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                OrtReportPackageService.WriteSummaryXlsx(_summaryRows, prefix + ".xlsx");
                OrtReportPackageService.WriteSummaryCsv(_summaryRows, prefix + ".csv");
                OrtReportPackageService.WriteUploadJson(_summaryRows, prefix + ".json", dir, SplitPaths(txt_paths.Text));
                AppendLog(string.Format(LanguageService.Get("OrtCheck_Msg_Exported"), prefix + ".xlsx"));
                Btn_OpenOutDir_Click(null, null);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "导出上传清单失败");
                MessageBoxEx.Show(string.Format(LanguageService.Get("OrtCheck_Msg_ExportFail"), ex.Message),
                    Title, MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        /// <summary>
        /// 「上传这条…」：把选中这行的报告名与压缩包带到 ORT 报告上传窗口，省得再手填。
        /// </summary>
        private void Btn_UploadOne_Click(object sender, RoutedEventArgs e)
        {
            if (grid_results.SelectedItem is not ResultRow row || row.Result == null)
            {
                MessageBoxEx.Show(LanguageService.Get("OrtUpload_Msg_PickRecord"), Title,
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            Services.OrtUploadService service = App.ServiceProvider.GetRequiredService<Services.OrtUploadService>();
            DatabaseService db = App.ServiceProvider.GetRequiredService<DatabaseService>();
            string zip = row.Result.Zip;
            if (string.IsNullOrWhiteSpace(zip))
            {
                zip = Services.OrtReportPackageService.ZipTarget(row.Result.Folder, null, true);
            }
            WindowOrtUpload window = new(service, db, row.Result.Model, zip, row.Result.Name,
                row.Result.TestResult, row.Result.EndDate) { Owner = this };
            _ = window.ShowDialog();
        }

        private void Btn_AutoUpload_Click(object sender, RoutedEventArgs e)
        {
            if (_summaryRows == null || _summaryRows.Count == 0)
            {
                MessageBoxEx.Show("还没有可上传的报告，请先完成检查与打包。", Title,
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            new WindowOrtAutoUpload(_summaryRows) { Owner = this }.ShowDialog();
        }

        private void Btn_Close_Click(object sender, RoutedEventArgs e)
        {
            if (_running && MessageBoxEx.Show(LanguageService.Get("OrtCheck_Msg_ConfirmClose"), Title,
                    MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            {
                return;
            }
            _cts?.Cancel();
            Close();
        }

        private void Grid_Results_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            _items.Clear();
            if (!(grid_results.SelectedItem is ResultRow row) || row.Result == null)
            {
                return;
            }
            foreach (OrtReportTestItem item in row.Result.Items)
            {
                _items.Add(new ItemRow
                {
                    Sub = item.Sub,
                    Name = item.Name,
                    Units = item.UnitsText,
                    Total = item.TotalText,
                    Fail = item.FailText,
                    Verdict = item.Status,
                    ReportStart = item.ReportStart,
                    WaterfallDate = item.WaterfallDate,
                    ReportFile = item.ReportFile,
                    Reason = item.Reason
                });
            }
        }

        private void Grid_Results_MouseDoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (grid_results.SelectedItem is ResultRow row && Directory.Exists(row.Folder))
            {
                try
                {
                    Process.Start("explorer.exe", "\"" + row.Folder + "\"");
                }
                catch (Exception ex)
                {
                    AppendLog(string.Format(LanguageService.Get("OrtCheck_Msg_OpenFail"), ex.Message));
                }
            }
        }

        private void Window_DragOver(object sender, DragEventArgs e)
        {
            e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
            e.Handled = true;
        }

        private void Window_Drop(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                return;
            }
            if (e.Data.GetData(DataFormats.FileDrop) is string[] dropped)
            {
                AppendPaths(dropped);
            }
        }

        // ─────────────────────────────────────────── 检查主流程（后台线程）

        /// <summary>
        /// 后台跑完整套流程：展开目录 → 跳过已完成 → 续接旧清单 → 逐条检查/打包 → 汇总清单。
        /// 所有界面更新都回到 UI 线程。
        /// </summary>
        private void RunCheck(string[] roots, OrtReportCheckOptions options)
        {
            Action<string> log = line => Ui(() => AppendLog(line));
            OrtReportCheckOptions local = options;
            List<OrtReportCheckResult> results = new List<OrtReportCheckResult>();

            try
            {
                log(string.Format(LanguageService.Get("OrtCheck_Log_SearchPaths"), string.Join(", ", roots)));

                List<string> folders = OrtReportPackageService.CollectReports(roots, log);
                if (folders.Count == 0)
                {
                    log(LanguageService.Get("OrtCheck_Log_NoFolder"));
                    return;
                }

                // 已完成清单：默认放在输出目录（没有就放第一个搜索路径）下
                string ledger = Path.Combine(ResolveOutDir(roots), LedgerFileName);
                HashSet<string> doneSet = options.SkipDone
                    ? OrtReportPackageService.LoadDoneFolders(ledger)
                    : new HashSet<string>();
                log(string.Format(LanguageService.Get("OrtCheck_Log_Ledger"), ledger, doneSet.Count));

                if (doneSet.Count > 0)
                {
                    var skipped = folders.Where(f => doneSet.Contains(FolderNameOf(f))).ToList();
                    if (skipped.Count > 0)
                    {
                        folders = folders.Where(f => !doneSet.Contains(FolderNameOf(f))).ToList();
                        log(string.Format(LanguageService.Get("OrtCheck_Log_SkipDone"), skipped.Count));
                        foreach (string f in skipped)
                        {
                            log("  · " + FolderNameOf(f));
                        }
                    }
                }

                if (folders.Count == 0)
                {
                    log(LanguageService.Get("OrtCheck_Log_AllDone"));
                    return;
                }

                // 续接旧清单：输出目录里最新的几份合并去重
                List<OrtReportRow> resumeRows = LoadResumeRows(options, roots, log);

                log(string.Format(LanguageService.Get("OrtCheck_Log_Params"),
                    options.CheckLayer1 ? LanguageService.Get("OrtCheck_On") : LanguageService.Get("OrtCheck_Off"),
                    options.CheckLayer2 ? LanguageService.Get("OrtCheck_On") : LanguageService.Get("OrtCheck_Off"),
                    options.StartToleranceDays,
                    options.DoZip ? LanguageService.Get("OrtCheck_On") : LanguageService.Get("OrtCheck_Off")));

                int index = 0;
                foreach (string folder in folders)
                {
                    if (_cts.IsCancellationRequested)
                    {
                        log(LanguageService.Get("OrtCheck_Log_Cancelled"));
                        break;
                    }

                    index++;
                    int current = index;
                    string name = FolderNameOf(folder);
                    Ui(() =>
                    {
                        txt_state.Text = string.Format(LanguageService.Get("OrtCheck_State_Running"), name, current, folders.Count);
                        bar_progress.Value = (current - 1) * 100.0 / folders.Count;
                    });
                    log("───────────────────────────────────────────────");
                    log(string.Format(LanguageService.Get("OrtCheck_Log_CheckOne"), name));

                    OrtReportCheckResult result = CheckOne(folder, name, resumeRows, local, log);
                    results.Add(result);

                    ResultRow row = ToResultRow(result);
                    Ui(() => _rows.Add(row));
                }

                // 汇总清单：本次结果 + 旧清单里本次没扫到的记录（累积台账）
                List<OrtReportRow> summary = OrtReportPackageService.BuildSummary(results);
                if (resumeRows.Count > 0)
                {
                    var used = new HashSet<string>(
                        results.Select(r => r.Name), StringComparer.OrdinalIgnoreCase);
                    List<OrtReportRow> keep = resumeRows
                        .Where(r => !used.Contains(r.Folder ?? string.Empty))
                        .ToList();
                    if (keep.Count > 0)
                    {
                        log(string.Format(LanguageService.Get("OrtCheck_Log_KeepRows"), keep.Count));
                    }
                    summary = OrtReportPackageService.MergeRows(keep, summary);
                }

                // 缺日期/SN 读报告补，缺压缩包认同级或补打
                var folderMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (OrtReportCheckResult r in results)
                {
                    if (!string.IsNullOrEmpty(r.Name) && !folderMap.ContainsKey(r.Name))
                    {
                        folderMap[r.Name] = r.Folder;
                    }
                }
                summary = OrtReportPackageService.CompleteRows(summary, folderMap, local, log);

                List<OrtReportRow> lack = summary
                    .Where(r => !OrtReportPackageService.IsComplete(r))
                    .ToList();
                if (lack.Count > 0)
                {
                    log(string.Format(LanguageService.Get("OrtCheck_Log_Lack"), lack.Count));
                    foreach (OrtReportRow row in lack)
                    {
                        log("  - " + row.Folder + "：" +
                            string.Join(", ", OrtReportPackageService.MissingFields(row)));
                    }
                }

                _summaryRows = summary;
                string outDir = ResolveOutDir(roots);
                if (summary.Count > 0)
                {
                    WriteManifest(summary, outDir, roots, log);
                }

                int ok = results.Count(r => r.Ok);
                int ng = results.Count - ok;
                string text = string.Format(LanguageService.Get("OrtCheck_Msg_Done"), ok, ng, summary.Count);
                log(text);
                Ui(() =>
                {
                    txt_state.Text = text;
                    bar_progress.Value = 100;
                    btn_export.IsEnabled = summary.Count > 0;
                });
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "ORT 报告检查失败");
                log(string.Format(LanguageService.Get("OrtCheck_Log_Failed"), ex.Message));
            }
            finally
            {
                Ui(() => SetRunning(false));
            }
        }

        /// <summary>单条处理：续接（已完整直接跳过 / 只补缺）或全新检查（含打包）。</summary>
        private OrtReportCheckResult CheckOne(string folder, string name, List<OrtReportRow> resumeRows,
            OrtReportCheckOptions options, Action<string> log)
        {
            OrtReportRow old = resumeRows.FirstOrDefault(
                r => string.Equals(r.Folder, name, StringComparison.OrdinalIgnoreCase));

            if (old != null && OrtReportPackageService.IsComplete(old))
            {
                log(string.Format(LanguageService.Get("OrtCheck_Log_ResumeSkip"), old.StartDate, old.EndDate));
                return new OrtReportCheckResult
                {
                    Folder = folder,
                    Name = string.IsNullOrWhiteSpace(old.ReportName) ? name : old.ReportName,
                    Model = old.Model,
                    Sn = old.Sn,
                    StartDate = old.StartDate,
                    EndDate = old.EndDate,
                    Zip = old.Zip,
                    Ok = true,
                    Resumed = true,
                    Status = string.IsNullOrEmpty(old.Status) ? OrtReportStatus.Pending : old.Status,
                    Note = old.Note,
                    TestResult = old.TestResult
                };
            }

            if (old != null)
            {
                log(string.Format(LanguageService.Get("OrtCheck_Log_ResumeFill"),
                    string.Join(", ", OrtReportPackageService.MissingFields(old))));
                OrtReportCheckResult filled = OrtReportPackageService.FillMissing(folder, old, options, log);
                filled.Status = string.IsNullOrEmpty(old.Status) ? OrtReportStatus.Pending : old.Status;
                filled.Note = old.Note;
                filled.Name = string.IsNullOrWhiteSpace(old.ReportName) ? name : old.ReportName;
                filled.TestResult = old.TestResult;
                LogIssues(filled, log);
                return filled;
            }

            OrtReportCheckResult result = OrtReportExcelService.Analyze(folder, options);
            foreach (string warning in result.Warnings)
            {
                log("  ! " + warning);
            }

            if (result.Ok && options.DoZip)
            {
                string target = OrtReportPackageService.ZipTarget(folder, options.OutDir, options.ZipKeepRoot);
                try
                {
                    List<string> skipped = OrtReportPackageService.ZipFolder(
                        folder, target, !options.ZipKeepRoot, options.ZipOverwrite);
                    result.Zip = target;
                    log(string.Format(LanguageService.Get("OrtCheck_Log_Zipped"), target,
                        new FileInfo(target).Length / 1048576.0));
                    if (skipped.Count > 0)
                    {
                        log(string.Format(LanguageService.Get("OrtCheck_Log_ZipSkipped"), skipped.Count));
                        foreach (string s in skipped.Take(5))
                        {
                            log("    ! " + s);
                        }
                    }
                }
                catch (IOException)
                {
                    if (File.Exists(target))
                    {
                        result.Zip = target;
                        log(string.Format(LanguageService.Get("OrtCheck_Log_ZipExists"), target));
                    }
                    else
                    {
                        result.Ok = false;
                        result.Issues.Add("打包失败：目标文件无法写入");
                    }
                }
                catch (Exception ex)
                {
                    result.Ok = false;
                    result.Issues.Add("打包失败：" + ex.Message);
                }
            }
            else if (result.Ok && !options.DoZip)
            {
                string target = OrtReportPackageService.ZipTarget(folder, options.OutDir, options.ZipKeepRoot);
                if (File.Exists(target))
                {
                    result.Zip = target;
                }
            }

            LogIssues(result, log);
            return result;
        }

        private static void LogIssues(OrtReportCheckResult result, Action<string> log)
        {
            if (result.Ok)
            {
                log(string.Format(LanguageService.Get("OrtCheck_Log_Ok"),
                    result.Model, result.Sn, result.StartDate, result.EndDate));
                foreach (OrtReportTestItem item in result.Items)
                {
                    log(string.Format("    - {0,-4} {1,-30} TOTAL={2} FAIL={3} UNITS={4} | F6={5} vs Waterfall={6}",
                        item.Sub, item.Name, item.TotalText, item.FailText, item.UnitsText,
                        item.ReportStart, item.WaterfallDate));
                }
                return;
            }

            log(LanguageService.Get("OrtCheck_Log_Ng"));
            foreach (string issue in result.Issues)
            {
                log("    × " + issue);
            }
        }

        /// <summary>写上传清单三件套（xlsx / csv / json），文件名带时间戳。</summary>
        private void WriteManifest(List<OrtReportRow> rows, string outDir, string[] roots, Action<string> log)
        {
            try
            {
                if (!Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
                string prefix = Path.Combine(outDir, ManifestPrefix + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                OrtReportPackageService.WriteSummaryXlsx(rows, prefix + ".xlsx");
                OrtReportPackageService.WriteSummaryCsv(rows, prefix + ".csv");
                OrtReportPackageService.WriteUploadJson(rows, prefix + ".json", outDir, roots);
                log(string.Format(LanguageService.Get("OrtCheck_Log_Manifest"), prefix));
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "写上传清单失败");
                log(string.Format(LanguageService.Get("OrtCheck_Log_ManifestFail"), ex.Message));
            }
        }

        /// <summary>读输出目录里已有的上传清单并合并去重（续接）。</summary>
        private List<OrtReportRow> LoadResumeRows(OrtReportCheckOptions options, string[] roots, Action<string> log)
        {
            if (!options.ResumeManifest)
            {
                return new List<OrtReportRow>();
            }

            string scanDir = ResolveOutDir(roots);
            if (!Directory.Exists(scanDir))
            {
                return new List<OrtReportRow>();
            }

            try
            {
                List<string> files = Directory.GetFiles(scanDir, ManifestPrefix + "*.json")
                    .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
                    .ToList();
                if (files.Count == 0)
                {
                    return new List<OrtReportRow>();
                }

                List<List<OrtReportRow>> groups = files
                    .Select(f => OrtReportPackageService.LoadManifest(f))
                    .Where(g => g.Count > 0)
                    .ToList();
                if (groups.Count == 0)
                {
                    return new List<OrtReportRow>();
                }

                List<OrtReportRow> merged = OrtReportPackageService.MergeRows(groups.ToArray());
                log(string.Format(LanguageService.Get("OrtCheck_Log_Resume"),
                    groups.Count, merged.Count, merged.Count(OrtReportPackageService.IsComplete)));
                return merged;
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "读旧上传清单失败");
                return new List<OrtReportRow>();
            }
        }

        // ─────────────────────────────────────────── 小工具

        private OrtReportCheckOptions BuildOptions()
        {
            int tolerance = 0;
            int.TryParse(txt_tolerance.Text.Trim(), out tolerance);
            if (tolerance < 0)
            {
                tolerance = 0;
            }
            return new OrtReportCheckOptions
            {
                CheckLayer1 = chk_layer1.IsChecked == true,
                CheckLayer2 = chk_layer2.IsChecked == true,
                StrictTotal = chk_strict.IsChecked == true,
                StartToleranceDays = tolerance,
                DoZip = chk_doZip.IsChecked == true,
                ZipKeepRoot = chk_keepRoot.IsChecked == true,
                ZipOverwrite = chk_overwrite.IsChecked == true,
                SkipDone = chk_skipDone.IsChecked == true,
                ResumeManifest = chk_resume.IsChecked == true,
                OutDir = txt_outDir.Text.Trim()
            };
        }

        private string ResolveOutDir()
        {
            return ResolveOutDir(SplitPaths(txt_paths.Text).ToArray());
        }

        /// <summary>输出目录：填了就用填的，否则用第一个搜索路径。</summary>
        private string ResolveOutDir(string[] roots)
        {
            string manual = txt_outDir.Text.Trim();
            if (!string.IsNullOrEmpty(manual))
            {
                return manual;
            }
            return roots != null && roots.Length > 0 ? roots[0] : string.Empty;
        }

        private static IEnumerable<string> SplitPaths(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return Array.Empty<string>();
            }
            return text
                .Split(new[] { '\r', '\n', ';' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(p => p.Trim().Trim('"'))
                .Where(p => p.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase);
        }

        private void AppendPaths(IEnumerable<string> paths)
        {
            List<string> all = SplitPaths(txt_paths.Text).ToList();
            foreach (string p in paths)
            {
                string item = p.Trim().Trim('"');
                if (item.Length == 0)
                {
                    continue;
                }
                if (!all.Any(x => string.Equals(x, item, StringComparison.OrdinalIgnoreCase)))
                {
                    all.Add(item);
                }
            }
            txt_paths.Text = string.Join(Environment.NewLine, all);
        }

        private static string FolderNameOf(string folder)
        {
            string trimmed = (folder ?? string.Empty).TrimEnd('\\', '/');
            int index = trimmed.LastIndexOfAny(new[] { '\\', '/' });
            return index >= 0 ? trimmed.Substring(index + 1) : trimmed;
        }

        private void SetRunning(bool running)
        {
            _running = running;
            btn_start.IsEnabled = !running;
            btn_stop.IsEnabled = running;
            btn_addFolder.IsEnabled = !running;
            btn_removeFolder.IsEnabled = !running;
            btn_clearFolders.IsEnabled = !running;
            btn_browseOut.IsEnabled = !running;
            if (!running)
            {
                _cts?.Dispose();
                _cts = null;
                txt_state.Text = string.IsNullOrEmpty(txt_state.Text)
                    ? LanguageService.Get("OrtCheck_State_Idle")
                    : txt_state.Text;
            }
        }

        private void AppendLog(string line)
        {
            if (string.IsNullOrEmpty(line))
            {
                return;
            }
            txt_log.AppendText(line + Environment.NewLine);
            txt_log.ScrollToEnd();
        }

        private void Ui(Action action)
        {
            if (Dispatcher.CheckAccess())
            {
                action();
            }
            else
            {
                Dispatcher.BeginInvoke(action);
            }
        }

        private static ResultRow ToResultRow(OrtReportCheckResult result)
        {
            return new ResultRow
            {
                Verdict = result.Ok ? "OK" : "NG",
                Model = result.Model,
                FolderName = result.Name,
                Sn = result.Sn,
                StartDate = result.StartDate,
                EndDate = result.EndDate,
                Status = result.Status,
                Message = result.Ok
                    ? (result.Resumed ? LanguageService.Get("OrtCheck_Row_Resumed") : string.Empty)
                    : string.Join("；", result.Issues),
                Folder = result.Folder,
                Result = result
            };
        }

        /// <summary>结果表一行的显示模型。</summary>
        private sealed class ResultRow
        {
            public string Verdict { get; set; }
            public string Model { get; set; }
            public string FolderName { get; set; }
            public string Sn { get; set; }
            public string StartDate { get; set; }
            public string EndDate { get; set; }
            public string Status { get; set; }
            public string Message { get; set; }
            public string Folder { get; set; }
            public OrtReportCheckResult Result { get; set; }
        }

        /// <summary>明细表一行的显示模型。</summary>
        private sealed class ItemRow
        {
            public string Sub { get; set; }
            public string Name { get; set; }
            public string Units { get; set; }
            public string Total { get; set; }
            public string Fail { get; set; }
            public string Verdict { get; set; }
            public string ReportStart { get; set; }
            public string WaterfallDate { get; set; }
            public string ReportFile { get; set; }
            public string Reason { get; set; }
        }
    }
}
