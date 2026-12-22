using Microsoft.Extensions.DependencyInjection;
using NLog;
using ORT一键报告.Plans.ViewModels;
using ORT一键报告.Reports.ViewModels;
using ORT一键报告.Reports.Views;
using ORT一键报告.Services;
using ORT一键报告.Utils;
using ORT一键报告.ViewModels;
using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows;
using WPFLocalizeExtension.Engine;

namespace ORT一键报告
{
    /// <summary>
    /// App.xaml 的交互逻辑
    /// </summary>
    public partial class App : Application
    {
        private static readonly Logger logger = LogManager.GetCurrentClassLogger();

        public static IServiceProvider ServiceProvider { get; private set; }

        /// <summary>
        /// 程序是否正在退出（托盘「退出程序」/注销等）：主窗口据此不再拦截关闭。
        /// </summary>
        public static bool IsExiting { get; private set; }

        /// <summary>
        /// 又启动了一个实例（第一个实例收到通知）：把已有窗口显示出来。
        /// 监听在拿到互斥体后就开始，登录窗口阶段也能响应，避免新实例一直等不到回应。
        /// </summary>
        private static event Action InstanceActivationRequested;

        /// <summary>主窗口还没建好时收到的「又启动了一个」请求（登录窗口阶段）；由管道线程写入，故用 volatile</summary>
        private volatile bool _activationPending;

        protected override void OnStartup(StartupEventArgs e)
        {
            logger.Info("ORT实验室管理系统程序启动");
            try
            {
                base.OnStartup(e);

                // 管理员配置共用账号：独立的小模式，不抢单实例、不走平台登录/主窗口，
                // 由「连接设置 → 管理员配置共用账号…」通过 UAC（runas）拉起。
                if (e.Args != null && e.Args.Any(a =>
                        string.Equals(a, "--sap-admin-settings", StringComparison.OrdinalIgnoreCase)))
                {
                    RunSapAdminSettings();
                    return;
                }

                // 兜底：界面线程上任何没被处理的异常都不再直接把程序带崩（生产现场最怕闪退丢操作）。
                // 记日志 + 告诉用户，然后继续运行；如果状态已经乱了，提示用户保存后重启。
                DispatcherUnhandledException += OnDispatcherUnhandledException;

                // 单实例：同一个 Windows 用户只允许开一个。已经有一个在运行时，
                // 通知它把主窗口显示出来（恢复/置前），本次启动直接退出。
                if (!SingleInstanceManager.TryAcquire())
                {
                    logger.Info("已有实例在运行，本次启动结束");
                    Shutdown(0);
                    return;
                }
                // 立刻开始监听重复启动请求：此时可能还停在登录窗口，也要能回应
                //（主窗口没建好时先记下来，等窗口出来再显示）
                SingleInstanceManager.StartListening(() => InstanceActivationRequested?.Invoke());
                InstanceActivationRequested += () => _activationPending = true;

                // 登录前置后，启动阶段唯一的窗口是登录窗口：若保持 WPF 默认的
                // ShutdownMode.OnLastWindowClose，登录窗口一关闭（登录成功 / 游客进入 / 直接关掉）
                // 就会被当成"最后一个窗口关闭"而结束整个程序 —— 主界面根本来不及显示。
                // 这里改为显式退出，只在三处主动 Shutdown：用户登录窗口选退出、数据文件夹不可用、主窗口关闭。
                ShutdownMode = ShutdownMode.OnExplicitShutdown;

                // Excel 读写统一使用 NPOI（Apache-2.0，无需任何许可调用/无写入署名）；
                // OLE 附件嵌入由 Utils/ExcelOleEmbedder 走 Excel COM 完成。

                // 初始化语言服务（读取上次保存的语言或使用系统语言）
                ORT一键报告.Services.LanguageService.Initialize();

                // 初始化 UI 主题（读取上次保存的方案，默认 Fluent）
                ORT一键报告.Services.ThemeService.Initialize();

                // 深色主题时统一深色标题栏/窗口边框（DWM 沉浸式深色模式）：
                // 每个窗口 Loaded 时自动应用（附加类处理器，覆盖所有 Window，无需逐窗口接线）。
                // Win10 活动标题栏缓存问题由 ApplyToWindow 内的 1px 宽度抖动强制重绘解决。
                EventManager.RegisterClassHandler(typeof(Window), FrameworkElement.LoadedEvent,
                    new RoutedEventHandler((s, args) =>
                    {
                        if (s is not Window win)
                        {
                            return;
                        }
                        // 开窗防闪：窗口先置为透明，等首帧渲染完成再恢复不透明。
                        // 否则重内容窗口（设置界面：目录树 + 大量表单 + 字体下拉）会先出现一个空白/半成品窗口，
                        // 再分几帧把内容补上，看起来就是"点开闪几次"。每个窗口只处理一次。
                        if (!win.AllowsTransparency && win.Opacity >= 1.0 && !(bool)win.GetValue(FlashGuardProperty))
                        {
                            win.SetValue(FlashGuardProperty, true);
                            win.Opacity = 0;
                            win.ContentRendered += WindowContentRenderedOnce;
                        }
                        ORT一键报告.Services.WindowThemeHelper.ApplyToWindow(win);
                        // 字体/字号/字重设置对所有窗口生效
                        if (ServiceProvider?.GetService(typeof(AppSettingsService)) is AppSettingsService settings)
                        {
                            settings.ApplyFont(win);
                        }
                    }));
                // 主题运行时切换：对所有已打开窗口重新应用
                ORT一键报告.Services.ThemeService.ThemeChanged +=
                    ORT一键报告.Services.WindowThemeHelper.ApplyToAllWindows;

                // 使用自定义本地化提供程序（直接读取 Resources.Strings 资源），
                // 解决 WPFLocalizeExtension 内置 Provider 对含中文程序集名解析失败、UI 显示 Key:xxx 的问题。
                WPFLocalizeExtension.Engine.LocalizeDictionary.Instance.DefaultProvider =
                    new ORT一键报告.Services.OrtLocalizationProvider();

                ServiceCollection services = new();
                // Services
                services.AddSingleton<IPathService, PathService>();
                services.AddSingleton<AppSettingsService>();
                services.AddSingleton<ReportService>();
                services.AddSingleton<DatabaseService>();
                services.AddSingleton<AuthService>();
                // 公司平台（EIP）账号登录 + ORT 看板取数：登录态与会话、取数设置、报表取数
                services.AddSingleton<FineReportClient>();
                services.AddSingleton<OrtBoardSettingsService>();
                services.AddSingleton<PortalAccountService>();
                services.AddSingleton<PortalBackupClient>();
                services.AddSingleton<OrtBoardService>();
                services.AddSingleton<IPermissionService, PermissionService>();
                services.AddSingleton<PlanExcelService>();
                services.AddSingleton<AdminService>();
                services.AddSingleton<ReviewService>();
                services.AddSingleton<Services.Sap.SapService>();
        services.AddSingleton<Services.OrtRegistrationService>();
        services.AddSingleton<Services.OrtUploadService>();
        services.AddSingleton<Services.OrtAutoUploadService>();
        services.AddSingleton<Services.OrtReportStatusService>();
                services.AddSingleton<MailService>();
                services.AddSingleton<MailNotifier>();
                services.AddSingleton<ReportGenerationService>();
                services.AddSingleton<ReportTemplateService>();
                services.AddSingleton<TestPlanService>();
                services.AddSingleton<PlanIndexService>();
                services.AddSingleton<PlanIndexScheduler>();
                services.AddSingleton<PreIssueService>();
                services.AddSingleton<PreIssueExportService>();
                services.AddSingleton<PreIssueReminderScheduler>();
                services.AddSingleton<DatabaseBackupService>();
                services.AddSingleton<DatabaseBackupScheduler>();
                services.AddSingleton<ReportScanService>();
                services.AddSingleton<ReportScanScheduler>();
                services.AddSingleton<HighCostTaskCoordinator>();

                // ViewModels
                services.AddTransient<MainViewModel>();
                services.AddTransient<MainReportViewModel>();
                services.AddTransient<BaseReportPageViewModel>();
                services.AddTransient<EMIReportViewModel>();
                services.AddTransient<EMISetupViewModel>();
                services.AddSingleton<SettingsViewModel>();
                services.AddTransient<MainSettingsViewModel>();
                services.AddTransient<ReturnLineViewModel>();
                services.AddTransient<ReturnLineSingleViewModel>();
                services.AddTransient<PlansViewModel>();
                services.AddTransient<PreIssueViewModel>();

                ServiceProvider = services.BuildServiceProvider();

                // 数据库/附件/配图都在「数据文件夹」里（可在设置中改到远程共享）：
                // 先确认它可用；配置路径启动失败时 DatabaseService 会自动回退到程序目录下的默认 Data 文件夹，
                // 连默认目录也不可用时才报致命错误退出（避免程序带着半个数据库往下跑）
                try
                {
                    DatabaseService db = ServiceProvider.GetRequiredService<DatabaseService>();
                    if (db.IsUsingFallbackDataFolder)
                    {
                        logger.Warn($"已回退到默认数据文件夹: {db.DataDir}（原配置路径: {db.ConfiguredDataFolder}）");
                        _ = MessageBoxEx.Show(
                            string.Format(LanguageService.Get("Db_FallbackToDefaultFormat"),
                                db.ConfiguredDataFolder, db.DataDir, db.FallbackReason),
                            LanguageService.Get("Db_FallbackToDefaultTitle"),
                            MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }
                catch (DataFolderUnavailableException ex)
                {
                    logger.Fatal(ex, "数据文件夹不可用，程序无法启动");
                    _ = MessageBoxEx.Show(ex.Message, LanguageService.Get("Cap_Error"),
                        MessageBoxButton.OK, MessageBoxImage.Error);
                    Shutdown(1);
                    return;
                }

                // 历史脏数据修正：早期版本会把计划表里的 Excel 公式原文（客户栏的
                // IF(ISBLANK(...),"",VLOOKUP(...)) 之类）写进数据库，启动时统一改写为 #N/A
                try
                {
                    int fixedCount = ServiceProvider.GetRequiredService<PlanExcelService>().FixFormulaTextValues();
                    if (fixedCount > 0)
                    {
                        logger.Info($"启动时修正公式文本脏数据: {fixedCount}条");
                    }
                }
                catch (Exception ex)
                {
                    logger.Warn(ex, "启动时修正公式文本脏数据失败");
                }

                // 登录入口前置：先决定身份（登录 / 游客 / 退出），再打开主界面。
                // 原「取消」语义改为「退出程序」；新增「游客登录」以 CurrentUser=null 进入。
                Main.Views.WindowLogin login = new();
                bool? loginResult = login.ShowDialog();
                if (loginResult != true && !login.IsGuestMode)
                {
                    // 用户点了「退出」：不打开主窗口，直接结束
                    logger.Info("用户在登录窗口选择退出，程序关闭");
                    Shutdown(0);
                    return;
                }
                logger.Info(loginResult == true ? "登录成功，打开主界面" : "以游客身份进入主界面");

                // 手动创建主窗口（App.xaml 已去掉 StartupUri，以便登录前置）
                MainWindow mainWindow = new()
                {
                    // 开机自启到后台：带上 --background 启动时不弹主窗口，直接进托盘（后台任务照常跑）
                    StartInBackground = StartupManager.StartsInBackground(e.Args)
                };
                // 显式登记为主窗口：任务栏、Toast 定位与 Owner 归属都依赖它（登录窗口是启动阶段的临时窗口）
                MainWindow = mainWindow;

                // 监听「又开了一个」的请求：主窗口就绪后，把它转回 UI 线程并显示主窗口
                InstanceActivationRequested += () => Dispatcher.Invoke(mainWindow.RestoreFromBackground);

                // 系统注销/关机时不再拦截主窗口关闭
                SessionEnding += (s, args) => mainWindow.AllowExitForSessionEnding();

                if (mainWindow.StartInBackground)
                {
                    // 自启到后台：主窗口照常打开，同时把托盘/后台能力先就绪（关闭窗口即收进后台）
                    logger.Info("按 --background 参数启动：打开主窗口，同时托盘就绪");
                    mainWindow.StartWithBackgroundReady();
                }
                else
                {
                    mainWindow.Show();
                }

                if (_activationPending)
                {
                    // 登录窗口阶段用户又双击了一次图标：这里补上「显示窗口」的动作
                    _activationPending = false;
                    logger.Info("登录期间收到过重复启动请求，把主窗口显示出来");
                    mainWindow.RestoreFromBackground();
                }

                // 每次正常启动只检查一次；共享目录不可用时静默记日志，不阻塞登录和主界面。
                _ = UpdateService.CheckAndPromptAsync(mainWindow, manual: false);

                // 主窗口显示后启动闲置报告扫描调度（与计划索引调度并列）
                try
                {
                    ServiceProvider.GetRequiredService<ReportScanScheduler>().Start();
                }
                catch (Exception ex)
                {
                    logger.Warn($"启动闲置报告扫描失败: {ex.Message}");
                }

                // 预领的更新提醒：月排程每周一次、ORT看板每天一次的固定时间提醒导入更新
                try
                {
                    PreIssueReminderScheduler reminder = ServiceProvider.GetRequiredService<PreIssueReminderScheduler>();
                    reminder.Prompted += (kind, message) => ToastService.Show(message, ORT一键报告.Main.Views.ToastType.Warning);
                    reminder.Start();
                }
                catch (Exception ex)
                {
                    logger.Warn($"启动预领更新提醒失败: {ex.Message}");
                }

                // 主窗口显示后启动数据库定时备份（每周一次全量 + 每天一次增量）
                try
                {
                    DatabaseBackupScheduler backupScheduler = ServiceProvider.GetRequiredService<DatabaseBackupScheduler>();
                    backupScheduler.Finished += message => ToastService.Show(message, ORT一键报告.Main.Views.ToastType.Info);
                    backupScheduler.Start();
                }
                catch (Exception ex)
                {
                    logger.Warn($"启动数据库定时备份失败: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                logger.Fatal(ex, "程序启动失败");
                throw;
            }
        }

        /// <summary>以管理员身份运行时只打开「SAP和BAP 共用账号」配置窗口，保存/关闭后直接退出。</summary>
        private void RunSapAdminSettings()
        {
            ShutdownMode = ShutdownMode.OnExplicitShutdown;
            try
            {
                ORT一键报告.Services.LanguageService.Initialize();
                ORT一键报告.Services.ThemeService.Initialize();
                WPFLocalizeExtension.Engine.LocalizeDictionary.Instance.DefaultProvider =
                    new ORT一键报告.Services.OrtLocalizationProvider();
                ServiceCollection services = new();
                services.AddSingleton<ORT一键报告.Services.DatabaseService>();
                services.AddSingleton<ORT一键报告.Services.Sap.SapService>();
                ServiceProvider = services.BuildServiceProvider();
                ORT一键报告.Plans.Views.WindowSapAdminSettings dialog = new();
                dialog.ShowDialog();
            }
            catch (Exception ex)
            {
                logger.Error(ex, "打开 SAP和BAP 管理员配置窗口失败");
                _ = MessageBoxEx.Show("打开管理员配置窗口失败：" + ex.Message, "ORT实验室管理系统",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                Shutdown(0);
            }
        }

        /// <summary>
        /// 界面线程未处理异常的兜底：记日志、弹一次友好提示，然后继续运行。
        /// 只兜底不吞错——信息都进日志（Help → 查看日志），方便事后定位。
        /// </summary>
        private void OnDispatcherUnhandledException(object sender, System.Windows.Threading.DispatcherUnhandledExceptionEventArgs e)
        {
            try
            {
                logger.Error(e.Exception, "界面线程未处理异常（已拦截，程序继续运行）");
                string hint = e.Exception?.Message ?? "";
                _ = MessageBoxEx.Show(
                    $"刚才这个操作出错了，程序会继续运行（详细信息已记入日志）。\n\n{hint}\n\n"
                    + "如果接下来界面表现不正常，请先把要保存的内容保存好，再重启程序。",
                    "ORT实验室管理系统", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch
            {
                // 连提示都弹不出来：不能再抛
            }
            e.Handled = true;
        }

        /// <summary>
        /// 开窗防闪标记（附加属性）：每个窗口只做一次透明处理，重复 Loaded 不会再次置空
        /// </summary>
        private static readonly DependencyProperty FlashGuardProperty =
            DependencyProperty.RegisterAttached("FlashGuard", typeof(bool), typeof(App), new PropertyMetadata(false));

        /// <summary>
        /// 一键重启：启动一个新的程序实例并退出当前实例（用于"数据文件夹"这类需重启才生效的设置）
        /// </summary>
        public static void RestartApplication()
        {
            try
            {
                string exe = System.Reflection.Assembly.GetEntryAssembly()?.Location
                    ?? System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName;
                if (!string.IsNullOrEmpty(exe) && File.Exists(exe))
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = exe,
                        WorkingDirectory = AppDomain.CurrentDomain.BaseDirectory,
                        UseShellExecute = true
                    });
                }
            }
            catch (Exception ex)
            {
                logger.Warn(ex, "重启程序失败");
            }
            Current.Shutdown();
        }

        /// <summary>
        /// 首帧渲染完成后恢复不透明（配合开窗防闪处理；只订阅一次，触发后即解除）
        /// </summary>
        private static void WindowContentRenderedOnce(object sender, EventArgs e)
        {
            if (sender is not Window window)
            {
                return;
            }
            window.ContentRendered -= WindowContentRenderedOnce;
            window.Opacity = 1;
        }

        protected override void OnExit(ExitEventArgs e)
        {
            IsExiting = true;
            logger.Info("程序退出");
            try
            {
                Utils.Report.ClearTempDir();
            }
            catch (Exception ex)
            {
                logger.Warn($"清理临时目录失败: {ex.Message}");
            }
            // 托盘图标与单实例互斥体都要收干净，避免残留图标或让下一次启动误判为"已有一个在运行"
            try
            {
                (MainWindow as ORT一键报告.MainWindow)?.DisposeTrayIcon();
            }
            catch (Exception ex)
            {
                logger.Warn($"释放托盘图标失败: {ex.Message}");
            }
            SingleInstanceManager.Release();
            (ServiceProvider as IDisposable)?.Dispose();
            LogManager.Shutdown();
            base.OnExit(e);
        }
    }
}
