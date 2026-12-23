using System;
using System.Collections.Generic;
using ORT一键报告.Services;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 本机设置（程序目录 Data\local_settings.json，**只有一个文件**）：
    /// 只保存"必须留在本机"的设置项——
    /// 1) 数据文件夹位置（数据库/附件/配图等全部数据都放在那里，可在远程共享上）；
    /// 2) ATE / EMI 源数据路径（各台电脑自己的目录）；
    /// 3)（旧位置遗留、仅用于迁移）登录 cookie 字段——凭据已改存到当前用户目录 %LocalAppData%（见 LoginCredentialStore）；
    /// 4) 计划表列布局；
    /// 5) 最近搜索记忆（搜索框的历史关键字）。
    /// 其余设置（界面、邮件、业务路径等）随数据库放在数据文件夹里，多台电脑共用。
    /// 反序列化时缺失的项一律保持默认值，因此旧版本文件（或手工精简过的文件）都能读。
    /// </summary>
    public class LocalSettings
    {
        /// <summary>
        /// 数据文件夹：数据库、附件（OleFiles）、配图（PlanImages）等全部业务数据都在这里，
        /// 可以是本地目录，也可以是 \\服务器\共享\目录 之类的 UNC 路径；为空表示程序目录\Data。
        /// </summary>
        public string DataFolder { get; set; }

        /// <summary>
        /// 数据库文件夹：ort_plans.db 所在目录（由安装程序配置）。
        /// 为空表示沿用 DataFolder（旧版本行为）；填写后数据库与附件/配图分开存放。
        /// </summary>
        public string DatabaseFolder { get; set; }

        /// <summary>ATE 源数据路径（本机目录）</summary>
        public string AteDataPath { get; set; }

        /// <summary>EMI 源数据路径（本机目录）</summary>
        public string EmiDataPath { get; set; }

        /// <summary>【旧位置遗留、仅用于迁移】登录用户名；凭据已改存用户目录，迁移后为 null</summary>
        public string LoginUsername { get; set; }

        /// <summary>【旧位置遗留、仅用于迁移】DPAPI 加密后的登录密码；凭据已改存用户目录，迁移后为 null</summary>
        public string LoginPasswordEnc { get; set; }

        /// <summary>【旧位置遗留、仅用于迁移】登录到期时间；凭据已改存用户目录，迁移后为 null</summary>
        public DateTime? LoginExpiry { get; set; }

        /// <summary>计划表列布局（"requisitions" / "plans" → 列键列表）</summary>
        public Dictionary<string, List<string>> PlansLayout { get; set; }

        /// <summary>最近搜索记忆（领退表/计划表共用搜索框，最新在前，最多 10 条）</summary>
        public List<string> PlanSearchHistory { get; set; }

        /// <summary>后台运行设置（本机：最小化到后台 / 开机自启）</summary>
        public BackgroundSettings Background { get; set; } = new BackgroundSettings();

        /// <summary>领退和计划窗口的页签布局（哪些页签显示、当前页签、浮在窗口外的页签与位置）</summary>
        public PlansTabsLayout PlansTabs { get; set; } = new PlansTabsLayout();

        /// <summary>预领的更新提醒设置（每周排程提醒 / 每天看板提醒，本机保存）</summary>
        public PreIssueReminderSettings PreIssueReminders { get; set; } = new PreIssueReminderSettings();

        /// <summary>SAP和BAP（SIM44 回线工令）连接设置（本机保存：不同厂区/测试库可能用不同别名）</summary>
        public SapSettings Sim44 { get; set; } = new SapSettings();

        /// <summary>
        /// SP程序集里各程式 exe 的路径覆盖（条目 id → 完整路径）。
        /// 默认路径写在 <see cref="SpProgramInfo.DefaultPath"/>，厂区不一样时改这里，不动代码。
        /// </summary>
        public Dictionary<string, string> SpPrograms { get; set; }
    }

    /// <summary>
    /// SAP和BAP 回线工令（SIM44 表）的连接设置，存本机：
    /// 数据库别名走 Oracle 的 tnsnames（默认与 BDE 别名 BSFC 指向同一个库），
    /// 表名允许带 schema 前缀（例如 APITECH.SIM44），桥接程序路径用于非常规安装位置。
    /// </summary>
    public class SapSettings
    {
        /// <summary>业务域：默认库（SIM44 / SIM621 / OQC / 库存都在这）</summary>
        public const string BaseDomain = "base";

        /// <summary>业务域：月排程 / 成品領退料查詢（原 C_IVI540_BL / C_IVR621_BL；IVM540 / IVM530_MP 在 BMRP2）</summary>
        public const string ScheduleDomain = "schedule";

        /// <summary>SAP 环境默认数据源（actelap 那批程式用的 BSFC 库：SIM44 / SIM621 / OQC）</summary>
        public const string DefaultSapSource = "NT_BSFC.WORLD";

        /// <summary>BAP 环境默认数据源（acbelap 那批程式用的 BMRP2 库：IVM540 / IVM530_MP）</summary>
        public const string DefaultBapSource = "AIX_BMRP2.world";

        /// <summary>Oracle 连接别名（tnsnames.ora 里的名字）</summary>
        public string DataSource { get; set; } = "NT_BSFC.WORLD";

        /// <summary>
        /// 月排程 / 成品領退料查詢用的数据源：这两张表（IVM540 / IVM530_MP）在 BMRP2 库，
        /// 旧程式 C_IVI540_BL / C_IVR621_BL 的 BDE 别名就是 bmrp2 → AIX_BMRP2.world。
        /// 留空表示和默认库一样。
        /// </summary>
        public string ScheduleDataSource { get; set; } = "AIX_BMRP2.world";

        /// <summary>按业务域取数据源（空值回退到默认库）</summary>
        public string DataSourceFor(string domain)
        {
            if (string.Equals(domain, ScheduleDomain, StringComparison.Ordinal))
            {
                return string.IsNullOrWhiteSpace(ScheduleDataSource) ? DataSource : ScheduleDataSource.Trim();
            }
            return DataSource;
        }

        /// <summary>表名（可带 schema，默认 SIM44）</summary>
        public string Table { get; set; } = "SIM44";

        /// <summary>桥接程序完整路径（留空则在程序目录下自动查找）</summary>
        public string BridgePath { get; set; }

        /// <summary>上次使用的数据库账号（只记账号，密码单独加密存用户目录）</summary>
        public string LastUser { get; set; }

        /// <summary>
        /// 历史字段：早期版本用来配置报告共享目录。现网旧程式固定写 \\bnt56\e-lab$\，
        /// 程序已改用 <c>OrtUploadService.ReportShareRoot</c> 常量，不再读取本字段作为上传目标（保留仅为兼容旧 json）。
        /// </summary>
        public string OrtShareRoot { get; set; } = @"\\bnt56\e-lab$\";

        /// <summary>报告上传人默认工号（原程式填的是上传人员，用户常用 20003428）</summary>
        public string OrtUploadUser { get; set; } = "20003428";

        /// <summary>自动上传报告时登记的测试人员默认工号；为空时自动流程不执行并提示到设置里填写</summary>
        public string OrtTestUser { get; set; } = "";

        /// <summary>自动上传报告时写入 SIM621.FILE_VER 的默认版本（老程式默认 A01）</summary>
        public string OrtReportVersion { get; set; } = "A01";

        /// <summary>
        /// 报告开始日期（Waterfall 第一天）最多可比计划开始日期晚几天；默认 3 天。
        /// 无论设多少天，报告开始日期都**不允许早于**计划开始日期。
        /// </summary>
        public int OrtPlanStartToleranceDays { get; set; } = OrtStartDateRules.DefaultGraceDays;

        /// <summary>
        /// 报告检查通过后的 zip 打包输出目录（检查完成情况、右键自动上传和报告检查窗口共用）；
        /// 留空时使用 OrtReportCheckService.DefaultPackageOutDir（当前现场的「初始報告(待審核)」目录）。
        /// </summary>
        public string OrtPackageOutDir { get; set; } = OrtReportCheckService.DefaultPackageOutDir;

        /// <summary>登记测试记录时默认的事业部代码（原程式下拉是 H/P/E）</summary>
        public string OrtDivisionCode { get; set; } = "H";

        /// <summary>
        /// 小工令 / 機種 / 月排程查詢用的事業部代碼（原 C_IVI540_BL 的 DIV 參數，對應 IVM540/IVM05 的 DIVISION_CODE）。
        /// 默认 H；厂区不同可在 SAP和BAP 连接设置里改。
        /// </summary>
        public string ProductionDivisionCode { get; set; } = "H";

        /// <summary>登记测试记录时默认的测试类别（原程式下拉第一项是 Reliability）</summary>
        public string OrtTestType { get; set; } = "Reliability";

        /// <summary>
        /// 计划表「负责人」→ 工号的模糊映射（一行一个，写成 `Gang_Li=20302362`）：
        /// 登记测试记录时用它在 TEST_USER 里填工号，对不上就留空让你手填。
        /// </summary>
        public string OrtTesterMap { get; set; } = "Gang_Li=20302362;Lucas Li=22400616;Nora=22400617";

        /// <summary>新增领用/计划时，「同时登记 SAP和BAP 测试记录」默认勾选</summary>
        public bool OrtRegisterByDefault { get; set; }
    }

    /// <summary>
    /// 领退和计划窗口的外层页签布局（本机保存）：
    /// 三个页签（领退表 / 计划表 / 预领）可以显示或隐藏、可以拖动改顺序、可以浮在窗口外单独摆放，
    /// 关闭窗口时把状态记到这里，下次打开按记忆恢复。
    /// </summary>
    public class PlansTabsLayout
    {
        /// <summary>页签的排列顺序（拖动页签改的顺序；缺的页签按默认顺序补在后面）</summary>
        public List<string> Order { get; set; }

        /// <summary>当前显示的页签 id（requisitions / plans / preissue），按顺序排列</summary>
        public List<string> Visible { get; set; }

        /// <summary>当前选中的页签 id</summary>
        public string Active { get; set; }

        /// <summary>浮在窗口外的页签 id</summary>
        public List<string> Floating { get; set; }

        /// <summary>浮动窗口的位置与大小（页签 id → "x,y,width,height"）</summary>
        public Dictionary<string, string> Bounds { get; set; }
    }

    /// <summary>
    /// 预领的更新提醒设置（本机保存）：
    /// 月排程每周固定时间提醒导入更新，ORT 看板每天固定时间提醒导入更新。
    /// 时间用 HH:mm 文本保存，星期用 DayOfWeek 名称保存，避免跨版本序列化问题。
    /// </summary>
    public class PreIssueReminderSettings
    {
        /// <summary>每周排程提醒开关</summary>
        public bool WeeklyEnabled { get; set; } = true;

        /// <summary>每周排程提醒的星期（Monday..Sunday）</summary>
        public string WeeklyDay { get; set; } = "Monday";

        /// <summary>每周排程提醒的时间（HH:mm）</summary>
        public string WeeklyTime { get; set; } = "08:30";

        /// <summary>每天看板提醒开关</summary>
        public bool DailyEnabled { get; set; } = true;

        /// <summary>每天看板提醒的时间（HH:mm）</summary>
        public string DailyTime { get; set; } = "08:30";

        /// <summary>上一次排程提醒的日期（yyyy-MM-dd），同一天只提醒一次</summary>
        public string LastWeeklyPrompt { get; set; }

        /// <summary>上一次看板提醒的日期（yyyy-MM-dd），同一天只提醒一次</summary>
        public string LastDailyPrompt { get; set; }
    }

    /// <summary>
    /// 后台运行设置（保存在本机 local_settings.json）：
    /// 「最小化到后台」只影响本机的窗口关闭行为，「开机自启」要写当前用户的注册表启动项，
    /// 因此这两项都跟随本机，不随数据库共享给其他电脑。
    /// 远程路径（网络共享 / 网络盘 / SUBST 虚拟盘）里的程序不登记开机自启，见 StartupManager。
    /// </summary>
    public class BackgroundSettings
    {
        /// <summary>关闭主窗口时最小化到后台（托盘）；未勾选则直接关闭程序。默认勾选</summary>
        public bool MinimizeToTrayOnClose { get; set; } = true;

        /// <summary>开机自启（当前用户，无需管理员权限）</summary>
        public bool AutoStart { get; set; }

        /// <summary>开机自启时直接进后台（托盘），不弹出主窗口</summary>
        public bool AutoStartToBackground { get; set; }
    }
}
