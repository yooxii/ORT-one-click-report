using System.Collections.Generic;

namespace ORT一键报告.Models
{
    /// <summary>
    /// ORT 报告「检查 / 打包 / 上传清单」用的参数。对应原 Python 工具 check.py 的 Options。
    /// </summary>
    public sealed class OrtReportCheckOptions
    {
        /// <summary>第一层：TestStatus 的 TOTAL/UNITS/FAIL 数量校验</summary>
        public bool CheckLayer1 { get; set; } = true;

        /// <summary>第二层：Report 是否齐全 + 每份报告 F6 不早于 Waterfall</summary>
        public bool CheckLayer2 { get; set; } = true;

        /// <summary>F6 允许比 Waterfall 早的天数（默认 0，早一天都不行）</summary>
        public int StartToleranceDays { get; set; }

        /// <summary>对应计划表的开始日期（yyyyMMdd）；有值时校验报告开始日期不得早于它，最多可晚 PlanStartGraceDays 天</summary>
        public string PlanStartDate { get; set; } = string.Empty;

        /// <summary>报告开始日期最多可比计划开始日期晚几天（不能早于计划开始日期）</summary>
        public int PlanStartGraceDays { get; set; }

        /// <summary>严格模式：TOTAL == UNITS 时还要求 FAIL == 0</summary>
        public bool StrictTotal { get; set; }

        /// <summary>检查通过就打包</summary>
        public bool DoZip { get; set; } = true;

        /// <summary>zip 内保留顶层报告文件夹名（false = 平铺）</summary>
        public bool ZipKeepRoot { get; set; } = true;

        /// <summary>目标 zip 已存在时覆盖（false = 直接用现成的）</summary>
        public bool ZipOverwrite { get; set; } = true;

        /// <summary>跳过「已完成清单」里已经传过的报告文件夹</summary>
        public bool SkipDone { get; set; } = true;

        /// <summary>续接输出目录里已有的上传清单（完整的跳过、缺的只补缺）</summary>
        public bool ResumeManifest { get; set; } = true;

        /// <summary>zip 与清单的输出目录；留空 = 报告文件夹同级 / 第一个搜索路径</summary>
        public string OutDir { get; set; }

        /// <summary>人工判定 PASS 记录文件路径；仅测试/隔离用，生产留空走数据文件夹里的默认记录</summary>
        internal string ManualPassStorePath { get; set; }
    }

    /// <summary>
    /// 单个测试项目（TestStatus 的一行）在两层检查里的判定结果。Sub 用文本保存，
    /// 避免 Excel 里 1.1 被读成 1.1000001 这种二进制浮点误差。
    /// </summary>
    public sealed class OrtReportTestItem
    {
        /// <summary>TestStatus 表里的行号</summary>
        public int Row { get; set; }

        /// <summary>子编号，如 1.1</summary>
        public string Sub { get; set; }

        /// <summary>测试项目名称</summary>
        public string Name { get; set; }

        /// <summary>UNITS UNDER TEST 原样文本</summary>
        public string UnitsText { get; set; }

        /// <summary>TOTAL 原样文本</summary>
        public string TotalText { get; set; }

        /// <summary>FAIL 原样文本</summary>
        public string FailText { get; set; }

        /// <summary>OK / NG</summary>
        public string Status { get; set; } = "OK";

        /// <summary>NG 的原因，多个用「; 」连起来</summary>
        public string Reason { get; set; } = string.Empty;

        /// <summary>Report 目录里匹配到的报告文件名</summary>
        public string ReportFile { get; set; } = string.Empty;

        /// <summary>该报告 F6 的日期（yyyy/MM/dd）</summary>
        public string ReportStart { get; set; } = string.Empty;

        /// <summary>Waterfall 里该项目最早的日期（yyyy/MM/dd）</summary>
        public string WaterfallDate { get; set; } = string.Empty;
    }

    /// <summary>单个报告文件夹的检查结果。</summary>
    public sealed class OrtReportCheckResult
    {
        /// <summary>
        /// 报告解析/文件匹配规则版本。旧缓存没有该字段（0）或小于当前版本时自动失效，首次打开重新检查；
        /// 以后更改报告匹配/名称解析规则时递增这里。
        /// </summary>
        public const int CurrentRuleVersion = 2;

        public int RuleVersion { get; set; }

        /// <summary>报告文件夹的完整路径</summary>
        public string Folder { get; set; } = string.Empty;

        /// <summary>报告文件夹名（清单里用它做去重键）</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>机种（从「* ORT Test Report*.xlsx」文件名推）</summary>
        public string Model { get; set; } = string.Empty;

        /// <summary>Waterfall 里第一个 S/N</summary>
        public string Sn { get; set; } = string.Empty;

        /// <summary>Cover 的 TEST DATE（原样）</summary>
        public string TestDate { get; set; } = string.Empty;

        /// <summary>开始日期（yyyyMMdd，Waterfall 日期栏第一天）</summary>
        public string StartDate { get; set; } = string.Empty;

        /// <summary>结束日期（yyyyMMdd，Cover 「APPROVED BY」右侧 DATE 下方）</summary>
        public string EndDate { get; set; } = string.Empty;

        /// <summary>打出来的 zip 路径（没打包时为空）</summary>
        public string Zip { get; set; } = string.Empty;

        /// <summary>检查是否通过</summary>
        public bool Ok { get; set; }

        /// <summary>是不是从旧清单续接来的（没有重跑校验）</summary>
        public bool Resumed { get; set; }

        /// <summary>清单状态：待上传 / 已完成 / 失败</summary>
        public string Status { get; set; } = OrtReportStatus.Pending;

        /// <summary>清单备注</summary>
        public string Note { get; set; } = string.Empty;

        /// <summary>由 TestStatus 的 FAIL 数量推出来的报告测试结果：PASS / FAIL / 空（解析不到不猜）</summary>
        public string TestResult { get; set; } = string.Empty;

        /// <summary>是否由人工判定 PASS（自动检查原本未通过）</summary>
        public bool ManualPass { get; set; }

        /// <summary>人工判定的说明（操作人/时间）</summary>
        public string ManualPassNote { get; set; } = string.Empty;

        /// <summary>不通过的原因</summary>
        public List<string> Issues { get; } = new List<string>();

        /// <summary>被人工判定 PASS 放行的自动检查问题（原始自动检查结论）</summary>
        public List<string> WaivedIssues { get; } = new List<string>();

        /// <summary>提示（不算失败，比如检测到 Excel 锁文件）</summary>
        public List<string> Warnings { get; } = new List<string>();

        /// <summary>逐项判定明细</summary>
        public List<OrtReportTestItem> Items { get; } = new List<OrtReportTestItem>();
    }

    /// <summary>上传清单的一行（也叫「上传信息」，按机种分类用）。</summary>
    public sealed class OrtReportRow
    {
        public string Model { get; set; } = string.Empty;

        public string Folder { get; set; } = string.Empty;

        public string Sn { get; set; } = string.Empty;

        /// <summary>开始日期，yyyyMMdd</summary>
        public string StartDate { get; set; } = string.Empty;

        /// <summary>结束日期，yyyyMMdd</summary>
        public string EndDate { get; set; } = string.Empty;

        /// <summary>压缩包绝对路径</summary>
        public string Zip { get; set; } = string.Empty;

        /// <summary>
        /// 报告检查/打包工具给出的报告名（来自 <see cref="OrtReportCheckResult.Name"/>）；
        /// 上传 SIM621.FILE_NAME 时用这个值，不从 zip 文件名重新截取。
        /// </summary>
        public string ReportName { get; set; } = string.Empty;

        /// <summary>由 TestStatus 推出来的测试结果：PASS / FAIL / 空（未知）</summary>
        public string TestResult { get; set; } = string.Empty;

        /// <summary>待上传 / 已完成 / 失败</summary>
        public string Status { get; set; } = OrtReportStatus.Pending;

        public string Note { get; set; } = string.Empty;
    }

    /// <summary>
    /// 只读报告主表就能拿到的信息（不跑两层校验、不打 zip）：
    /// 续接旧清单时用它补日期/SN，上传时用它带出测试人员、真实数量与工令。
    /// </summary>
    public sealed class OrtReportFolderMeta
    {
        public string Model { get; set; } = string.Empty;

        public string Sn { get; set; } = string.Empty;

        /// <summary>yyyyMMdd</summary>
        public string StartDate { get; set; } = string.Empty;

        /// <summary>yyyyMMdd</summary>
        public string EndDate { get; set; } = string.Empty;

        public string TestDate { get; set; } = string.Empty;

        /// <summary>Report 第一份报告 F4 的测试人员英文名</summary>
        public string TesterName { get; set; } = string.Empty;

        /// <summary>真实 UUT 数量（Waterfall 里带测试项目的 S/N 行数）</summary>
        public int Qty { get; set; }

        /// <summary>工令（Waterfall 里没有测试项目的那行 S/N）</summary>
        public string WorkOrder { get; set; } = string.Empty;

        /// <summary>带测试项目的 S/N 明细</summary>
        public List<string> SnList { get; } = new List<string>();
    }

    /// <summary>清单状态常量（与老工具、上传侧的取值保持一致，不要改字面量）。</summary>
    public static class OrtReportStatus
    {
        public const string Pending = "待上传";
        public const string Done = "已完成";
        public const string Fail = "失败";
    }
}
