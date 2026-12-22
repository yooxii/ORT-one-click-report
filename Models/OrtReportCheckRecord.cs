using FreeSql.DataAnnotations;
using System;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 报告检查结果的持久化记录（ort_report_check_cache 表）：每个报告文件夹保存最近一次检查/打包结果
    /// （完整 OrtReportCheckResult JSON，含逐项明细）。再次打开「检查完成情况」时直接显示上次结果、
    /// 不重新检查；点窗口里的「刷新」才重新检查并覆盖这条记录。
    /// </summary>
    [Table(Name = "ort_report_check_cache")]
    [Index("uk_ort_report_check_folder", nameof(FolderKey), true)]
    public sealed class OrtReportCheckRecord
    {
        [Column(IsPrimary = true, IsIdentity = true)]
        public long Id { get; set; }

        /// <summary>报告文件夹规范化路径（大写、去末尾斜杠），唯一键</summary>
        [Column(StringLength = 1024, IsNullable = false)]
        public string FolderKey { get; set; } = "";

        /// <summary>报告文件夹原始路径（显示/排查用）</summary>
        [Column(StringLength = 1024, IsNullable = true)]
        public string Folder { get; set; } = "";

        /// <summary>OrtReportCheckResult 的 JSON（含 Items/Issues/Warnings/人工判定等全部字段）</summary>
        [Column(DbType = "text", IsNullable = true)]
        public string ResultJson { get; set; } = "";

        /// <summary>检查/刷新时间</summary>
        public DateTime? CheckedAt { get; set; }

        /// <summary>操作人（显示名 / 工号，取不到时为本机用户）</summary>
        [Column(StringLength = 128, IsNullable = true)]
        public string CheckedBy { get; set; } = "";
    }
}
