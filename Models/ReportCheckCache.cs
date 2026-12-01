using FreeSql.DataAnnotations;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 报告两层校验的缓存（report_check_cache 表）：按报告文件夹路径记住上次的判定结论与内容签名。
    /// 扫描时文件夹内容没变就直接用上次结论，不再重复打开 Excel；
    /// 签名里带上了「这次是只查第一层还是查两层」，换了模式会自动重算。
    /// </summary>
    public class ReportCheckCache
    {
        [Column(IsPrimary = true, IsIdentity = true)]
        public long Id { get; set; }

        /// <summary>
        /// 报告文件夹完整路径（唯一键；比较时忽略大小写）
        /// </summary>
        [Column(StringLength = 512, IsNullable = false)]
        public string FolderPath { get; set; }

        /// <summary>
        /// 内容签名：检查模式 + 主表与 Report 目录下文件的「数量 / 最新写入时间 / 总字节数」。
        /// 签名一致就认为文件夹没动过。
        /// </summary>
        [Column(StringLength = 256, IsNullable = false)]
        public string Signature { get; set; }

        /// <summary>
        /// 上次判定：两层校验是否通过
        /// </summary>
        [Column(IsNullable = false)]
        public bool Ok { get; set; }

        /// <summary>
        /// 上次判定的结论明细（与 <see cref="Plan.ReportCheckNote"/> 同源）
        /// </summary>
        [Column(StringLength = 500, IsNullable = true)]
        public string Note { get; set; }

        /// <summary>
        /// 判定时间
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? CheckedAt { get; set; }
    }
}
