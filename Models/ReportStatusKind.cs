namespace ORT一键报告.Models
{
    /// <summary>
    /// 报告状态（Plan.ReportStatus）的取值：
    /// - <see cref="Complete"/>：eLab(SIM621) 唯一匹配到的记录且报告名、报告路径都有值；
    /// - <see cref="InProgress"/>：eLab 查不到、有多条匹配，或有记录但报告还没上传；
    /// - <see cref="NotRequired"/> 只能由用户手工设置，设置后自动同步不再覆盖该记录。
    /// 值直接落库为字符串，界面显示与存储一致（无需再做映射）。
    /// </summary>
    public static class ReportStatusKind
    {
        /// <summary>已上传：eLab 有唯一匹配记录且 FILE_NAME / FILE_PATH 都非空</summary>
        public const string Complete = "已上传";

        /// <summary>
        /// 旧取值：这个状态以前叫「已完成」。启动时由数据库迁移统一改成「已上传」，
        /// 这里保留常量供迁移与兼容判断使用。
        /// </summary>
        public const string LegacyComplete = "已完成";

        /// <summary>进行中：eLab 未查到、匹配不唯一，或记录存在但报告尚未上传</summary>
        public const string InProgress = "进行中";

        /// <summary>无要求：用户手工覆盖，自动同步不再改动</summary>
        public const string NotRequired = "无要求";

        /// <summary>下拉框选项（按"自动可产出 → 用户专属"排序）</summary>
        public static readonly string[] All = [Complete, InProgress, NotRequired];

        /// <summary>
        /// 该值是否被用户锁定（扫描不再覆盖）：仅「无要求」锁定；
        /// null / 空串 / 已上传 / 进行中 都允许扫描按两层校验结果重写。
        /// </summary>
        public static bool IsUserLocked(string value) => (value ?? "").Trim() == NotRequired;

        /// <summary>
        /// 判断值是否合法（null/空串视为"尚未设置"，也合法）；
        /// 旧值「已完成」在迁移跑完之前也认，避免误报校验错误。
        /// </summary>
        public static bool IsValid(string value)
            => string.IsNullOrWhiteSpace(value)
               || value == Complete
               || value == LegacyComplete
               || value == InProgress
               || value == NotRequired;
    }
}
