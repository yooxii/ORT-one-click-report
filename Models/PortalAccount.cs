using FreeSql.DataAnnotations;
using System;
using System.Collections.Generic;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 公司平台（EIP 门户）账号登记（portal_accounts 表）。
    /// 用途：登录不再只认本地密码，改用公司平台账号验证；登录成功后平台会返回真实姓名，
    /// 这里把「账号（工号）→ 姓名 → 本程序身份组」的对应关系留档，
    /// 用来判断这个账号是不是本部门的人、以及进来以后是本程序的哪个身份。
    /// 注意：这个表在共享业务库里，只保留账号登记（工号/姓名/身份/最近登录时间）。
    /// 平台密码不再写进来——改存当前 Windows 用户的本机目录（PortalLoginStore，DPAPI CurrentUser 加密）。
    /// 下面的 PasswordEnc 列只为兼容旧库结构而保留，旧值不再读取，下次该账号登录时会清空。
    /// </summary>
    [Table(Name = "portal_accounts")]
    [Index("uk_portal_account", nameof(Account), true)]
    public class PortalAccount
    {
        [Column(IsPrimary = true, IsIdentity = true)]
        public long Id { get; set; }

        /// <summary>平台账号（工号，如 22400616）</summary>
        [Column(StringLength = 64, IsNullable = false)]
        public string Account { get; set; }

        /// <summary>平台登录后返回的姓名（如 "Lucas Li(B 李志斌)"），登录成功即刷新</summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string DisplayName { get; set; }

        /// <summary>邮箱（账号 + 公司邮箱域，默认 @acbel.com）</summary>
        [Column(StringLength = 128, IsNullable = true)]
        public string Email { get; set; }

        /// <summary>本程序身份组（<see cref="UserRole"/> 的字符串形式）：普通用户/技术员/审核员/管理员</summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string Role { get; set; }

        /// <summary>登录返回的区域（DH/DG…，用于判断是不是本部门）</summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string Region { get; set; }

        /// <summary>关联的本程序用户（users 表主键；由平台账号自动建/同步）</summary>
        public long UserId { get; set; }

        /// <summary>是否允许登录（取消勾选即可停用某人，不动历史数据）</summary>
        public bool IsActive { get; set; } = true;

        /// <summary>【旧版遗留】以前存进共享库的平台密码（DPAPI 加密）；现在不再写入/读取，仅用于升级时迁移当前 Windows 用户自己的那条</summary>
        [Column(StringLength = 512, IsNullable = true)]
        public string PasswordEnc { get; set; }

        /// <summary>最近一次登录成功时间</summary>
        public DateTime? LastLoginAt { get; set; }

        public DateTime CreatedAt { get; set; } = DateTime.Now;

        /// <summary>身份组枚举（未知/空按普通用户处理）</summary>
        [Column(IsIgnore = true)]
        [Newtonsoft.Json.JsonIgnore]
        public UserRole RoleKind
            => Enum.TryParse(Role, out UserRole role) && role != UserRole.Guest ? role : UserRole.GeneralUser;

        /// <summary>最近登录时间的文本（界面列显示用）</summary>
        [Column(IsIgnore = true)]
        [Newtonsoft.Json.JsonIgnore]
        public string LastLoginText => LastLoginAt?.ToString("yyyy/M/d HH:mm") ?? "";
    }

    /// <summary>
    /// 平台登录结果状态
    /// </summary>
    public enum PortalLoginStatus
    {
        /// <summary>登录成功</summary>
        Success,
        /// <summary>账号或密码为空</summary>
        EmptyCredentials,
        /// <summary>平台明确拒绝（账号或密码不对 / 账号被锁）</summary>
        InvalidCredentials,
        /// <summary>能登录平台，但不是本部门账号（区域不在允许列表里），也没有登记过身份</summary>
        NotDepartment,
        /// <summary>登记过但被停用</summary>
        Disabled,
        /// <summary>公司主平台暂时不可用，需要用户在弹出的窗口里完成备用网址的图形验证码验证</summary>
        BackupCaptchaRequired,
        /// <summary>备用网址验证已通过，但该账号还没有在本程序登记过部门身份（无法确定身份组，暂不放行）</summary>
        BackupAccountNotRegistered,
        /// <summary>网络/服务端错误（连不上、超时、返回格式不对）</summary>
        ServiceError
    }

    /// <summary>
    /// 一次平台登录的结果（界面据此提示，服务层不改界面）
    /// </summary>
    public class PortalLoginOutcome
    {
        /// <summary>结果状态</summary>
        public PortalLoginStatus Status { get; set; }

        /// <summary>给用户看的提示（成功时可为空）</summary>
        public string Message { get; set; }

        /// <summary>登录成功的平台账号</summary>
        public PortalAccount Account { get; set; }

        /// <summary>平台返回的姓名（登录成功后就是本程序的用户名/显示名）</summary>
        public string DisplayName { get; set; }

        /// <summary>平台返回的区域</summary>
        public string Region { get; set; }

        /// <summary>本次登录是否顺带新建/更新了本程序账号</summary>
        public bool Enrolled { get; set; }

        /// <summary>本次登录是否由备用验证网址验证通过（此时主平台暂时不可用，报表取数需等主平台恢复）</summary>
        public bool VerifiedByBackup { get; set; }

        /// <summary>需要用户输入备用网址验证码时的挑战信息（状态为 <see cref="PortalLoginStatus.BackupCaptchaRequired"/> 时非空）</summary>
        public BackupLoginChallenge Challenge { get; set; }

        public bool Success => Status == PortalLoginStatus.Success;
    }

    /// <summary>
    /// 备用验证网址的图形验证码挑战：交给界面弹窗显示图片、输入框与可选登录网域。
    /// 账号/密码留在服务内部，不放进这个对象。
    /// </summary>
    public class BackupLoginChallenge
    {
        /// <summary>本次备用验证的标识</summary>
        public string Id { get; set; }

        /// <summary>验证码图片字节（服务端返回的是 JPEG）</summary>
        public byte[] CaptchaImage { get; set; }

        /// <summary>验证码图片的 MIME 类型</summary>
        public string CaptchaContentType { get; set; }

        /// <summary>登录页上的网域下拉选项（有的站点没有这一项，列表为空）</summary>
        public List<BackupLoginDomainOption> Domains { get; set; } = [];

        /// <summary>弹窗默认选中的网域值（可空字符串，表示网页默认的「---」）</summary>
        public string DefaultDomain { get; set; } = "";
    }

    /// <summary>备用验证网址登录页上的一个登录网域选项</summary>
    public class BackupLoginDomainOption
    {
        /// <summary>提交给站点的值（如 DG、TW，网页默认项为空字符串）</summary>
        public string Value { get; set; } = "";

        /// <summary>网页上显示的文本</summary>
        public string Text { get; set; } = "";
    }

    /// <summary>
    /// 平台登录与身份判定设置（保存在 app_settings：portal.* 键）
    /// </summary>
    public class PortalAuthSettings
    {
        /// <summary>本部门允许的区域（逗号或分号分隔，如 "DG"；空表示不做区域判断，只认已登记账号）</summary>
        public string AllowedRegions { get; set; } = "DG";

        /// <summary>公司邮箱域（登录账号 + 这个域就是邮箱账号）</summary>
        public string EmailDomain { get; set; } = "acbel.com";

        /// <summary>同部门账号首次登录时自动登记成的身份组（UserRole 名称）</summary>
        public string AutoEnrollRole { get; set; } = nameof(UserRole.Technician);

        /// <summary>同区域账号首次登录是否自动登记（关掉后只有管理员手工登记过的账号能进）</summary>
        public bool AutoEnroll { get; set; } = true;

        /// <summary>允许的区域拆成列表</summary>
        public string[] RegionList =>
            string.IsNullOrWhiteSpace(AllowedRegions)
                ? []
                : AllowedRegions.Split([',', ';', '、', ' '], StringSplitOptions.RemoveEmptyEntries);
    }
}
