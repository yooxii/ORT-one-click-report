using System;

namespace ORT一键报告.Models
{
    /// <summary>
    /// MES 数据库凭据（整个 MES 连接共用一份）。
    /// 密码用 DPAPI（当前 Windows 用户）加密后存在用户目录，只有同一台电脑的同一个 Windows 用户能解；
    /// <see cref="LastChangedAt"/> 用来算「公司要求 90 天变更一次」的到期日。
    /// </summary>
    public class MesCredential
    {
        /// <summary>个人数据库账号（用来验证「你是谁」）</summary>
        public string Username { get; set; }

        /// <summary>DPAPI 加密后的密码（Base64）</summary>
        public string PasswordEnc { get; set; }

        /// <summary>上次修改密码的日期（用于 90 天到期计算；未知时为 null）</summary>
        public DateTime? LastChangedAt { get; set; }

        /// <summary>上次成功登录的时间（仅用于界面提示，不参与校验）</summary>
        public DateTime? LastLoginAt { get; set; }

        /// <summary>
        /// 作業（共用）賬號：個人賬號只驗證身份，查表/寫表用這個賬號；
        /// 为空表示没配置，直接用个人账号连表（多半看不到 MES 表）。
        /// </summary>
        public string BusinessUser { get; set; }

        /// <summary>作業賬號的 DPAPI 加密密码（Base64）</summary>
        public string BusinessPasswordEnc { get; set; }
    }
}
