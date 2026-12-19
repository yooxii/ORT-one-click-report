using System;

namespace ORT一键报告.Models
{
    /// <summary>
    /// SAP和BAP 个人数据库凭据：只用来验证「你是谁」，密码由本人保管。
    /// 密码用 DPAPI（当前 Windows 用户）加密后存在用户目录，只有同一台电脑的同一个 Windows 用户能解；
    /// <see cref="LastChangedAt"/> 用来算「公司要求 90 天变更一次」的到期日。
    /// 查表/写表用的共用账号不存这里，见 <see cref="SapAdminCredential"/>（管理员配置）。
    /// </summary>
    public class SapCredential
    {
        /// <summary>个人数据库账号（用来验证「你是谁」）</summary>
        public string Username { get; set; }

        /// <summary>DPAPI 加密后的密码（Base64）</summary>
        public string PasswordEnc { get; set; }

        /// <summary>上次修改密码的日期（用于 90 天到期计算；未知时为 null）</summary>
        public DateTime? LastChangedAt { get; set; }

        /// <summary>上次成功登录的时间（仅用于界面提示，不参与校验）</summary>
        public DateTime? LastLoginAt { get; set; }

    }

    /// <summary>
    /// 管理员在本机配置的 SAP和BAP 读写共用账号：普通用户只验证自己的身份，
    /// 真正查表/写表统一使用这个共用账号。文件放在 ProgramData、只有管理员能改；
    /// 密码用 DPAPI LocalMachine 加密，本机所有用户都能通过程序使用，但不需要各自知道密码。
    /// </summary>
    public class SapAdminCredential
    {
        /// <summary>读写的共用账号（数据库账号）</summary>
        public string BusinessUser { get; set; }

        /// <summary>共用账号密码，DPAPI LocalMachine 加密后的 Base64</summary>
        public string BusinessPasswordEnc { get; set; }

        /// <summary>上次由管理员保存的时间（界面只读展示）</summary>
        public DateTime? SavedAt { get; set; }

        /// <summary>上次保存时的 Windows 用户名（界面只读展示，帮助定位是谁配置的）</summary>
        public string SavedBy { get; set; }
    }
}
