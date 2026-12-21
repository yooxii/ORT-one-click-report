using FreeSql.DataAnnotations;
using System;

namespace ORT一键报告.Models
{
    /// <summary>
    /// SAP和BAP 读写共用账号在程序数据库里的存储行（表 sap_admin_credential，固定只有 Id=1 一行）。
    /// 只有管理员能修改；密码列保存加密后的密文，不是明文。
    /// </summary>
    [Table(Name = "sap_admin_credential")]
    public class SapAdminCredentialRow
    {
        public const int SingletonId = 1;

        [Column(IsPrimary = true)]
        public int Id { get; set; } = SingletonId;

        [Column(StringLength = 128)]
        public string BusinessUser { get; set; } = string.Empty;

        [Column(StringLength = 2048)]
        public string BusinessPasswordEnc { get; set; } = string.Empty;

        public DateTime? SavedAt { get; set; }

        [Column(StringLength = 128)]
        public string SavedBy { get; set; } = string.Empty;
    }
}
