using CommunityToolkit.Mvvm.ComponentModel;
using FreeSql.DataAnnotations;
using System;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 领退表实体（requisitions 表）：记录成品領用/回线信息。
    /// 与计划表（plans 表）分表存储，通过领料单据号/WorkOrder/回线RT工令关联。
    /// </summary>
    [Table(Name = "requisitions")]
    [Index("uk_req_requisition_no", nameof(RequisitionNo), true)]
    public class Requisition : ObservableObject
    {
        /// <summary>
        /// 自增主键索引
        /// </summary>
        [Column(IsPrimary = true, IsIdentity = true)]
        public long Id { get; set; }

        private System.DateTime? _requisitionDate;
        /// <summary>
        /// 領用日期（必填，日期类型）
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? RequisitionDate { get => _requisitionDate; set => SetProperty(ref _requisitionDate, value); }

        private string _requisitionNo;
        /// <summary>
        /// 領料單据號（必填，唯一）
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string RequisitionNo { get => _requisitionNo; set => SetProperty(ref _requisitionNo, value); }

        private string _modelName;
        /// <summary>
        /// 機種名稱（必填）
        /// </summary>
        [Column(StringLength = 128, IsNullable = true)]
        public string ModelName { get => _modelName; set => SetProperty(ref _modelName, value); }

        private string _outQty;
        /// <summary>
        /// 領出數量（必填）
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string OutQty { get => _outQty; set => SetProperty(ref _outQty, value); }

        private string _disposition;
        /// <summary>
        /// 單體去向（入库 / 报废，二选一）：领退表新增/编辑时必选；
        /// 报废→走报废分支、入库→走回线入库分支（流程查看据此标出计划走的分支）
        /// </summary>
        [Column(StringLength = 16, IsNullable = true)]
        public string Disposition { get => _disposition; set => SetProperty(ref _disposition, value); }

        private string _sn;
        /// <summary>
        /// S/N（必填，字符串或附件形式）
        /// </summary>
        [Column(StringLength = 2048, IsNullable = true)]
        public string SN { get => _sn; set => SetProperty(ref _sn, value); }

        private string _snFilePath;
        /// <summary>
        /// SN附件文件路径（S/N 为附件形式时）
        /// </summary>
        [Column(StringLength = 512, IsNullable = true)]
        public string SnFilePath { get => _snFilePath; set => SetProperty(ref _snFilePath, value); }

        private string _rev;
        /// <summary>
        /// REV.（必填）
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string Rev { get => _rev; set => SetProperty(ref _rev, value); }

        private string _workOrder;
        /// <summary>
        /// Work Order（必填）
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string WorkOrder { get => _workOrder; set => SetProperty(ref _workOrder, value); }

        private string _dc;
        /// <summary>
        /// D/C（自动补全：WorkOrder 倒数第三位起的两位表示第多少周）
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string DC { get => _dc; set => SetProperty(ref _dc, value); }

        private string _lineNo;
        /// <summary>
        /// 線別（自动补全：WorkOrder 倒数第六位起的三位字符串）
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string LineNo { get => _lineNo; set => SetProperty(ref _lineNo, value); }

        private string _returnRtOrder;
        /// <summary>
        /// 回线RT工令（可选自动生成：RTAH{当前年月}{编号}）
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string ReturnRtOrder { get => _returnRtOrder; set => SetProperty(ref _returnRtOrder, value); }

        private string _returnQty;
        /// <summary>
        /// 回線數量
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string ReturnQty { get => _returnQty; set => SetProperty(ref _returnQty, value); }

        private System.DateTime? _returnDate;
        /// <summary>
        /// 回線日期
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? ReturnDate { get => _returnDate; set => SetProperty(ref _returnDate, value); }

        private string _stockInNo;
        /// <summary>
        /// 入庫退料單据號
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string StockInNo { get => _stockInNo; set => SetProperty(ref _stockInNo, value); }

        private string _stockInQty;
        /// <summary>
        /// 入庫數量
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string StockInQty { get => _stockInQty; set => SetProperty(ref _stockInQty, value); }

        private System.DateTime? _stockInDate;
        /// <summary>
        /// 入庫日期
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? StockInDate { get => _stockInDate; set => SetProperty(ref _stockInDate, value); }

        private string _scrapNo;
        /// <summary>
        /// 報廢單据號（可空）
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string ScrapNo { get => _scrapNo; set => SetProperty(ref _scrapNo, value); }

        private string _scrapQty;
        /// <summary>
        /// 報廢數量
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string ScrapQty { get => _scrapQty; set => SetProperty(ref _scrapQty, value); }

        private System.DateTime? _scrapDate;
        /// <summary>
        /// 報廢日期
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? ScrapDate { get => _scrapDate; set => SetProperty(ref _scrapDate, value); }

        private string _scrapSnText;
        /// <summary>
        /// 報廢序列號清單（文本模式；与 ScrapSnFilePath 二选一）
        /// </summary>
        [Column(DbType = "text", IsNullable = true)]
        public string ScrapSnText { get => _scrapSnText; set => SetProperty(ref _scrapSnText, value); }

        private string _scrapSnFilePath;
        /// <summary>
        /// 報廢序列號文件（文件模式，存 OleDir 相对文件名；与 ScrapSnText 二选一）
        /// </summary>
        [Column(StringLength = 512, IsNullable = true)]
        public string ScrapSnFilePath { get => _scrapSnFilePath; set => SetProperty(ref _scrapSnFilePath, value); }

        private string _remark;
        /// <summary>
        /// 备注
        /// </summary>
        [Column(StringLength = 512, IsNullable = true)]
        public string Remark { get => _remark; set => SetProperty(ref _remark, value); }

        /* ------------------ 审计字段 ------------------ */

        private string _createdBy;
        [Column(StringLength = 64, IsNullable = true)]
        public string CreatedBy { get => _createdBy; set => SetProperty(ref _createdBy, value); }

        private System.DateTime? _createdAt;
        [Column(IsNullable = true)]
        public System.DateTime? CreatedAt { get => _createdAt; set => SetProperty(ref _createdAt, value); }

        private string _updatedBy;
        [Column(StringLength = 64, IsNullable = true)]
        public string UpdatedBy { get => _updatedBy; set => SetProperty(ref _updatedBy, value); }

        private System.DateTime? _updatedAt;
        [Column(IsNullable = true)]
        public System.DateTime? UpdatedAt { get => _updatedAt; set => SetProperty(ref _updatedAt, value); }

        /* ------------------ SAP和BAP 测试记录（SIM621） ------------------ */

        private string _ortNo;
        /// <summary>
        /// 登记成功后记下的 SAP和BAP ORT_NO（就是 SIM621 的 PALLET_NO / 栈板号）；
        /// 报告上传时按它定位那条记录。
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string OrtNo { get => _ortNo; set => SetProperty(ref _ortNo, value); }

        private System.DateTime? _ortRegisteredAt;
        /// <summary>SAP和BAP 测试记录的登记时间（为空表示还没登记过）</summary>
        [Column(IsNullable = true)]
        public System.DateTime? OrtRegisteredAt
        {
            get => _ortRegisteredAt;
            set => SetProperty(ref _ortRegisteredAt, value);
        }

        private bool _registerOrtOnSave;
        /// <summary>
        /// 「同时登记 SAP和BAP 测试记录（ORT）」的勾选状态：只在内存里传，不落库
        /// （真正登记发生在提交保存之后，见 OrtRegistrationService）
        /// </summary>
        [Column(IsIgnore = true)]
        [Newtonsoft.Json.JsonIgnore]
        public bool RegisterOrtOnSave
        {
            get => _registerOrtOnSave;
            set => SetProperty(ref _registerOrtOnSave, value);
        }
    }
}
