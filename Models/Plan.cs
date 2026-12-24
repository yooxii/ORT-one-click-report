using CommunityToolkit.Mvvm.ComponentModel;
using FreeSql.DataAnnotations;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 计划表实体（plans 表）：ORT Test Schedule 数据。
    /// 与领退表（requisitions 表）分表存储。
    /// 工作編號唯一（QRT 前缀为非领用计划，RT 前缀为正常领用计划）。
    /// 实现属性通知以便表格内编辑/机种联动自动带出时单元格即时刷新。
    /// </summary>
    [Table(Name = "plans")]
    [Index("uk_job_no", nameof(JobNo), true)]
    public class Plan : ObservableObject
    {
        /// <summary>
        /// 自增主键索引
        /// </summary>
        [Column(IsPrimary = true, IsIdentity = true)]
        public long Id { get; set; }

        private string _modelName;
        /// <summary>
        /// 機種名/Part No
        /// </summary>
        [Column(StringLength = 128, IsNullable = true)]
        public string ModelName { get => _modelName; set => SetProperty(ref _modelName, value); }

        private string _testItem;
        /// <summary>
        /// 測試項目/Test Item
        /// </summary>
        [Column(StringLength = 128, IsNullable = true)]
        public string TestItem { get => _testItem; set => SetProperty(ref _testItem, value); }

        private string _remark;
        /// <summary>
        /// 備 考/Remark
        /// </summary>
        [Column(StringLength = 512, IsNullable = true)]
        public string Remark { get => _remark; set => SetProperty(ref _remark, value); }

        private string _jobNo;
        /// <summary>
        /// 工作編號/Job No（唯一）
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string JobNo { get => _jobNo; set => SetProperty(ref _jobNo, value); }

        private string _product;
        /// <summary>
        /// 產品別/Product
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string Product { get => _product; set => SetProperty(ref _product, value); }

        private string _customer;
        /// <summary>
        /// 客戶別/Customer
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string Customer { get => _customer; set => SetProperty(ref _customer, value); }

        private string _stage;
        /// <summary>
        /// 階 段/Stage
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string Stage { get => _stage; set => SetProperty(ref _stage, value); }

        private string _sampleSize;
        /// <summary>
        /// 樣品數/Sample Size
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string SampleSize { get => _sampleSize; set => SetProperty(ref _sampleSize, value); }

        private string _testPeriod;
        /// <summary>
        /// 試驗時間/Test Period
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string TestPeriod { get => _testPeriod; set => SetProperty(ref _testPeriod, value); }

        private string _owner;
        /// <summary>
        /// 負責人/Owner
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string Owner { get => _owner; set => SetProperty(ref _owner, value); }

        private System.DateTime? _startDate;
        /// <summary>
        /// 開始日期/Start Date（日期类型）
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? StartDate { get => _startDate; set => SetProperty(ref _startDate, value); }

        private System.DateTime? _endDate;
        /// <summary>
        /// 結束日期/End Date（日期类型）
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? EndDate { get => _endDate; set => SetProperty(ref _endDate, value); }

        private string _status;
        /// <summary>
        /// 完成狀況/Status（Close/Ongoing/Pending）
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string Status
        {
            get => _status;
            set
            {
                // 状况列按归类配色、搜索栏按归类统计：值一变就通知归类也跟着变
                if (SetProperty(ref _status, value))
                {
                    OnPropertyChanged(nameof(StatusKind));
                }
            }
        }

        /// <summary>
        /// 状况归类（ongoing/pending/closed，认不出的写法为空）：
        /// 由 <see cref="Status"/> 现算，仅用于界面配色与统计，不参与数据库存储与快照对比
        /// </summary>
        [Column(IsIgnore = true)]
        [Newtonsoft.Json.JsonIgnore]
        public string StatusKind => ORT一键报告.Utils.PlanStatusKind.Of(_status);

        private string _reportStatus;
        /// <summary>
        /// 报告状态（已上传 / 进行中 / 无要求）：按 eLab(SIM621) 查询结果自动写入；
        /// 用户手工设为「无要求」后不再被自动同步覆盖，改回其他值则下次同步重新接管。
        /// null 表示尚未扫描且用户未设置。旧数据里的「已完成」由启动时的迁移改成「已上传」。
        /// </summary>
        [Column(StringLength = 16, IsNullable = true)]
        public string ReportStatus { get => _reportStatus; set => SetProperty(ref _reportStatus, value); }

        private string _reportCheckNote;
        /// <summary>
        /// 报告状态说明：eLab 的匹配方式（工令+条码 / 机种+开始日期）、匹配到的记录/报告名/版本，
        /// 以及未匹配、多条匹配、已登记但报告未上传等原因。
        /// </summary>
        [Column(StringLength = 500, IsNullable = true)]
        public string ReportCheckNote
        {
            get => _reportCheckNote;
            set
            {
                if (SetProperty(ref _reportCheckNote, value))
                {
                    OnPropertyChanged(nameof(ReportStatusTip));
                }
            }
        }

        private System.DateTime? _reportCheckedAt;
        /// <summary>
        /// 报告状态同步时间：最近一次按 eLab 结果更新报告状态的时间
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? ReportCheckedAt
        {
            get => _reportCheckedAt;
            set => SetProperty(ref _reportCheckedAt, value);
        }

        /// <summary>
        /// 「报告状态」单元格的提示文本：固定说明 + 本次判定明细（没有明细就只显示固定说明）。
        /// 由 <see cref="ReportCheckNote"/> 现算，不参与存储与快照对比。
        /// </summary>
        [Column(IsIgnore = true)]
        [Newtonsoft.Json.JsonIgnore]
        public string ReportStatusTip
        {
            get
            {
                string hint = ORT一键报告.Services.LanguageService.Get("Plans_ReportStatusHint");
                if (string.IsNullOrWhiteSpace(_reportCheckNote))
                {
                    return hint;
                }
                return hint + "\n\n" + _reportCheckNote;
            }
        }

        private string _uploadELab;
        /// <summary>
        /// 上傳系統/Upload e-lab
        /// </summary>
        [Column(StringLength = 32, IsNullable = true)]
        public string UploadELab { get => _uploadELab; set => SetProperty(ref _uploadELab, value); }

        private System.DateTime? _unitReturnDate;
        /// <summary>
        /// 單體歸還日期（其他部門申請測試流程：完成報告後歸還單體，
        /// 登记此日期后流程查看里的「單體歸還」步骤判定为完成）
        /// </summary>
        [Column(IsNullable = true)]
        public System.DateTime? UnitReturnDate { get => _unitReturnDate; set => SetProperty(ref _unitReturnDate, value); }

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

        private bool _hasReportLink;
        /// <summary>
        /// 工作编号是否存在对应的报告文件夹（仅用于界面颜色区分，不参与数据库存储与快照对比）
        /// </summary>
        [Column(IsIgnore = true)]
        [Newtonsoft.Json.JsonIgnore]
        public bool HasReportLink { get => _hasReportLink; set => SetProperty(ref _hasReportLink, value); }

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

        private long? _manualRequisitionId;
        /// <summary>
        /// 人工指定的领退记录 Id（优先于自动配对，重新扫描/刷新不会覆盖；为空时自动配对）。
        /// 同一条领退可被多条计划共用，所以存计划这一侧即可。
        /// </summary>
        [Column(IsNullable = true)]
        public long? ManualRequisitionId
        {
            get => _manualRequisitionId;
            set => SetProperty(ref _manualRequisitionId, value);
        }

        private string _manualElabRowId;
        /// <summary>
        /// 人工指定的 eLab 报告记录 ROWID（自动匹配不到唯一报告时由用户选定；为空时自动匹配）。
        /// </summary>
        [Column(StringLength = 64, IsNullable = true)]
        public string ManualElabRowId
        {
            get => _manualElabRowId;
            set => SetProperty(ref _manualElabRowId, value);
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
