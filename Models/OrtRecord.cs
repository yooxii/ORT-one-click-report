using System;
using System.Collections.Generic;
using System.Linq;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 「登记 SAP和BAP 测试记录」要用的一行 SIM621 数据（字段与原程式 C_SIM529 新增画面的列一一对应）。
    /// 由 <see cref="OrtRecordRules"/> 从领用/计划字段拼出来，再交给桥接写库。
    /// </summary>
    public sealed class OrtRecordRequest
    {
        /// <summary>机种（SIM621.PART_NO）</summary>
        public string PartNo { get; set; } = string.Empty;

        /// <summary>工令（SIM621.MO_NO）</summary>
        public string MoNo { get; set; } = string.Empty;

        /// <summary>序号（SIM621.SEQ_NO，取自 SIM620；取不到就留空、插入时不带这一列）</summary>
        public string SeqNo { get; set; } = string.Empty;

        /// <summary>内控条码（SIM621.INTERNAL_SR）</summary>
        public string InternalSr { get; set; } = string.Empty;

        /// <summary>外控条码（SIM621.BAR_CODE，一般就是领用记录的 S/N）</summary>
        public string BarCode { get; set; } = string.Empty;

        /// <summary>厂别（SIM621.FAC_CODE）</summary>
        public string FacCode { get; set; } = string.Empty;

        /// <summary>栈板号 / ORT_NO（SIM621.PALLET_NO）</summary>
        public string PalletNo { get; set; } = string.Empty;

        /// <summary>事业部（SIM621.DIVISION_CODE，原程式是 H/P/E）</summary>
        public string DivisionCode { get; set; } = string.Empty;

        /// <summary>版本（SIM621.PART_VER）</summary>
        public string PartVer { get; set; } = string.Empty;

        /// <summary>更新人员（SIM621.UPD_USER）</summary>
        public string UpdUser { get; set; } = string.Empty;

        /// <summary>产品阶段（SIM621.PRODUCT，原程式是 EVT/DVT/MVT/MP）</summary>
        public string Product { get; set; } = string.Empty;

        /// <summary>测试类别（SIM621.TEST_TYPE，原程式是 Reliability / 電磁兼容性 …）</summary>
        public string TestType { get; set; } = string.Empty;

        /// <summary>测试项目（SIM621.TEST_PROJECT，可自由输入）</summary>
        public string TestProject { get; set; } = string.Empty;

        /// <summary>处置结果（SIM621.DISPOSE，原程式是 回線 / 報廢，注意是繁体）</summary>
        public string Dispose { get; set; } = string.Empty;

        /// <summary>数量（SIM621.QTY）</summary>
        public string Qty { get; set; } = string.Empty;

        /// <summary>单据状态（SIM621.STATUS，原程式新增时带的默认值，现场确认前留空）</summary>
        public string Status { get; set; } = string.Empty;

        /// <summary>开始日期（SIM621.START_DATE，yyyyMMdd）</summary>
        public string StartDate { get; set; } = string.Empty;

        /// <summary>周期 / 周别（SIM621.DATE_CODE）</summary>
        public string DateCode { get; set; } = string.Empty;

        /// <summary>测试人员工号（SIM621.TEST_USER）</summary>
        public string TestUser { get; set; } = string.Empty;

        /// <summary>品名规格（SIM621.PART_NAME）</summary>
        public string PartName { get; set; } = string.Empty;

        /// <summary>客户别（SIM621.CUST_NAME）</summary>
        public string CustName { get; set; } = string.Empty;

        /// <summary>产品别（SIM621.PROD_TYPE）</summary>
        public string ProdType { get; set; } = string.Empty;
    }

    /// <summary>
    /// 条码/机种带出来的信息（桥接 op=ortlookup 的返回），用来补全 <see cref="OrtRecordRequest"/>。
    /// </summary>
    public sealed class OrtLookupResult
    {
        public string PalletNo { get; set; } = string.Empty;

        public string InternalSr { get; set; } = string.Empty;

        public string MoNo { get; set; } = string.Empty;

        public string PartNo { get; set; } = string.Empty;

        public string PartVer { get; set; } = string.Empty;

        public string PartName { get; set; } = string.Empty;

        public string CustName { get; set; } = string.Empty;

        public string ProdType { get; set; } = string.Empty;

        public string EmpName { get; set; } = string.Empty;

        public string Week { get; set; } = string.Empty;

        public int SeqNo { get; set; }

        /// <summary>工令是否在 ORT 排程内（IVM540_ORT 里 SIM94_YN='Y'）</summary>
        public bool OrtPlanned { get; set; }

        /// <summary>带不出来时的说明（哪张表不可访问等），界面上原样显示</summary>
        public List<string> Warnings { get; } = new List<string>();

        /// <summary>同一外控条码在 SIM94 查到的全部候选行（正常生产行 + 重工行等）。</summary>
        public List<OrtLookupCandidate> Candidates { get; } = new List<OrtLookupCandidate>();

        /// <summary>调用方指定了领退工令时，SIM94 里是否有工令命中的行。</summary>
        public bool ExpectedMoMatched { get; set; } = true;

        /// <summary>命中的同类 SIM94 行不唯一（不应当作确定结果写入）。</summary>
        public bool CandidateAmbiguous { get; set; }
    }

    /// <summary>
    /// SIM621 的一条记录（报告上传窗口用的查询结果）。
    /// </summary>
    public sealed class OrtReportRecord
    {
        /// <summary>Oracle ROWID 文本（更新用）</summary>
        public string RowId { get; set; } = string.Empty;

        public string SeqNo { get; set; } = string.Empty;
        public string PalletNo { get; set; } = string.Empty;
        public string FacCode { get; set; } = string.Empty;
        public string DivisionCode { get; set; } = string.Empty;
        public string PartNo { get; set; } = string.Empty;
        public string MoNo { get; set; } = string.Empty;
        public string BarCode { get; set; } = string.Empty;
        public string InternalSr { get; set; } = string.Empty;
        public string PartVer { get; set; } = string.Empty;
        public string Product { get; set; } = string.Empty;
        public string TestType { get; set; } = string.Empty;
        public string TestProject { get; set; } = string.Empty;
        public string TestUser { get; set; } = string.Empty;
        public string Qty { get; set; } = string.Empty;
        public string StartDate { get; set; } = string.Empty;
        public string DateCode { get; set; } = string.Empty;
        public string Dispose { get; set; } = string.Empty;
        public string Result { get; set; } = string.Empty;
        public string FileName { get; set; } = string.Empty;
        public string FileVer { get; set; } = string.Empty;
        public string FilePath { get; set; } = string.Empty;
        public string UploadUser { get; set; } = string.Empty;
        public string EndDate { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty;
        public string UpdUser { get; set; } = string.Empty;
        public string UpdDate { get; set; } = string.Empty;
        public string UpdTime { get; set; } = string.Empty;
        public string PartName { get; set; } = string.Empty;
        public string CustName { get; set; } = string.Empty;
        public string ProdType { get; set; } = string.Empty;

        /// <summary>是否已经上传过报告（有 FILE_PATH 就算）</summary>
        public bool HasReport => !string.IsNullOrWhiteSpace(FilePath);

        /// <summary>上传状态（只用于列表显示）</summary>
        public string UploadState => HasReport ? "已上传" : "未上传";

        /// <summary>开始日期的月份（yyyyMM），用于「按开始时间判断报告归属哪个月」</summary>
        public string Month => OrtRecordRules.MonthOf(StartDate);
    }

    /// <summary>
    /// 登记 SAP和BAP 测试记录 / 报告上传的取值规则：纯函数，方便单测。
    /// 取值域全部来自 C_SIM529 的 DFM（写死在下拉里的原文），注意落库是繁体原文。
    /// </summary>
    public static class OrtRecordRules
    {
        /// <summary>处置结果：回线（原程式下拉里的繁体原文）</summary>
        public const string DisposeReturn = "回線";

        /// <summary>处置结果：报废</summary>
        public const string DisposeScrap = "報廢";

        /// <summary>产品阶段取值（原程式 SEDPRODUCT 下拉）</summary>
        public static readonly string[] Products = ["EVT", "DVT", "MVT", "MP"];

        /// <summary>测试类别取值（原程式 SEDTEST_TYPE 下拉）</summary>
        public static readonly string[] TestTypes =
        [
            "Reliability", "電磁兼容性", "氣候環境", "機械環境", "聲學性能", "電氣特性", "化學分析", "失效分析"
        ];

        /// <summary>处置结果取值（原程式 DEDDISPOSE 下拉，编辑态还有 NA）</summary>
        public static readonly string[] Disposes = [DisposeReturn, DisposeScrap, "NA"];

        /// <summary>
        /// 领用记录的「单体去向」→ SIM621.DISPOSE。
        /// 入库（测试后回线入库）算 回線，报废算 報廢；认不出返回 回線（和老程式默认一致）。
        /// </summary>
        public static string DisposeOf(string disposition)
        {
            string text = (disposition ?? string.Empty).Trim();
            if (text.Length == 0)
            {
                return DisposeReturn;
            }
            if (text.Contains("报废") || text.Contains("報廢"))
            {
                return DisposeScrap;
            }
            return DisposeReturn;
        }

        /// <summary>
        /// 计划表的产品阶段 → SIM621.PRODUCT（EVT/DVT/MVT/MP）。
        /// 认不出（空、自造写法）按 MP；大小写与空白不影响。
        /// </summary>
        public static string ProductOf(string stage)
        {
            string text = (stage ?? string.Empty).Trim().ToUpperInvariant();
            if (text.Length == 0)
            {
                return "MP";
            }
            foreach (string product in Products)
            {
                if (text == product)
                {
                    return product;
                }
            }
            // 兼容「试产/NPI/PVT 之类」的写法：都按 MP 报（现场以 MP 为主），EVT/DVT/MVT 必须写全才算
            if (text.Contains("EVT"))
            {
                return "EVT";
            }
            if (text.Contains("DVT"))
            {
                return "DVT";
            }
            if (text.Contains("MVT"))
            {
                return "MVT";
            }
            return "MP";
        }

        /// <summary>
        /// 报告版本递增：空 → A01；A01 → A02；A09 → A10；A99 → B01。
        /// 认不出格式就原样返回（让用户自己填），不瞎猜。
        /// </summary>
        public static string NextFileVersion(string current)
        {
            string text = (current ?? string.Empty).Trim().ToUpperInvariant();
            if (text.Length == 0)
            {
                return "A01";
            }
            // 形式：字母 + 两位数字（A01、b07）
            if (text.Length == 3 && char.IsLetter(text[0]) && char.IsDigit(text[1]) && char.IsDigit(text[2]))
            {
                int number = (text[1] - '0') * 10 + (text[2] - '0') + 1;
                char letter = text[0];
                if (number > 99)
                {
                    number = 1;
                    letter = (char)(letter + 1);
                }
                return letter + number.ToString("00");
            }
            // 形式：字母 + 一位数字（A0、A1）→ 补成两位再递增
            if (text.Length == 2 && char.IsLetter(text[0]) && char.IsDigit(text[1]))
            {
                return NextFileVersion(text[0] + "0" + text[1]);
            }
            return text;
        }

        /// <summary>yyyyMMdd → yyyyMM（取不到返回空串）</summary>
        public static string MonthOf(string yyyyMMdd)
        {
            string text = NormalizeDateText(yyyyMMdd);
            return text.Length >= 6 ? text.Substring(0, 6) : string.Empty;
        }

        /// <summary>
        /// 日期 → 周期（C_SIM529 的 DATE_CODE，形如 2647 = 2026 年第 47 周）。
        /// 按 ISO 周算：取该周星期四所在的年份与周次，跨年那一周不会算错。
        /// </summary>
        public static string WeekCodeOf(DateTime date)
        {
            DateTime day = date.Date;
            int isoDay = day.DayOfWeek == DayOfWeek.Sunday ? 7 : (int)day.DayOfWeek;
            DateTime thursday = day.AddDays(4 - isoDay);
            int week = (thursday.DayOfYear - 1) / 7 + 1;
            return (thursday.Year % 100).ToString("00") + week.ToString("00");
        }

        /// <summary>
        /// 日期文本归一成 yyyyMMdd：认 2026/3/1、2026-3-1、20260301、DateTime；认不出返回空串。
        /// </summary>
        public static string NormalizeDateText(string text)
        {
            return NormalizeDate(text) is DateTime date ? date.ToString("yyyyMMdd") : string.Empty;
        }

        /// <summary>日期文本 → DateTime（认不出返回 null）</summary>
        public static DateTime? NormalizeDate(string text)
        {
            string value = (text ?? string.Empty).Trim();
            if (value.Length == 0)
            {
                return null;
            }
            if (value.Length == 8 && value.All(char.IsDigit))
            {
                return DateTime.TryParseExact(value, "yyyyMMdd", null,
                    System.Globalization.DateTimeStyles.None, out DateTime exact) ? exact : (DateTime?)null;
            }
            string[] formats = { "yyyy/M/d", "yyyy-M-d", "yyyy.M.d", "yyyy/MM/dd", "yyyy-MM-dd" };
            return DateTime.TryParseExact(value, formats, null,
                System.Globalization.DateTimeStyles.None, out DateTime parsed) ? parsed : (DateTime?)null;
        }

        /// <summary>查重键：同一个栈板 + 同一个工令 就算同一笔（老程式一条 SIM621 对应一个栈板）</summary>
        public static string DuplicateKey(string palletNo, string moNo)
        {
            return ((palletNo ?? string.Empty).Trim() + "|" + (moNo ?? string.Empty).Trim()).ToUpperInvariant();
        }

        /// <summary>
        /// 登记的必填检查：返回缺什么（空表示齐全）。工令与机种、外控条码、开始日期缺一不可；
        /// 测试项目为空也拦住——原程式允许手填，但空着上传时根本对不上报告。
        /// </summary>
        public static string ValidateForRegister(OrtRecordRequest request, bool requireTestProject = true)
        {
            if (request == null)
            {
                return "没有要登记的内容";
            }
            if (string.IsNullOrWhiteSpace(request.BarCode))
            {
                return "缺少外控条码（外控条码来自领用记录的 S/N）";
            }
            if (string.IsNullOrWhiteSpace(request.PartNo))
            {
                return "缺少机种（PART_NO）";
            }
            if (string.IsNullOrWhiteSpace(request.MoNo))
            {
                return "缺少工令（MO_NO）";
            }
            if (string.IsNullOrWhiteSpace(request.StartDate))
            {
                return "缺少开始日期（yyyyMMdd）";
            }
            if (requireTestProject && string.IsNullOrWhiteSpace(request.TestProject))
            {
                return "缺少测试项目，请先在计划表里填好测试项目再登记";
            }
            return string.Empty;
        }
    }
}
