using System.Collections.Generic;

namespace ORT一键报告.Models
{
    /// <summary>OQC 查詢結果一格欄位：原程式欄位名 + 畫面表頭 + 預設寬度。</summary>
    public sealed class OqcDisplayColumn
    {
        public OqcDisplayColumn(string field, string header, double width = 90)
        {
            Field = field;
            Header = header;
            Width = width;
        }

        public string Field { get; }
        public string Header { get; }
        public double Width { get; }
    }

    /// <summary>
    /// C_SII51 TFRMMASTER 三個 DBGrid 的欄位、表頭與順序（從 DFM 還原）：
    /// 主檔＝SIM92+SIM96+SIM94 的托盤摘要；第二層＝SIM94 條碼／單體明細；
    /// 第三層＝SIM98+SIM96+SIM560 的檢驗明細（外觀/內觀/尺寸/H/P/系統/功能/不良代碼等）。
    /// </summary>
    public static class OqcQueryColumns
    {
        public static readonly IReadOnlyList<OqcDisplayColumn> Master = new[]
        {
            new OqcDisplayColumn("PALLET_NO", "棧板號", 95),
            new OqcDisplayColumn("DELIVER_DATE", "送驗日期", 82),
            new OqcDisplayColumn("LINE_NAME", "線別", 50),
            new OqcDisplayColumn("WARE_CODE", "倉別", 50),
            new OqcDisplayColumn("PART_NO", "機種", 110),
            new OqcDisplayColumn("PART_VER", "機種版本", 72),
            new OqcDisplayColumn("STATUS", "送驗狀態", 72),
            new OqcDisplayColumn("DELIVER_QTY", "送驗數量", 72),
            new OqcDisplayColumn("SAMPLE_QTY", "抽驗數量", 72),
            new OqcDisplayColumn("RESULT", "檢驗結果", 72),
            new OqcDisplayColumn("INSPECTOR", "檢驗員", 72),
            new OqcDisplayColumn("INSPECT_DATE", "檢驗日期", 82),
            new OqcDisplayColumn("TRANS_YN", "是否入庫", 72),
            new OqcDisplayColumn("REMARK", "備注", 220),
        };

        public static readonly IReadOnlyList<OqcDisplayColumn> Units = new[]
        {
            new OqcDisplayColumn("PALLET_NO", "棧板號", 95),
            new OqcDisplayColumn("PART_NO", "機種", 112),
            new OqcDisplayColumn("MO_NO", "工令", 120),
            new OqcDisplayColumn("SEQ_NO", "單體序號", 64),
            new OqcDisplayColumn("BAR_CODE", "條碼1", 165),
            new OqcDisplayColumn("IS_INDEX", "識別碼", 55),
            new OqcDisplayColumn("BAR_CODE1", "條碼2", 165),
            new OqcDisplayColumn("BAR_CODE2", "條碼3", 165),
            new OqcDisplayColumn("BAR_CODE3", "條碼4", 165),
            new OqcDisplayColumn("BAR_CODE4", "條碼5", 165),
            new OqcDisplayColumn("BAR_CODE5", "條碼6", 165),
            new OqcDisplayColumn("RW_YN", "是否重工", 72),
            new OqcDisplayColumn("STATUS", "送驗時機", 80),
            new OqcDisplayColumn("RC_NO", "技修代碼", 80),
            new OqcDisplayColumn("BOX_NO", "BOX_NO", 80),
            new OqcDisplayColumn("RW_REMARK", "重工備注", 140),
        };

        public static readonly IReadOnlyList<OqcDisplayColumn> Defects = new[]
        {
            new OqcDisplayColumn("PALLET_NO", "棧板號", 95),
            new OqcDisplayColumn("SEQ_NO", "項次", 50),
            new OqcDisplayColumn("BAR_CODE", "條碼", 145),
            new OqcDisplayColumn("V_RESULT", "外觀", 52),
            new OqcDisplayColumn("IN_RESULT", "內觀", 52),
            new OqcDisplayColumn("SIZE_RESULT", "尺寸", 52),
            new OqcDisplayColumn("REMARK", "備註", 200),
            new OqcDisplayColumn("S_RESULT", "H/P", 48),
            new OqcDisplayColumn("SYS_RESULT", "系統", 52),
            new OqcDisplayColumn("F_RESULT", "功能", 52),
            new OqcDisplayColumn("RC_NO", "RC_NO", 70),
            new OqcDisplayColumn("STATUS", "狀態", 60),
            new OqcDisplayColumn("V_DEF_CODE", "不良代碼", 75),
            new OqcDisplayColumn("V_DESCRIPTION", "不良簡述", 170),
            new OqcDisplayColumn("V_ATTACH_FILE", "不良圖片", 300),
            new OqcDisplayColumn("V_BLD_FCAR", "V_BLD_FCAR", 90),
            new OqcDisplayColumn("V_FCAR_NO", "V_FCAR_NO", 90),
            new OqcDisplayColumn("S_BLD_FCAR", "S_BLD_FCAR", 90),
            new OqcDisplayColumn("S_FCAR_NO", "S_FCAR_NO", 90),
            new OqcDisplayColumn("F_BLD_FCAR", "F_BLD_FCAR", 90),
            new OqcDisplayColumn("F_FCAR_NO", "F_FCAR_NO", 90),
            new OqcDisplayColumn("PROD_TYPE", "PROD_TYPE", 90),
            new OqcDisplayColumn("SAMPLE_INTERVAL", "SAMPLE_INTERVAL", 105),
            new OqcDisplayColumn("BOX_NO", "箱號", 70),
            new OqcDisplayColumn("BAR_CODE2", "其他條碼1", 150),
        };
    }
}
