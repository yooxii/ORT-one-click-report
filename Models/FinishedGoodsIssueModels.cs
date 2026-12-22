using System;
using System.Linq;

namespace ORT一键报告.Models
{
    /// <summary>
    /// 成品領退料查詢（原 C_IVR621_BL，資料表 APITECH.IVM530_MP；不是材料領退的 C_IVM530_BL / IVM530）。
    /// 欄位對齊老程式主畫面的條件：申請日期、申請人、倉管員、申請單號、部門區間、料號、
    /// 除帳單號、列印批號、列印日期、單據（領料單/退料單/全部）、單據結案狀態（已結案/未結案/全部）、保管人。
    /// </summary>
    public sealed class FinishedGoodsIssueFilter
    {
        /// <summary>申請日期起（yyyyMMdd；空 = 不限）</summary>
        public string DateFrom { get; set; } = "";

        /// <summary>申請日期迄（yyyyMMdd；空 = 不限）</summary>
        public string DateTo { get; set; } = "";

        /// <summary>申請人工號（UPD_USER，支援部分比對）</summary>
        public string Applicant { get; set; } = "";

        /// <summary>倉管員（IVER_ID，支援部分比對）</summary>
        public string Keeper { get; set; } = "";

        public string VchnoFrom { get; set; } = "0";

        public string VchnoTo { get; set; } = "Z";

        public string DeptFrom { get; set; } = "0";

        public string DeptTo { get; set; } = "Z";

        public string PartFrom { get; set; } = "0";

        public string PartTo { get; set; } = "Z";

        /// <summary>除帳單號（ACT_VCHNO，支援部分比對）</summary>
        public string ActVchno { get; set; } = "";

        /// <summary>列印批號（POST_BATCH_NO，支援部分比對）</summary>
        public string PostBatchNo { get; set; } = "";

        /// <summary>列印日期起（00000000 = 不限）</summary>
        public string PrintDateFrom { get; set; } = "00000000";

        /// <summary>列印日期迄（99999999 = 不限）</summary>
        public string PrintDateTo { get; set; } = "99999999";

        /// <summary>單據：I = 領料單、T = 退料單、空 = 全部（預設同老程式：領料單）</summary>
        public string DocType { get; set; } = "I";

        /// <summary>結案狀態：C = 已結案、N = 未結案、空 = 全部（預設同老程式：全部）</summary>
        public string CloseState { get; set; } = "";

        /// <summary>保管人（CUSTODIAN_UID，支援部分比對）</summary>
        public string Custodian { get; set; } = "";

        public int Limit { get; set; } = 5000;

        /// <summary>老程式只有「倉庫已扣賬」（VCH_STATUS = 10）的單據可雙擊打開條碼明細</summary>
        public static bool IsPosted(string status)
        {
            return string.Equals((status ?? "").Trim(), "倉庫已扣賬", StringComparison.Ordinal);
        }

        /// <summary>單據選項 → VCHNO_CODE LIKE 參數（I / T 分別是領料單、退料單）</summary>
        public static string DocCodePattern(string docType)
        {
            string t = (docType ?? "").Trim().ToUpperInvariant();
            return t == "I" ? "I%" : t == "T" ? "T%" : "%";
        }

        /// <summary>結案狀態選項 → CLOSE_CODE LIKE 參數（C 已結案、N 未結案、空 全部）</summary>
        public static string CloseCodePattern(string closeState)
        {
            string s = (closeState ?? "").Trim().ToUpperInvariant();
            return s == "C" ? "C%" : s == "N" ? "N%" : "%";
        }

        /// <summary>LIKE 參數：留空 = %（全部）；有輸入就前後加 %，已含 % 原樣</summary>
        public static string ContainsPattern(string text)
        {
            string s = (text ?? "").Trim();
            if (s.Length == 0 || s.Trim('%').Length == 0)
            {
                return "%";
            }
            return s.IndexOf('%') >= 0 ? s : "%" + s + "%";
        }

        /// <summary>日期遮罩（yyyy/MM/dd、yyyyMMdd）→ 8 位數字；空或非法時用 fallback（00000000 / 99999999 = 不限）</summary>
        public static string NormalizeDateMask(string text, string fallback)
        {
            string digits = new string((text ?? "").Where(char.IsDigit).ToArray());
            return digits.Length == 8 ? digits : fallback;
        }

        /// <summary>申請日期 picker 的值 → yyyyMMdd；空 = 00000000（老程式遮罩下限）</summary>
        public static string NormalizeDateFrom(DateTime? date) => date?.ToString("yyyyMMdd") ?? "00000000";

        /// <summary>申請日期 picker 的值 → yyyyMMdd；空 = 99999999（老程式遮罩上限）</summary>
        public static string NormalizeDateTo(DateTime? date) => date?.ToString("yyyyMMdd") ?? "99999999";
    }
}
