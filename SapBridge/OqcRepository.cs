using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OracleClient;

namespace SapBridge
{
    /// <summary>
    /// OQC 测试记录查询（还原自 C_SII51.EXE 内嵌 SQL）。
    /// 主查询＝托盘级汇总（SIM92 主档 + SIM96 检验结果 + SIM94 明细，按 :PART_NO / 日期 / :PALLET_NO /
    /// :MO_NO / :BAR_CODE / :RESULT / :STATUS 过滤）；明细＝SIM94 的条码级数据。
    /// 只读，不改任何数据。
    /// </summary>
    internal sealed class OqcRepository
    {
        private readonly Sim44Repository _owner;

        internal OqcRepository(Sim44Repository owner)
        {
            _owner = owner;
        }

        /// <summary>
        /// 主查询：与原程式 TFRMMASTER 的第一条 SQL 一致。
        /// 日期是 yyyyMMdd 字符串，起止都为空时用 '00000000'~'99999999' 表示不限。
        /// </summary>
        internal List<Dictionary<string, object>> Query(string partNo, string sDate, string eDate,
            string palletNo, string moNo, string barCode, string result, string status, int limit)
        {
            // 原程式用 SIM92 A, SIM96 B, SIM94 C 三表外连接 + DISTINCT；SIM94 一托盤多條碼會把結果放大再排序，
            // 在 BSFC 上查 30 天真實資料會超過 60 秒。改成 SIM92×SIM96 為主，MO_NO/S/R 用 EXISTS 過濾 SIM94，
            // INSPECT_DATE 不再包 NVL（讓日期條件可用索引）；語意與原程式一致。
            bool filterUnits = !string.IsNullOrWhiteSpace(moNo) || !string.IsNullOrWhiteSpace(barCode);
            string unitExists = filterUnits
                ? @" AND EXISTS (SELECT 1 FROM APITECH.SIM94 C
                                  WHERE C.PALLET_NO = A.PALLET_NO
                                    AND NVL(C.MO_NO,' ') LIKE :mo_no
                                    AND NVL(C.BAR_CODE,' ') LIKE :bar_code)"
                : "";
            string sql = @"SELECT * FROM (
                SELECT A.PALLET_NO,A.DELIVER_DATE,A.LINE_NAME,A.WARE_CODE,
                       A.PART_NO,A.PART_VER,A.STATUS,A.DELIVER_QTY,B.SAMPLE_QTY,B.RESULT,B.INSPECTOR,B.INSPECT_DATE,
                       A.TRANS_YN,A.REMARK
                  FROM APITECH.SIM92 A, APITECH.SIM96 B
                 WHERE A.PALLET_NO = B.PALLET_NO
                   AND A.PART_NO LIKE :PART_NO
                   AND B.INSPECT_DATE BETWEEN :s_date AND :e_date
                   AND A.PALLET_NO LIKE :PALLET_NO
                   " + unitExists + @"
                   AND NVL(B.RESULT,' ') LIKE :result
                   AND A.STATUS LIKE :STATUS
                 ORDER BY A.PALLET_NO) WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                cmd.Parameters.Add("PART_NO", OracleType.VarChar).Value = Like(partNo);
                cmd.Parameters.Add("s_date", OracleType.VarChar).Value = string.IsNullOrEmpty(sDate) ? "00000000" : sDate;
                cmd.Parameters.Add("e_date", OracleType.VarChar).Value = string.IsNullOrEmpty(eDate) ? "99999999" : eDate;
                cmd.Parameters.Add("PALLET_NO", OracleType.VarChar).Value = Like(palletNo);
                if (filterUnits)
                {
                    cmd.Parameters.Add("mo_no", OracleType.VarChar).Value = Like(moNo);
                    cmd.Parameters.Add("bar_code", OracleType.VarChar).Value = Like(barCode);
                }
                cmd.Parameters.Add("result", OracleType.VarChar).Value = Like(result);
                cmd.Parameters.Add("STATUS", OracleType.VarChar).Value = Like(status);
                cmd.Parameters.Add("lim", OracleType.Int32).Value = Clamp(limit);
                return Read(cmd);
            }
        }

        /// <summary>某个托盘下的条码明细（SIM94）</summary>
        internal List<Dictionary<string, object>> Detail(string partNo, string palletNo, string moNo, string barCode,
            int limit)
        {
            const string sql = @"SELECT * FROM (
                SELECT PART_NO,PALLET_NO,MO_NO,SEQ_NO,BAR_CODE,IS_INDEX,BAR_CODE1,BAR_CODE2,BAR_CODE3,BAR_CODE4,
                       BAR_CODE5,STATUS,RC_NO,RW_YN,BOX_NO,RW_REMARK
                  FROM APITECH.SIM94
                 WHERE PART_NO = :PART_NO
                   AND PALLET_NO = :PALLET_NO
                   AND NVL(MO_NO,' ') LIKE :MO_NO
                   AND NVL(BAR_CODE,' ') LIKE :BAR_CODE
                 ORDER BY pallet_no,seq_no) WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                cmd.Parameters.Add("PART_NO", OracleType.VarChar).Value = (partNo ?? "").Trim();
                cmd.Parameters.Add("PALLET_NO", OracleType.VarChar).Value = (palletNo ?? "").Trim();
                cmd.Parameters.Add("MO_NO", OracleType.VarChar).Value = Like(moNo);
                cmd.Parameters.Add("BAR_CODE", OracleType.VarChar).Value = Like(barCode);
                cmd.Parameters.Add("lim", OracleType.Int32).Value = Clamp(limit);
                return Read(cmd);
            }
        }

        /// <summary>
        /// 某个托盘下的检验明细（SIM98 + SIM96 + SIM560）：还原自 C_SII51 TFRMMASTER 的 DETAILSQL2，
        /// 显示外观/内观/尺寸/系统/功能判定以及不良代码、简述、图片等。只读。
        /// </summary>
        internal List<Dictionary<string, object>> Defects(string partNo, string sDate, string eDate, string palletNo,
            string barCode, string result, int limit)
        {
            const string sql = @"SELECT * FROM (
                SELECT A.*, C.PROD_TYPE, C.SAMPLE_INTERVAL
                  FROM APITECH.SIM98 A, APITECH.SIM96 B, apitech.sim560 C
                 WHERE A.PALLET_NO = B.PALLET_NO
                   AND B.PART_NO = :PART_NO
                   AND NVL(B.INSPECT_DATE,'00000000') BETWEEN :S_DATE AND :E_DATE
                   AND B.PALLET_NO = :PALLET_NO
                   AND NVL(A.BAR_CODE,' ') LIKE :BAR_CODE
                   AND NVL(B.RESULT,' ') LIKE :RESULT
                   AND C.PROD_TYPE(+) = APITECH.GET_PROD_TYPE1@BMRP2_DB(B.PART_NO)
                 ORDER BY A.PALLET_NO, A.SEQ_NO) WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                cmd.Parameters.Add("PART_NO", OracleType.VarChar).Value = (partNo ?? "").Trim();
                cmd.Parameters.Add("S_DATE", OracleType.VarChar).Value = string.IsNullOrEmpty(sDate) ? "00000000" : sDate;
                cmd.Parameters.Add("E_DATE", OracleType.VarChar).Value = string.IsNullOrEmpty(eDate) ? "99999999" : eDate;
                cmd.Parameters.Add("PALLET_NO", OracleType.VarChar).Value = (palletNo ?? "").Trim();
                cmd.Parameters.Add("BAR_CODE", OracleType.VarChar).Value = Like(barCode);
                cmd.Parameters.Add("RESULT", OracleType.VarChar).Value = Like(result);
                cmd.Parameters.Add("lim", OracleType.Int32).Value = Clamp(limit);
                return Read(cmd);
            }
        }

        private static string Like(string text)
        {
            return "%" + (text ?? "").Trim() + "%";
        }

        private static int Clamp(int limit)
        {
            int value = limit <= 0 ? 300 : limit;
            return Math.Min(value, 3000);
        }

        private static List<Dictionary<string, object>> Read(OracleCommand cmd)
        {
            List<Dictionary<string, object>> rows = new List<Dictionary<string, object>>();
            using (OracleDataReader reader = cmd.ExecuteReader())
            {
                int count = reader.FieldCount;
                while (reader.Read())
                {
                    Dictionary<string, object> row = new Dictionary<string, object>();
                    for (int i = 0; i < count; i++)
                    {
                        row[reader.GetName(i)] = reader.IsDBNull(i) ? "" : Convert.ToString(reader.GetValue(i))?.Trim();
                    }
                    rows.Add(row);
                }
            }
            return rows;
        }
    }
}
