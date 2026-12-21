using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OracleClient;
using System.Text;

namespace SapBridge
{
    /// <summary>
    /// 成品库存查询：还原自 C_IVI33。
    /// 1) Stock：TFORM1「BY機種查詢庫存」的棧板明細，SIM92/96/94 等原带 @bsfc_db 链接，在 BSFC 上执行；
    /// 2) StockOptions / StockBalances：MasterFM（TIVI331FM）主畫面的勾選項與 IVM51/IVM61 庫存主查詢，
    ///    原程式連 BMRP2（IVM51/IVM52/IVM53/IVM61/BMM01/GLM29/GLM26 及 RFQ 表都在 BMRP2），由主程序用
    ///    SapSettings.ScheduleDomain 切到 BMRP2 執行。只讀。
    /// </summary>
    internal sealed class InventoryRepository
    {
        private readonly Sim44Repository _owner;

        internal InventoryRepository(Sim44Repository owner)
        {
            _owner = owner;
        }

        /// <summary>
        /// 按料号查成品在库栈板。日期是包装入库日期区间（DELIVER_DATE），料号精确匹配（与原程式一致），
        /// 栈板号支持模糊。
        /// </summary>
        internal List<Dictionary<string, object>> Stock(string partNo, string recvDateFrom, string recvDateTo,
            string palletNo, int limit)
        {
            const string inner = @"SELECT A.*,
                       TRUNC(SYSDATE - TO_DATE(MO_IN_DATE, 'yyyy-mm-dd')) MO_IN_DAY,
                       DECODE(SIGN(TRUNC(SYSDATE - TO_DATE(MO_IN_DATE, 'yyyy-mm-dd')) - 180),1,'逾期',0,'非逾期',-1,'非逾期') OVER_STATUS,
                       NVL(D.UNFORBID_YN, 'N') UNFORBID_YN
                  FROM (
                        SELECT A.PART_NO, A.PALLET_NO, A.WARE_CODE, COUNT(A.PALLET_NO) QTY, A.PART_VER, F.DATE_CODE,
                               NVL((SELECT DISTINCT MO_IN_DATE FROM IVM10 WHERE API_IN_NO = A.IN_NO AND ROWNUM = 1), B.INSPECT_DATE) MO_IN_DATE
                          FROM (SELECT PART_NO, PALLET_NO, WARE_CODE, PART_VER, LINE_NAME, REMARK, IN_NO FROM SIM92
                                 WHERE PART_NO = :PART_NO
                                   AND NVL(LAST_PALLET,' ') <> '結案掃描'
                                   AND DELIVER_DATE BETWEEN :RECV_DATE1 AND :RECV_DATE2) A,
                               (SELECT PALLET_NO, INSPECT_DATE FROM SIM96
                                 WHERE RESULT IN ('ACC','UAI')
                                   AND PART_NO = :PART_NO2) B,
                               (SELECT PALLET_NO, DATE_CODE FROM SIM94 C
                                 WHERE PART_NO = :PART_NO3
                                   AND PALLET_NO LIKE :PALLET_NO
                                   AND NOT EXISTS (SELECT PELLET_NO FROM SIM33 D WHERE PELLET_NO = C.PALLET_NO AND BAR_CODE_START = C.BAR_CODE)
                                   AND NOT EXISTS (SELECT PELLET_NO FROM IVM635_DETAIL D WHERE PELLET_NO = C.PALLET_NO AND BAR_CODE = C.BAR_CODE)
                                   AND NOT EXISTS (SELECT PALLET_NO FROM IVM634_DETAIL D WHERE PALLET_NO = C.PALLET_NO AND BAR_CODE = C.BAR_CODE)
                                   AND GET_SIM33_BAR_YN(3, BAR_CODE, C.PART_NO) = 'N'
                                   AND GET_SIM33_BAR_YN(4, BAR_CODE, NULL) = 'N'
                                   AND GET_SIM33_BAR_YN(5, BAR_CODE, NULL) = 'N'
                                   AND GET_SIM33_BAR_YN(6, BAR_CODE, C.PART_NO) = 'N'
                                   AND GET_SIM33_BAR_YN(7, BAR_CODE, NULL) = 'N'
                                   AND GET_SIM33_BAR_YN(8, BAR_CODE, C.PART_NO) = 'N') F
                         WHERE A.PALLET_NO = B.PALLET_NO
                           AND A.PALLET_NO = F.PALLET_NO
                        GROUP BY PART_NO, A.PALLET_NO, WARE_CODE, A.PART_VER, F.DATE_CODE, IN_NO, INSPECT_DATE
                  ) A, SIM155_DETAIL D
                 WHERE A.PART_NO = D.PART_NO(+)
                   AND A.PALLET_NO = D.PALLET_NO(+)
                 ORDER BY MO_IN_DAY DESC";

            string sql = "SELECT * FROM (" + inner + ") WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                string part = (partNo ?? "").Trim();
                cmd.Parameters.Add("PART_NO", OracleType.VarChar).Value = part;
                cmd.Parameters.Add("PART_NO2", OracleType.VarChar).Value = part;
                cmd.Parameters.Add("PART_NO3", OracleType.VarChar).Value = part;
                cmd.Parameters.Add("RECV_DATE1", OracleType.VarChar).Value =
                    string.IsNullOrEmpty(recvDateFrom) ? "00000000" : recvDateFrom;
                cmd.Parameters.Add("RECV_DATE2", OracleType.VarChar).Value =
                    string.IsNullOrEmpty(recvDateTo) ? "99999999" : recvDateTo;
                cmd.Parameters.Add("PALLET_NO", OracleType.VarChar).Value = "%" + (palletNo ?? "").Trim() + "%";
                cmd.Parameters.Add("lim", OracleType.Int32).Value = limit <= 0 ? 500 : Math.Min(limit, 3000);
                return Read(cmd);
            }
        }

        /// <summary>
        /// 还自 C_IVI33 主畫面（MasterFM / TIVI331FM）的筛选选项：
        /// 廠別（GLM29）、倉別（IVM52）、庫別（固定 GS/JS/SS）、物管員（BMM01.CTRL）、
        /// 倉管員（IVM53.IVER_ID）、儲位（IVM53.MASTER_LOC）、月結年月預設（GLM26.NEXT_CLOSE_YM）。
        /// 每一项单独查、单独兜底，某张表没权限不会拖垮其它选项。
        /// </summary>
        internal Dictionary<string, object> StockOptions()
        {
            var errors = new List<string>();
            var result = new Dictionary<string, object>();
            result["facilities"] = OptionQuery(errors,
                "SELECT RTRIM(FAC_CODE) CODE, FAC_NAME NAME FROM GLM29 ORDER BY FAC_CODE");
            result["warehouses"] = OptionQuery(errors,
                "SELECT RTRIM(WARE_CODE) CODE, WARE_NAME NAME FROM IVM52 WHERE WARE_TYPE = 'M' AND LOCAL_CODE = 'Y' ORDER BY WARE_CODE");
            result["controllers"] = OptionQuery(errors,
                "SELECT DISTINCT CTRL CODE FROM BMM01 WHERE CTRL IS NOT NULL ORDER BY CTRL");
            result["keepers"] = OptionQuery(errors,
                "SELECT DISTINCT IVM53.IVER_ID CODE FROM IVM53, IVM52 WHERE IVM53.WARE_CODE = IVM52.WARE_CODE AND IVM52.WARE_TYPE = 'M' ORDER BY IVM53.IVER_ID");
            result["locations"] = OptionQuery(errors,
                "SELECT DISTINCT IVM53.MASTER_LOC CODE FROM IVM53, IVM52 WHERE IVM53.WARE_CODE = IVM52.WARE_CODE AND IVM52.WARE_TYPE = 'M' ORDER BY IVM53.MASTER_LOC");
            result["inventories"] = new List<Dictionary<string, object>>
            {
                new Dictionary<string, object> { ["CODE"] = "GS", ["NAME"] = "良品庫" },
                new Dictionary<string, object> { ["CODE"] = "JS", ["NAME"] = "不良品庫" },
                new Dictionary<string, object> { ["CODE"] = "SS", ["NAME"] = "廢品庫" },
            };
            string nextClose = "";
            try
            {
                using (OracleCommand cmd = _owner.Connection.CreateCommand())
                {
                    const string sql = "SELECT NEXT_CLOSE_YM FROM GLM26 WHERE JOB_NO='51'";
                    cmd.CommandText = sql;
                    _owner.SetLastSql(sql);
                    object value = cmd.ExecuteScalar();
                    nextClose = value == null || value == DBNull.Value ? "" : Convert.ToString(value).Trim();
                }
            }
            catch (Exception ex)
            {
                errors.Add("月結年月預設（GLM26）：" + ex.Message);
            }
            result["nextCloseYm"] = nextClose;
            result["warnings"] = errors;
            return result;
        }

        private List<Dictionary<string, object>> OptionQuery(List<string> errors, string sql)
        {
            try
            {
                using (OracleCommand cmd = _owner.Connection.CreateCommand())
                {
                    cmd.CommandText = sql;
                    _owner.SetLastSql(sql);
                    return Read(cmd);
                }
            }
            catch (Exception ex)
            {
                errors.Add(ex.Message);
                return new List<Dictionary<string, object>>();
            }
        }

        /// <summary>IVM51/IVM61 的可用庫存表達式（與原程式 0x61e8/0x67cc 的 BAL_QTY 公式相同）</summary>
        private static string BalanceExpression(string alias)
        {
            return "NVL(" + alias + ".OPEN_QTY,0)+NVL(" + alias + ".MO_INQTY,0)+NVL(" + alias + ".RWK_INQTY,0)+NVL(" + alias + ".OTH_INQTY,0)"
                 + "+NVL(" + alias + ".RMA_INQTY,0)+NVL(" + alias + ".RWK_RTQTY,0)+NVL(" + alias + ".RMA_RTQTY,0)+NVL(" + alias + ".OTH_RTQTY,0)"
                 + "-NVL(" + alias + ".OVS_IRQTY,0)-NVL(" + alias + ".ITTAX_IRQTY,0)-NVL(" + alias + ".ITNOTAX_IRQTY,0)-NVL(" + alias + ".MO_IRQTY,0)"
                 + "-NVL(" + alias + ".RWK_IRQTY,0)-NVL(" + alias + ".OTH_IRQTY,0)-NVL(" + alias + ".WAIT_ONBOARD_QTY,0)";
        }

        /// <summary>原程式勾選「RFQ銷售數量相關資訊」時掛上的 RFQ/客戶資料子查詢（取自 C_IVI33 的 TIVI332FM SQL）</summary>
        private const string RfqSubquery = @"SELECT pdmrfq01.MODELNUMBER, H.END_CUST_SHNM As ENDCUSTOMER, H.PROD_TYPE As PRODUCTTYPE, pdmrfq01.APPLICATION, pdmrfq01.VOLTAGERANGE,
pdmrfq01.EFFICIENCY, pdmrfq01.OUTPUTCURRENT1, pdmrfq01.OUTPUTVOLTAGE1,
pdmrfq01.DIMENSION, pdmrfq01.FORMFACTOR, pdmrfq01.PFC, pdmrfq01.RFQNUMBER,
pdmrfq01.CREATOR,C.EMP_CNAME, PO_CUST_NO,E.PART_DESCRP,NVL(F.SUM_SHIP_QTY,0)SUM_SHIP_QTY,H.BUSI_DEPT
FROM APITECH.pdmrfq01,(SELECT MODELNUMBER,CREATOR,MAX(ACTION_CODE)MACTION_CODE
FROM  APITECH.pdmrfq01
GROUP BY MODELNUMBER,CREATOR HAVING MAX(ACTION_CODE) <> '0') A,HMM01 C,
(SELECT * FROM APITECH.SFM85 WHERE (ROWID,PART_NO,SALES_ID) IN
(SELECT MAX(ROWID) XROWID,PART_NO,SALES_ID
FROM  APITECH.SFM85                WHERE (TRIM(VALID_DATE_TO) IS NULL)
OR (VALID_DATE_TO <= TO_CHAR(SYSDATE,'YYYYMMDD'))
GROUP BY PART_NO,SALES_ID))D,BMM04 E,
 (SELECT SFM21.PART_NO, SUM(SHIP_QTY)SUM_SHIP_QTY
  FROM SFM20 ,SFM21                     WHERE SHIP_CODE IN ('1','3')
  AND VOUCH_DATE > '2005' AND CHARGE_TYPE = 'Y'                     AND AR_TRANS = 'Y'
  AND SFM20.SOM_NO = SFM21.SOM_NO
  AND TRIM(SFM21.PART_NO) IS NOT NULL
      GROUP BY SFM21.PART_NO) F,(SELECT MODELNUMBER,MAX(ACTION_CODE||TO_CHAR(UPD_DATE,'YYYYMMDDSSIIMM'))MACTION_DATE
                                FROM  APITECH.pdmrfq01 GROUP BY MODELNUMBER)G,(Select PART_NO,PROD_TYPE,END_CUST_SHNM,BUSI_DEPT From APITECH.IVM81) H
   WHERE pdmrfq01.MODELNUMBER = A.MODELNUMBER
         AND   pdmrfq01.CREATOR = A.CREATOR
         AND   pdmrfq01.ACTION_CODE = A.MACTION_CODE
         AND   pdmrfq01.CREATOR = C.EMP_NO
         AND   pdmrfq01.MODELNUMBER = D.PART_NO(+)
         AND   pdmrfq01.CREATOR = D.SALES_ID(+)
         AND   pdmrfq01.MODELNUMBER= E.PART_NO
         AND   (pdmrfq01.ACTION_CODE||TO_CHAR(pdmrfq01.UPD_DATE,'YYYYMMDDSSIIMM')) = G.MACTION_DATE
         AND   pdmrfq01.MODELNUMBER = G.MODELNUMBER
         AND   pdmrfq01.MODELNUMBER = F.PART_NO
         And   pdmrfq01.MODELNUMBER = H.PART_NO";

        /// <summary>
        /// 成品庫存主查詢（還原自 C_IVI33 的 MasterFM / TIVI331FM → TIVI332FM）：
        /// stockYm 為空 = 即時庫存 IVM51；stockYm 有 6 位 = 月結庫存 IVM61（STOCK_YM = :STOCK_YM）。
        /// 過濾：物料編號前綴、廠別/倉別/庫別/物管員/倉管員/儲位（勾選的 IN 清單）、只列可用庫存 BAL_QTY &gt; 0；
        /// rfq = true 時附加 RFQ/客戶銷售資訊 X 子查詢。只讀。
        /// </summary>
        internal List<Dictionary<string, object>> StockBalances(string partNo, string stockYm,
            List<string> facCodes, List<string> wareCodes, List<string> invCodes, List<string> ctrls,
            List<string> keepers, List<string> locations, bool rfq, int limit)
        {
            bool month = !string.IsNullOrWhiteSpace(stockYm) && stockYm.Trim().Length == 6;
            string alias = month ? "IVM61" : "IVM51";
            string balance = BalanceExpression(alias);
            var sb = new StringBuilder();
            sb.Append("SELECT ").Append(alias).Append(".*, ").Append(balance).Append(" AS BAL_QTY, ")
              .Append("SUBSTRB(RPAD(BMM04.PART_DESCRP,20,' ')||' '||BMM04.PART_SPEC,1,30) AS PART_NAME");
            if (rfq)
            {
                sb.Append(", RFQX.*");
            }
            sb.Append(" FROM ").Append(alias).Append(", BMM04");
            if (rfq)
            {
                sb.Append(", (").Append(RfqSubquery).Append(") RFQX");
            }
            sb.Append(" WHERE ").Append(alias).Append(".PART_NO = BMM04.PART_NO");
            if (month)
            {
                sb.Append(" AND ").Append(alias).Append(".STOCK_YM = :STOCK_YM");
            }
            if (rfq)
            {
                sb.Append(" AND ").Append(alias).Append(".PART_NO = RFQX.MODELNUMBER(+)");
            }
            sb.Append(" AND ").Append(alias).Append(".PART_NO LIKE :PART_NO");
            var args = new List<KeyValuePair<string, string>>();
            string p = (partNo ?? "").Trim();
            if (p.Length > 0 && p.IndexOf('%') < 0)
            {
                p += "%";
            }
            args.Add(new KeyValuePair<string, string>("PART_NO", p.Length == 0 ? "%" : p));
            if (month)
            {
                args.Add(new KeyValuePair<string, string>("STOCK_YM", stockYm.Trim()));
            }
            AddIn(sb, args, alias + ".FAC_CODE", facCodes, "FAC");
            AddIn(sb, args, alias + ".WARE_CODE", wareCodes, "WARE");
            AddIn(sb, args, alias + ".INV_CODE", invCodes, "INV");
            AddIn(sb, args, "BMM04.CTRL", ctrls, "CTRL");
            AddIn(sb, args, alias + ".IVER_ID", keepers, "IVER");
            AddIn(sb, args, alias + ".MASTER_LOC", locations, "LOC");
            sb.Append(" AND (").Append(balance).Append(") > 0 ORDER BY ").Append(alias).Append(".PART_NO");
            string sql = "SELECT * FROM (" + sb + ") WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                foreach (KeyValuePair<string, string> arg in args)
                {
                    cmd.Parameters.Add(arg.Key, OracleType.VarChar).Value = arg.Value;
                }
                cmd.Parameters.Add("lim", OracleType.Int32).Value = limit <= 0 ? 1000 : Math.Min(limit, 5000);
                return Read(cmd);
            }
        }

        private static void AddIn(StringBuilder sb, List<KeyValuePair<string, string>> args, string column,
            List<string> values, string prefix)
        {
            if (values == null || values.Count == 0)
            {
                return;
            }
            var names = new List<string>();
            foreach (string raw in values)
            {
                string value = (raw ?? "").Trim();
                if (value.Length == 0)
                {
                    continue;
                }
                string name = prefix + (names.Count + 1);
                names.Add(":" + name);
                args.Add(new KeyValuePair<string, string>(name, value));
            }
            if (names.Count > 0)
            {
                sb.Append(" AND ").Append(column).Append(" IN(").Append(string.Join(",", names.ToArray())).Append(")");
            }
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
