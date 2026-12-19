using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OracleClient;

namespace MesBridge
{
    /// <summary>
    /// 生产排程（IVM540）查询：还原自 C_IVI540_BL「小工令查询 / 月排程」。
    /// 这张表就是 ORT 预领「月排程」的数据来源，按生产日期区间（可选 PCB）取。只读。
    /// </summary>
    internal sealed class ProductionRepository
    {
        private readonly Sim44Repository _owner;
        private string _prodDateType;

        internal ProductionRepository(Sim44Repository owner)
        {
            _owner = owner;
        }

        /// <summary>
        /// 月排程查询。日期按 yyyyMMdd 传入；PROD_DATE 的实际类型（DATE / 字符串）
        /// 先查一次数据字典再决定怎么写条件，避免隐式转换把查询弄坏。
        /// </summary>
        internal List<Dictionary<string, object>> Schedule(string dateFrom, string dateTo, string pcb, int limit)
        {
            string table = _owner.ResolveTable("IVM540");
            bool isDate = ProdDateIsDate(table);
            List<string> where = new List<string>();
            List<KeyValuePair<string, object>> args = new List<KeyValuePair<string, object>>();

            if (!string.IsNullOrEmpty(dateFrom))
            {
                where.Add(isDate ? "PROD_DATE >= TO_DATE(:d1,'YYYYMMDD')" : "PROD_DATE >= :d1");
                args.Add(new KeyValuePair<string, object>("d1", dateFrom));
            }
            if (!string.IsNullOrEmpty(dateTo))
            {
                where.Add(isDate ? "PROD_DATE <= TO_DATE(:d2,'YYYYMMDD')" : "PROD_DATE <= :d2");
                args.Add(new KeyValuePair<string, object>("d2", dateTo));
            }
            if (!string.IsNullOrWhiteSpace(pcb))
            {
                where.Add("PCB LIKE :pcb");
                args.Add(new KeyValuePair<string, object>("pcb", "%" + pcb.Trim() + "%"));
            }
            string condition = where.Count == 0 ? "" : " AND " + string.Join(" AND ", where.ToArray());

            // 列名不写死：不同版本 IVM540 的列会变，SELECT * 交给界面按实际列渲染
            string sql = "SELECT * FROM ( SELECT * FROM " + table + " WHERE 1 = 1" + condition
                         + " ORDER BY PROD_DATE, PCB ) WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                foreach (KeyValuePair<string, object> arg in args)
                {
                    cmd.Parameters.Add(arg.Key, OracleType.VarChar).Value = arg.Value;
                }
                cmd.Parameters.Add("lim", OracleType.Int32).Value = limit <= 0 ? 500 : Math.Min(limit, 3000);
                return Read(cmd);
            }
        }

        /// <summary>准备领用单（IVM530_MP）：还原自 C_IVR621_BL，按单据日期区间/单据号区间过滤。只读。</summary>
        internal List<Dictionary<string, object>> PrepareIssue(string dateFrom, string dateTo, string user,
            string vchnoFrom, string vchnoTo, string partFrom, string partTo, int limit)
        {
            string table = _owner.ResolveTable("IVM530_MP");
            List<string> where = new List<string>();
            List<KeyValuePair<string, object>> args = new List<KeyValuePair<string, object>>();
            if (!string.IsNullOrEmpty(dateFrom))
            {
                where.Add("VCHNO_DATE >= :d1");
                args.Add(new KeyValuePair<string, object>("d1", dateFrom));
            }
            if (!string.IsNullOrEmpty(dateTo))
            {
                where.Add("VCHNO_DATE <= :d2");
                args.Add(new KeyValuePair<string, object>("d2", dateTo));
            }
            if (!string.IsNullOrWhiteSpace(user))
            {
                where.Add("UPD_USER LIKE :u");
                args.Add(new KeyValuePair<string, object>("u", "%" + user.Trim() + "%"));
            }
            if (!string.IsNullOrWhiteSpace(vchnoFrom))
            {
                where.Add("VCHNO >= :v1");
                args.Add(new KeyValuePair<string, object>("v1", vchnoFrom.Trim()));
            }
            if (!string.IsNullOrWhiteSpace(vchnoTo))
            {
                where.Add("VCHNO <= :v2");
                args.Add(new KeyValuePair<string, object>("v2", vchnoTo.Trim()));
            }
            if (!string.IsNullOrWhiteSpace(partFrom))
            {
                where.Add("PART_NO >= :p1");
                args.Add(new KeyValuePair<string, object>("p1", partFrom.Trim()));
            }
            if (!string.IsNullOrWhiteSpace(partTo))
            {
                where.Add("PART_NO <= :p2");
                args.Add(new KeyValuePair<string, object>("p2", partTo.Trim()));
            }
            string condition = where.Count == 0 ? "" : " WHERE " + string.Join(" AND ", where.ToArray());
            string sql = "SELECT * FROM ( SELECT * FROM " + table + condition
                         + " ORDER BY VCHNO_DATE DESC, VCHNO, VCH_SEQ ) WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                foreach (KeyValuePair<string, object> arg in args)
                {
                    cmd.Parameters.Add(arg.Key, OracleType.VarChar).Value = arg.Value;
                }
                cmd.Parameters.Add("lim", OracleType.Int32).Value = limit <= 0 ? 500 : Math.Min(limit, 3000);
                return Read(cmd);
            }
        }

        /* ###############################  小工令生產計劃查詢（還原自 C_IVI540_BL）  ############################### */

        private const string PlanSql = @"select a.*,b.part_no,DECODE(RTRIM(B.PCS_PRINT_DATE), NULL,'N','Y') AS PCS_PRINT_YN,get_bihrs(b.part_no) bi_hrs,
(CASE WHEN PCB IN ('重工','變壓器','電感','自製') OR A.LINE_NO LIKE 'S%' THEN  NULL  ELSE   round((A.QTY1+A.QTY2)/(3600/decode(qty1+QTY2,0,APITECH.GET_PROC_TIME('D',B.PART_NO),APITECH.GET_PROC_TIME('M',B.PART_NO))),2) END) TIME1,
GET_SECTION_STD_HR(B.PART_NO,'20') STD_HR_20,GET_SECTION_STD_HR(B.PART_NO,'30') STD_HR_30,GET_SECTION_STD_HR(B.PART_NO,'80') STD_HR_80,SUBSTRB(GET_BOM_LOCATION(B.PART_NO),1,700) LOCATION,
GET_SECTION_STD_HR(B.PART_NO,'150') STD_HR_150,GET_SECTION_STD_HR(B.PART_NO,'170') STD_HR_170,decode(substr(a.mo_no,1,1),'D',GET_SMT_POINTS_1(B.PART_NO),GET_SMT_POINTS(A.MO_NO)) STD_POINTS,(CASE WHEN PCB IN ('重工','變壓器','電感','自製') OR A.LINE_NO LIKE 'S%' THEN  NULL  ELSE substr(GET_PCB_LOCATION(b.part_no),1,100) END)PCB_LOCATION,
decode(substr(a.mo_no,1,1),'D',GET_SMT_POINTS_1(B.PART_NO),GET_SMT_POINTS(A.MO_NO))*A.QTY2 POINTS_SUM ,DECODE(qty1,0,ROUND(QTY2*GET_STD_HR_SECT(b.part_no,'10',A.PROD_DATE)/60 ,2),0) WK_HR_CP1,(CASE WHEN PCB IN ('重工','變壓器','電感','自製') OR A.LINE_NO LIKE 'S%' THEN  NULL ELSE (CASE WHEN (SELECT COUNT(*) FROM IVM22 WHERE IVM22.PART_NO =B.PART_NO AND  SECTION_CODE IN ('20','20T'))=0 THEN 'N' ELSE 'Y' END)END) FURNACE_YN
 from (select A.mo_no,apitech.GET_MO_QTY(MO_NO) MO_QTY,A.date_code,A.pcb,A.version,A.line_no,A.prod_date,
A.qty1,A.qty2,A.proc_seq,A.remark,reason,
A.wk_hr_t TIME,A.send_yn,A.upd_user,A.upd_date,A.upd_time,
A.wk_hr_hk,A.wk_hr_cp,A.flag,MO_MARK,
apitech.get_qty((:prod_date_s),mo_no)-SUM(QTY1+QTY2)
OVER (PARTITION BY MO_NO ORDER BY PROD_DATE,MO_NO,line_no
 ROWS UNBOUNDED PRECEDING) xqty
 from apitech.ivm540 A
where
 A.version like :version
and A.prod_date >=:prod_date_s
and A.prod_date <=:prod_date_e
and A.pcb like :pcb
and A.line_no like :line_no
and MO_no like :MO_no
AND NVL(MO_MARK,' ') LIKE :MO_MARK
) A,APITECH.IVM05 B
WHERE A.MO_NO=B.MO_NO and NVL(b.part_no,' ') like :part_no  and b.division_code=:DIV
order by prod_date,A.line_no,A.proc_seq,A.mo_no";

        private const string PlanBackupSql = @"select a.*,b.part_no,
DECODE(RTRIM(B.PCS_PRINT_DATE), NULL,'N','Y') AS PCS_PRINT_YN,
get_bihrs(b.part_no) bi_hrs from
(select A.mo_no,apitech.GET_MO_QTY(MO_NO) MO_QTY,A.date_code,A.pcb,A.version,A.line_no,A.prod_date,
        A.qty1,A.qty2,A.proc_seq,A.remark,reason,A.wk_hr_t TIME,A.send_yn,A.upd_user,
        A.upd_date,A.upd_time,A.wk_hr_t,A.wk_hr_hk,A.wk_hr_cp,A.flag,MO_MARK,
        apitech.get_qty((:prod_date_s),mo_no)-SUM(QTY1+QTY2)
       OVER (PARTITION BY MO_NO ORDER BY PROD_DATE,MO_NO,line_no ROWS UNBOUNDED PRECEDING) xqty
 from apitech.ivm540@BMRP2BK_DB A
 where A.version like :version
 and A.prod_date >=:prod_date_s
 and A.prod_date <=:prod_date_e
 and A.pcb like :pcb
 and A.line_no like :line_no
 and MO_no like :MO_no
 AND NVL(MO_MARK,' ') LIKE :MO_MARK
) A,APITECH.IVM05 B
WHERE A.MO_NO=B.MO_NO and b.part_no like :part_no  and b.division_code=:DIV
order by prod_date,A.line_no,A.proc_seq,A.mo_no";

        private const string WorkOrderStatusSql = @"select a.mo_no,a.part_no,pcs_rls_date as rls_date,A.MO_qty,qty2,a.mo_qty-b.qty qty1,PROD_DATE,line_no,
get_bihrs(a.part_no) bi_hrs from
 IVM05 a,
 ( SELECT a.mo_no,qty2,qty,A.DIVISION_CODE FROM
    (  SELECT mo_no,SUM(nvl(qty1,0)+nvl(qty2,0)) qty2,DIVISION_CODE FROM
       (   SELECT J.* FROM apitech.IVM540 J,
          ( SELECT PCB,PROD_DATE,MAX(VERSION) VERSION,FAC_CODE FROM APITECH.IVM540
             WHERE prod_date BETWEEN :ED_ST AND :ED_END
            GROUP BY PCB,PROD_DATE,FAC_CODE ) K
          WHERE J.PCB=K.PCB
            AND J.PROD_DATE=K.PROD_DATE
            AND J.VERSION=K.VERSION
            AND J.FAC_CODE=K.FAC_CODE
           AND  J. prod_date BETWEEN :ED_ST AND :ED_END
            AND J.DIVISION_CODE=:DIV
           and  (nvl(qty1,0)+nvl(qty2,0))>0  )
      group by mo_no,DIVISION_CODE) a,
    ( select  mo_no,SUM(QTY1+QTY2) qty  FROM
     (  SELECT J.* FROM apitech.IVM540 J,
          ( SELECT PCB,PROD_DATE,MAX(VERSION) VERSION,FAC_CODE FROM APITECH.IVM540
             WHERE prod_date BETWEEN :ED_ST AND :ED_END
            GROUP BY PCB,PROD_DATE,FAC_CODE ) K
          WHERE J.PCB=K.PCB
            AND J.PROD_DATE=K.PROD_DATE
            AND J.VERSION=K.VERSION
            AND J.FAC_CODE=K.FAC_CODE
            AND J.DIVISION_CODE=:DIV
            AND J.prod_date<= :ED_END )
       GROUP BY MO_NO     ) b
      WHERE A.MO_NO=B.MO_NO  ) B,

 (SELECT MO_NO,DIVISION_CODE,
       (CASE WHEN apitech.GET_MO_qty(MO_NO)=SUM(QTY1+QTY2) THEN MAX(PROD_DATE)
        ELSE '' END) PROD_DATE
  FROM  (  SELECT J.* FROM apitech.IVM540 J,
          ( SELECT PCB,PROD_DATE,MAX(VERSION) VERSION,FAC_CODE FROM APITECH.IVM540
             WHERE prod_date BETWEEN :ED_ST AND :ED_END
            GROUP BY PCB,PROD_DATE,FAC_CODE ) K
          WHERE J.PCB=K.PCB
            AND J.PROD_DATE=K.PROD_DATE
            AND J.VERSION=K.VERSION
            AND J.FAC_CODE=K.FAC_CODE
            AND J.DIVISION_CODE=:DIV
            AND J.prod_date<= :ED_END )
   GROUP BY MO_NO,DIVISION_CODE) C
 where a.mo_no=b.mo_no
 AND A.MO_NO=C.MO_NO
 AND A.MO_NO LIKE:MO_NO
 AND A.PART_NO LIKE :PART_NO";

        private const string WorkOrderNotStartedSql = @"select mo_no,part_no,pcs_rls_date as rls_date,MO_qty ,'0' QTY2,'0' QTY1,' ' PROD_DATE,line_no,
 get_bihrs(part_no) bi_hrs from APITECH.IVM05
 WHERE CLOSE_CODE='N'
 AND SUBSTR(MO_NO,1,1) IN ('H','P','D')
 AND PCS_ISSUE_DATE IS NOT NULL
 AND PART_NO LIKE :PART_NO
 AND MO_NO LIKE :MO_NO and division_code=:div
 AND MO_NO NOT IN
 (SELECT DISTINCT MO_NO FROM APITECH.IVM540
  WHERE VERSION>='A')";

        private const string ModelQuerySql = @"SELECT trim(substr(apitech.GET_MO_MODEL(mo_no),1,18)) part_no,MO_NO,PROD_DATE,DECODE(NVL(QTY1,0),0,NVL(QTY2,0),QTY1) QTY,line_no,
get_bihrs(trim(substr(apitech.GET_MO_MODEL(mo_no),1,18))) bi_hrs
FROM APITECH.IVM540 A
WHERE (PCB,PROD_DATE,VERSION) IN
     (SELECT PCB,PROD_DATE,MAX(VERSION) FROM apitech.IVM540 A,APITECH.IVM05 B
       WHERE prod_date BETWEEN :ED_ST AND :ED_END  AND A.MO_NO=B.MO_NO AND B.DIVISION_CODE LIKE :DIV
        GROUP BY PCB,PROD_DATE)
AND trim(substr(apitech.GET_MO_MODEL(mo_no),1,18))  LIKE :PART_NO
ORDER BY trim(substr(apitech.GET_MO_MODEL(a.mo_no),1,18)),a.MO_NO,a.PROD_DATE";

        private const string MonthScheduleSql = @"select
ym,line_no,dt,part_no,SUM(qty) QTY ,get_bihrs(part_no) bi_hrs
 from
(select line_no,substr(apitech.GET_MO_MODEL(mo_no),1,18) part_no,
substr(prod_date,1,6) ym,substr(prod_date,7,2) dt,DIVISION_CODE,
DECODE(SUBSTR(MO_NO,1,1),'R',0,qty1+qty2) qty from APITECH.ivm540
where (pcb,prod_date,version,FAC_CODE) in
(select pcb,prod_date,max(version),FAC_CODE from APITECH.ivm540
  group by pcb,prod_date,FAC_CODE)
  and prod_date>=:date_s and  prod_date<=:date_e
  and line_no like :line_no  AND DIVISION_CODE LIKE :DIV
  and     SUBSTR(GET_PART_TYPE(SUBSTR(GET_MO_MODEL(mo_no),1,16)),1,2) like 'MP'
)
where part_no like :part_no
Group by ym,line_no,dt,part_no
order by ym,line_no,dt,part_no";

        internal sealed class Ivm540Result
        {
            internal List<Dictionary<string, object>> Rows = new List<Dictionary<string, object>>();
            internal string Version = "";
        }

        /// <summary>
        /// 小工令主查詢。mode：version = BY版本（查 apitech.IVM540）、latest = 最新版本（先取 MAX(VERSION)）、
        /// backup = 備份庫（查 ivm540@BMRP2BK_DB）。SQL 與參數拼法對齊原 C_IVI540_BL 的 TForm1。
        /// </summary>
        internal Ivm540Result Ivm540Plan(string mode, string pcb, string dateFrom, string dateTo,
            string version, string lineNo, string partNo, string moNo, bool changeLineOnly, string division, int limit)
        {
            string m = (mode ?? "").Trim().ToLowerInvariant();
            bool backup = m == "backup";
            string d1 = Date8(dateFrom);
            string d2 = Date8(dateTo);
            string div = (division ?? "").Trim();
            if (div.Length == 0)
            {
                div = "H";
            }
            string pcbPattern = string.IsNullOrWhiteSpace(pcb)
                || string.Equals(pcb.Trim(), "ALL", StringComparison.OrdinalIgnoreCase)
                    ? "%" : pcb.Trim();
            string ver = VersionPattern(version);
            if (m == "latest")
            {
                ver = MaxVersion(backup, d1, pcbPattern, div);
                if (string.IsNullOrEmpty(ver))
                {
                    return new Ivm540Result();
                }
                ver += "%";
            }
            string sql = "SELECT * FROM (" + (backup ? PlanBackupSql : PlanSql) + ") WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                AddText(cmd, "prod_date_s", d1);
                AddText(cmd, "prod_date_e", d2);
                AddText(cmd, "version", ver);
                AddText(cmd, "pcb", pcbPattern);
                AddText(cmd, "line_no", LikeContains(lineNo));
                AddText(cmd, "MO_no", LikeContains(moNo));
                AddText(cmd, "MO_MARK", changeLineOnly ? "Y%" : "%");
                AddText(cmd, "part_no", LikeContains(partNo));
                AddText(cmd, "DIV", div);
                cmd.Parameters.Add("lim", OracleType.Int32).Value = ClampLimit(limit);
                return new Ivm540Result { Rows = Read(cmd), Version = ver };
            }
        }

        /// <summary>取某天某制程的最大版本（最新版本模式；備份庫走 @BMRP2BK_DB 鏈接）</summary>
        private string MaxVersion(bool backup, string prodDate, string pcbPattern, string division)
        {
            string table = backup ? "apitech.IVM540@BMRP2BK_DB" : "apitech.IVM540";
            string sql = "SELECT MAX(VERSION) VARSION FROM " + table
                       + " A WHERE PROD_DATE=:PROD_DATE AND PCB like :PCB AND DIVISION_CODE=:DIV";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                AddText(cmd, "PROD_DATE", prodDate);
                AddText(cmd, "PCB", pcbPattern);
                AddText(cmd, "DIV", division);
                object value = cmd.ExecuteScalar();
                return value == null || value == DBNull.Value ? "" : Convert.ToString(value).Trim();
            }
        }

        /// <summary>工令生產狀況查詢（TFRMQU_MO）：未投產時走「未投產工令」那條 SQL（不含日期範圍條件）</summary>
        internal List<Dictionary<string, object>> Ivm540Status(string moNo, string partNo, string endFrom, string endTo,
            bool notStarted, string division, int limit)
        {
            string div = string.IsNullOrWhiteSpace(division) ? "H" : division.Trim();
            string sql;
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                if (notStarted)
                {
                    sql = "SELECT * FROM (" + WorkOrderNotStartedSql + ") WHERE ROWNUM <= :lim";
                    cmd.CommandText = sql;
                    AddText(cmd, "PART_NO", LikeContains(partNo));
                    AddText(cmd, "MO_NO", LikeContains(moNo));
                    AddText(cmd, "div", div);
                }
                else
                {
                    sql = "SELECT * FROM (" + WorkOrderStatusSql + ") WHERE ROWNUM <= :lim";
                    cmd.CommandText = sql;
                    AddText(cmd, "ED_ST", Date8(endFrom));
                    AddText(cmd, "ED_END", Date8(endTo));
                    AddText(cmd, "DIV", div);
                    AddText(cmd, "MO_NO", LikeContains(moNo));
                    AddText(cmd, "PART_NO", LikeContains(partNo));
                }
                _owner.SetLastSql(sql);
                cmd.Parameters.Add("lim", OracleType.Int32).Value = ClampLimit(limit);
                return Read(cmd);
            }
        }

        /// <summary>機種查詢（TForm3）：各制程每天最新版本的投產數量</summary>
        internal List<Dictionary<string, object>> Ivm540Model(string partNo, string dateFrom, string dateTo,
            string division, int limit)
        {
            string sql = "SELECT * FROM (" + ModelQuerySql + ") WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                AddText(cmd, "ED_ST", Date8(dateFrom));
                AddText(cmd, "ED_END", Date8(dateTo));
                AddText(cmd, "DIV", string.IsNullOrWhiteSpace(division) ? "H" : division.Trim());
                AddText(cmd, "PART_NO", LikeContains(partNo));
                cmd.Parameters.Add("lim", OracleType.Int32).Value = ClampLimit(limit);
                return Read(cmd);
            }
        }

        /// <summary>月排程表查詢（TForm4）：各線別/日期/機種的 MP 類排程數量（唯讀）</summary>
        internal List<Dictionary<string, object>> Ivm540Month(string dateFrom, string dateTo, string lineNo,
            string partNo, string division, int limit)
        {
            string sql = "SELECT * FROM (" + MonthScheduleSql + ") WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                AddText(cmd, "date_s", Date8(dateFrom));
                AddText(cmd, "date_e", Date8(dateTo));
                AddText(cmd, "line_no", LikeContains(lineNo));
                AddText(cmd, "DIV", string.IsNullOrWhiteSpace(division) ? "H" : division.Trim());
                AddText(cmd, "part_no", LikeContains(partNo));
                cmd.Parameters.Add("lim", OracleType.Int32).Value = ClampLimit(limit);
                return Read(cmd);
            }
        }

        private static void AddText(OracleCommand cmd, string name, string value)
        {
            cmd.Parameters.Add(name, OracleType.VarChar).Value = value ?? "";
        }

        private static int ClampLimit(int limit)
        {
            if (limit <= 0)
            {
                return 3000;
            }
            return limit > 20000 ? 20000 : limit;
        }

        /// <summary>日期統一成 SAP和BAP 用的 yyyyMMdd（去掉使用者輸入的 / 或 -）</summary>
        private static string Date8(string text)
        {
            string s = (text ?? "").Trim().Replace("/", "").Replace("-", "");
            if (s.Length == 8)
            {
                return s;
            }
            DateTime parsed;
            string[] formats = { "yyyy/M/d", "yyyy/MM/dd", "yyyy-M-d", "yyyy-MM-dd", "yyyyMMdd" };
            if (DateTime.TryParseExact((text ?? "").Trim(), formats, System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None, out parsed)
                || DateTime.TryParse((text ?? "").Trim(), out parsed))
            {
                return parsed.ToString("yyyyMMdd");
            }
            return s;
        }

        /// <summary>模糊查詢：沒寫 % 的關鍵字前後補 %（空值查全部）</summary>
        private static string LikeContains(string text)
        {
            string s = (text ?? "").Trim();
            if (s.Length == 0)
            {
                return "%";
            }
            if (s.Trim('%').Length == 0)
            {
                return "%";
            }
            return s.IndexOf('%') >= 0 ? s : "%" + s + "%";
        }

        /// <summary>VERSION 用 like 查：空 = 全部；輸入 A 視為 A 開頭（A%）；已帶 % 則原樣</summary>
        private static string VersionPattern(string text)
        {
            string s = (text ?? "").Trim();
            if (s.Length == 0)
            {
                return "%";
            }
            return s.IndexOf('%') >= 0 ? s : s + "%";
        }

        /// <summary>PROD_DATE 是不是 DATE 类型（查一次就缓存）</summary>
        private bool ProdDateIsDate(string table)
        {
            if (_prodDateType != null)
            {
                return _prodDateType == "DATE";
            }
            string owner = "";
            string name = table;
            int dot = table.IndexOf('.');
            if (dot > 0)
            {
                owner = table.Substring(0, dot);
                name = table.Substring(dot + 1);
            }
            _prodDateType = "VARCHAR2";
            try
            {
                using (OracleCommand cmd = _owner.Connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT DATA_TYPE FROM ALL_TAB_COLUMNS WHERE TABLE_NAME = :t AND COLUMN_NAME = 'PROD_DATE'"
                                      + (owner.Length > 0 ? " AND OWNER = :o" : " AND OWNER = USER");
                    cmd.Parameters.Add("t", OracleType.VarChar).Value = name.ToUpperInvariant();
                    if (owner.Length > 0)
                    {
                        cmd.Parameters.Add("o", OracleType.VarChar).Value = owner.ToUpperInvariant();
                    }
                    object value = cmd.ExecuteScalar();
                    if (value != null)
                    {
                        _prodDateType = Convert.ToString(value).Trim().ToUpperInvariant();
                    }
                }
            }
            catch
            {
                // 查不到就按字符串处理（SAP和BAP 里日期大多是 yyyyMMdd 字符串）
            }
            return _prodDateType == "DATE";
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
