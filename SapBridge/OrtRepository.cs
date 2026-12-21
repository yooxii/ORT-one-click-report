using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OracleClient;
using System.Globalization;

namespace SapBridge
{
    /// <summary>
    /// ORT（SIM621）数据访问层：整段语句从 C_SIM529「ORT e-Lab 管理系統」逆向而来
    /// （逆向记录见 docs/legacy-sql/C_SIM529.txt），这里按桥接进程的习惯改写成参数化 SQL。
    /// 对应原程式的两块界面：
    ///   主窗体 TMASTERFM —— SIM621 的查询（quSIM621）、逐笔/整批新增（insert_sim621），
    ///                      以及扫外控后「外控 → 栈板/内控/工令 → 机种 → 版本/品名规格/客户别/产品别」的联动带出；
    ///   子窗体 TFORM2「Test Report」—— 报告上传回写（FILE_NAME/FILE_VER/FILE_PATH/END_DATE/RESULT），
    ///                      再调库里的存储过程 SEND_ORT_SIM621 呈核。
    /// 表名一律走 <see cref="Sim44Repository.ResolveTable"/>（先试裸名、再试 APITECH. 前缀）。
    /// SIM621 是主表，访问不到直接抛 notable；其它表都只是「有就带出、没有就留空」的辅助表，
    /// 解析或查询失败只往 warnings 里记一句，绝不让一次扫码 / 一次查询整体失败。
    /// 桥接这边不做「预演模式」：要不要预演由主程序决定。
    /// </summary>
    internal sealed class OrtRepository
    {
        /// <summary>BMRP2 链接名（老程式的写法之一）：IVM81@bmrp2_db.world</summary>
        private const string LinkMrpWorld = "@BMRP2_DB.WORLD";

        /// <summary>BMRP2 链接名（老程式的写法之二）：IVM540_ORT@Bmrp2_Db</summary>
        private const string LinkMrp = "@BMRP2_DB";

        private readonly Sim44Repository _owner;

        internal OrtRepository(Sim44Repository owner)
        {
            _owner = owner;
        }

        /* ################################  扫码联动带出  ################################ */

        /// <summary>
        /// 扫外控条码后把界面上要一起带出来的字段一次取齐（还原自 C_SIM529 主窗体的联动下拉）：
        ///   1. 外控 → SIM94：栈板号（PALLET_NO）、内控（INTERNAL_SR，老版本 SIM94 没有这列）、工令、机种；
        ///   2. 栈板 → SIM92：版本（PART_VER）；
        ///   3. 内控 → SIM53：工令 + GET_MO_MODEL_NO(工令) 反解机种（没有该函数就只取工令）；
        ///   4. 机种 → BMM04：品名规格（截断 30 字）；
        ///   5. 机种 → IVM81@BMRP2_DB.WORLD：客户别、产品别；
        ///   6. 工号 → HMM01：姓名；
        ///   7. 工令 → IVM540_ORT@BMRP2_DB：是不是 ORT 计划内的（SIM94_YN='Y'）；
        ///   8. SIM620：下一个序号（NVL(MAX(SEQ_NO),0)+1）。
        /// 周期周别（GET_WEEKS1）不在这里算：主程序自己按日期算，week 留空。
        /// 每一路都能查就查、查不到就跳过；只有 SIM621 之外的可选表才允许「留空 + warning」。
        /// </summary>
        internal Dictionary<string, object> Lookup(string barcode, string partNo, string empNo,
            string internalSrInput = "")
        {
            List<string> warnings = new List<string>();
            string palletNo = "";
            string internalSr = "";
            string moNo = "";
            string partVer = "";
            string partName = "";
            string custName = "";
            string prodType = "";
            string empName = "";
            bool ortPlanned = false;
            int seqNo = 0;
            string part = (partNo ?? "").Trim();
            string barc = (barcode ?? "").Trim();
            string emp = (empNo ?? "").Trim();

            // 1. 外控条码 → 栈板 / 内控 / 工令 / 机种（SELECT *，列名大小写不一致，按名字取）
            string sim94 = OptionalTable("SIM94", warnings);
            if (sim94 != null && barc.Length > 0)
            {
                try
                {
                    using (OracleCommand cmd = _owner.Connection.CreateCommand())
                    {
                        cmd.CommandText = "SELECT * FROM " + sim94 + " WHERE BAR_CODE = :barc";
                        _owner.SetLastSql(cmd.CommandText);
                        cmd.Parameters.Add("barc", OracleType.VarChar).Value = barc;
                        using (OracleDataReader reader = cmd.ExecuteReader())
                        {
                            // 同一个外控条码在 SIM94 里可能有多行：原生产记录（RW_YN='N'，MO 为 AH…）
                            // 与回线重工记录（RW_YN='Y'，MO 为 RTAH…，原工令放在 N_MO_NO）共用条码。
                            // 旧程式 CHKSIM94 用 UNION（会按 PALLET_NO 等列排序去重）取第一行，拿到的正是原生产
                            // 记录；这里不能无条件取 SELECT 返回的第一行（Oracle 可能先返回重工行），要显式按
                            // 原来的语义选：优先非重工行（RW_YN<>'Y' 且工令不是 RT 开头），同优先级再按
                            // PALLET_NO / SEQ_NO 升序（对应 UNION 的排序结果）。
                            bool hasRw = HasColumn(reader, "RW_YN");
                            bool hasSeq = HasColumn(reader, "SEQ_NO");
                            bool found = false;
                            bool bestRework = false;
                            string bestPallet = "";
                            string bestSeq = "";
                            bool firstRow = true;
                            bool missingInternalSr = false;
                            while (reader.Read())
                            {
                                string rowPallet = Cell(reader, "PALLET_NO");
                                string rowMo = Cell(reader, "MO_NO");
                                string rowPart = Cell(reader, "PART_NO");
                                string rowRw = hasRw ? Cell(reader, "RW_YN") : "";
                                bool rework = string.Equals(rowRw, "Y", StringComparison.OrdinalIgnoreCase)
                                              || rowMo.StartsWith("RT", StringComparison.OrdinalIgnoreCase);
                                bool better;
                                if (!found)
                                {
                                    better = true;
                                }
                                else if (rework != bestRework)
                                {
                                    better = !rework;
                                }
                                else
                                {
                                    int cmp = string.Compare(rowPallet, bestPallet, StringComparison.OrdinalIgnoreCase);
                                    if (cmp == 0 && hasSeq)
                                    {
                                        cmp = string.Compare(Cell(reader, "SEQ_NO"), bestSeq, StringComparison.OrdinalIgnoreCase);
                                    }
                                    better = cmp < 0;
                                }
                                if (firstRow)
                                {
                                    firstRow = false;
                                    missingInternalSr = !HasColumn(reader, "INTERNAL_SR");
                                }
                                if (better)
                                {
                                    found = true;
                                    bestRework = rework;
                                    bestPallet = rowPallet;
                                    bestSeq = hasSeq ? Cell(reader, "SEQ_NO") : "";
                                    palletNo = rowPallet;
                                    moNo = rowMo;
                                    if (part.Length == 0)
                                    {
                                        // 调用方没给机种时用 SIM94 带出来的（给了就以调用方为准）
                                        part = rowPart;
                                    }
                                    if (missingInternalSr)
                                    {
                                        internalSr = "";
                                    }
                                    else
                                    {
                                        internalSr = Cell(reader, "INTERNAL_SR");
                                    }
                                }
                            }
                            if (found && missingInternalSr)
                            {
                                Warn(warnings, "SIM94 没有 INTERNAL_SR 列，内控未带出");
                            }
                        }
                    }
                }
                catch (OracleException ex)
                {
                    Warn(warnings, "SIM94 查询失败：" + OraText(ex));
                }
            }

            // 旧程式也能直接按内控条码带出：没扫外控（或外控查不到内控）时用手填的内控。
            if (internalSr.Length == 0 && !string.IsNullOrWhiteSpace(internalSrInput))
            {
                internalSr = internalSrInput.Trim();
            }

            // 2. 栈板 → 版本（SIM92）
            string sim92 = OptionalTable("SIM92", warnings);
            if (sim92 != null && palletNo.Length > 0)
            {
                partVer = OptionalValue("SIM92", sim92, "SELECT PART_VER FROM {0} WHERE PALLET_NO = :k",
                    palletNo, warnings);
            }

            // 3. 内控 → 工令 + 机种（SIM53）。内控只从 SIM94 来：Lookup 没有单独的内控参数；
            //    第 1 步已经拿到工令和机种就不用再查一趟（老库一次往返不便宜）
            string sim53 = OptionalTable("SIM53", warnings);
            if (sim53 != null && internalSr.Length > 0 && (moNo.Length == 0 || part.Length == 0))
            {
                FillFromSim53(sim53, internalSr, warnings, ref moNo, ref part);
            }

            // 4. 机种 → 品名规格（BMM04，SUBSTRB 截前 30 字，与原程式一致）
            string bmm04 = OptionalTable("BMM04", warnings);
            if (bmm04 != null && part.Length > 0)
            {
                partName = OptionalValue("BMM04", bmm04,
                    @"SELECT SUBSTRB(RPAD(PART_DESCRP,20,' ')||' '||PART_SPEC,1,30) AS PART_NAME
                        FROM {0} WHERE PART_NO = :k",
                    part, warnings);
            }

            // 5. 机种 → 客户别 / 产品别（IVM81 在 BMRP2 那头，必须带链接名；链接不通只记 warning）
            if (part.Length > 0)
            {
                custName = Text(LinkedScalar("IVM81", LinkMrpWorld,
                    "SELECT END_CUST_SHNM FROM {0} WHERE PART_NO = :k", part, warnings));
                prodType = Text(LinkedScalar("IVM81", LinkMrpWorld,
                    "SELECT PROD_TYPE FROM {0} WHERE PART_NO = :k", part, warnings));
            }

            // 6. 工号 → 姓名（HMM01）
            string hmm01 = OptionalTable("HMM01", warnings);
            if (hmm01 != null && emp.Length > 0)
            {
                empName = OptionalValue("HMM01", hmm01, "SELECT EMP_CNAME FROM {0} WHERE EMP_NO = :k",
                    emp, warnings);
            }

            // 7. 这台工令在不在 ORT 计划内（IVM540_ORT 也在 BMRP2 那头）
            if (moNo.Length > 0)
            {
                object planned = LinkedScalar("IVM540_ORT", LinkMrp,
                    "SELECT COUNT(*) FROM {0} WHERE MO_NO = :k AND SIM94_YN = 'Y'", moNo, warnings);
                ortPlanned = ToInt(planned) > 0;
            }

            // 8. 下一个序号（SIM620）：逐笔新增时带 SEQ_NO，整批新增不带
            string sim620 = OptionalTable("SIM620", warnings);
            if (sim620 != null)
            {
                seqNo = ToInt(OptionalValue("SIM620", sim620, "SELECT NVL(MAX(SEQ_NO),0)+1 FROM {0}",
                    null, warnings));
            }

            return new Dictionary<string, object>
            {
                ["palletNo"] = palletNo,
                ["internalSr"] = internalSr,
                ["moNo"] = moNo,
                ["partNo"] = part,
                ["partVer"] = partVer,
                ["partName"] = partName,
                ["custName"] = custName,
                ["prodType"] = prodType,
                ["empName"] = empName,
                // 周期周别（GET_WEEKS1）留给主程序按日期自己算，这里不回
                ["week"] = "",
                ["seqNo"] = seqNo,
                ["ortPlanned"] = ortPlanned,
                ["warnings"] = warnings,
            };
        }

        /// <summary>
        /// 内控 → SIM53：老程式的 `select mo_no, GET_MO_MODEL_NO(mo_no) part_no from apitech.sim53
        /// where internal_sr=:internal_sr`。某些库上没有 GET_MO_MODEL_NO 函数（ORA-00904），
        /// 这时退回只取工令，机种留空。
        /// </summary>
        private void FillFromSim53(string table, string internalSr, List<string> warnings,
            ref string moNo, ref string part)
        {
            try
            {
                using (OracleCommand cmd = _owner.Connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT MO_NO, GET_MO_MODEL_NO(MO_NO) PART_NO FROM " + table
                                      + " WHERE INTERNAL_SR = :k";
                    _owner.SetLastSql(cmd.CommandText);
                    cmd.Parameters.Add("k", OracleType.VarChar).Value = internalSr;
                    using (OracleDataReader reader = cmd.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            if (moNo.Length == 0)
                            {
                                moNo = Cell(reader, 0);
                            }
                            if (part.Length == 0)
                            {
                                part = Cell(reader, 1);
                            }
                        }
                    }
                }
            }
            catch (OracleException ex) when (ex.Code == 904)
            {
                // ORA-00904 = 函数/列不存在：退回只取工令，机种留空（原程式换版本时也会碰到的写法）
                try
                {
                    using (OracleCommand cmd = _owner.Connection.CreateCommand())
                    {
                        cmd.CommandText = "SELECT MO_NO FROM " + table + " WHERE INTERNAL_SR = :k";
                        _owner.SetLastSql(cmd.CommandText);
                        cmd.Parameters.Add("k", OracleType.VarChar).Value = internalSr;
                        using (OracleDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read() && moNo.Length == 0)
                            {
                                moNo = Cell(reader, 0);
                            }
                        }
                    }
                }
                catch (OracleException inner)
                {
                    Warn(warnings, "SIM53 查询失败：" + OraText(inner));
                }
            }
            catch (OracleException ex)
            {
                Warn(warnings, "SIM53 查询失败：" + OraText(ex));
            }
        }

        /* ################################  SIM621 查询  ################################ */

        /// <summary>
        /// Test Report 窗口的查询（还原自 quSIM621 / TFORM2 的查詢栏）：
        /// 机种 / 测试项目 / 栈板 / 测试人员 都是 `NVL(列,' ') LIKE %值%`，开始时间落在 [dateFrom, dateTo]。
        /// 日期是字符串列的 yyyyMMdd，起止为空时用 '00000000'~'99999999' 表示不限。
        /// 额外取 a.ROWID AS ROWID_STR，后面上传回写、签核都靠它定位这一笔。
        /// </summary>
        internal List<Dictionary<string, object>> Query(string partNo, string testProject, string palletNo,
            string testUser, string dateFrom, string dateTo, int limit)
        {
            string table = _owner.ResolveTable("SIM621");
            string sql = @"SELECT * FROM (
                SELECT a.*, a.ROWID AS ROWID_STR FROM " + table + @" a
                 WHERE NVL(a.TEST_PROJECT,' ') LIKE :test_project
                   AND NVL(a.PART_NO,' ')     LIKE :part_no
                   AND NVL(a.PALLET_NO,' ')   LIKE :pallet_no
                   AND NVL(a.TEST_USER,' ')   LIKE :test_user
                   AND a.START_DATE BETWEEN :d1 AND :d2
                 ORDER BY a.START_DATE DESC, a.PALLET_NO) WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                cmd.Parameters.Add("test_project", OracleType.VarChar).Value = Like(testProject);
                cmd.Parameters.Add("part_no", OracleType.VarChar).Value = Like(partNo);
                cmd.Parameters.Add("pallet_no", OracleType.VarChar).Value = Like(palletNo);
                cmd.Parameters.Add("test_user", OracleType.VarChar).Value = Like(testUser);
                cmd.Parameters.Add("d1", OracleType.VarChar).Value =
                    string.IsNullOrWhiteSpace(dateFrom) ? "00000000" : dateFrom.Trim();
                cmd.Parameters.Add("d2", OracleType.VarChar).Value =
                    string.IsNullOrWhiteSpace(dateTo) ? "99999999" : dateTo.Trim();
                cmd.Parameters.Add("lim", OracleType.Int32).Value = Clamp(limit);
                return Read(cmd);
            }
        }

        /// <summary>
        /// 主窗口（TMASTERFM）的查询：機種名 / 工令 / 測試項目 / 測試人員 / 外控 / 內控 / 開始日期。
        /// 全部是 `NVL(列,' ') LIKE %值%`；日期是 yyyyMMdd 字符串区间。
        /// `uploadedOnly` 对应旧程式 `file_path is not null` 的过滤，可按需要开关。
        /// </summary>
        internal List<Dictionary<string, object>> QueryElab(string partNo, string moNo, string testProject,
            string testUser, string barCode, string internalSr, string dateFrom, string dateTo,
            bool uploadedOnly, int limit)
        {
            string table = _owner.ResolveTable("SIM621");
            string uploadedClause = uploadedOnly ? " AND a.FILE_PATH IS NOT NULL" : "";
            string sql = @"SELECT * FROM (
                SELECT a.*, a.ROWID AS ROWID_STR FROM " + table + @" a
                 WHERE NVL(a.PART_NO,' ')      LIKE :part_no
                   AND NVL(a.MO_NO,' ')        LIKE :mo_no
                   AND NVL(a.TEST_PROJECT,' ') LIKE :test_project
                   AND NVL(a.TEST_USER,' ')    LIKE :test_user
                   AND NVL(a.BAR_CODE,' ')     LIKE :bar_code
                   AND NVL(a.INTERNAL_SR,' ')  LIKE :internal_sr
                   AND a.START_DATE BETWEEN :d1 AND :d2" + uploadedClause + @"
                 ORDER BY a.START_DATE DESC, a.PALLET_NO) WHERE ROWNUM <= :lim";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = sql;
                _owner.SetLastSql(sql);
                cmd.Parameters.Add("part_no", OracleType.VarChar).Value = Like(partNo);
                cmd.Parameters.Add("mo_no", OracleType.VarChar).Value = Like(moNo);
                cmd.Parameters.Add("test_project", OracleType.VarChar).Value = Like(testProject);
                cmd.Parameters.Add("test_user", OracleType.VarChar).Value = Like(testUser);
                cmd.Parameters.Add("bar_code", OracleType.VarChar).Value = Like(barCode);
                cmd.Parameters.Add("internal_sr", OracleType.VarChar).Value = Like(internalSr);
                cmd.Parameters.Add("d1", OracleType.VarChar).Value =
                    string.IsNullOrWhiteSpace(dateFrom) ? "00000000" : dateFrom.Trim();
                cmd.Parameters.Add("d2", OracleType.VarChar).Value =
                    string.IsNullOrWhiteSpace(dateTo) ? "99999999" : dateTo.Trim();
                cmd.Parameters.Add("lim", OracleType.Int32).Value = Clamp(limit);
                return Read(cmd);
            }
        }

        /* ################################  SIM621 新增  ################################ */

        /// <summary>
        /// 新增一笔 SIM621（还原自 UpdateSQL.InsertSQL / insert_sim621）。
        /// 行里带了 seqNo 就是「逐笔新增」（列里含 SEQ_NO），没带就是「整批新增」（不指定序号）。
        /// 时间戳一律由库里 TO_CHAR(SYSDATE,...) 产生，与原程式口径一致（这两列是 CHAR，不是 DATE）。
        /// </summary>
        internal Dictionary<string, object> Insert(IDictionary<string, object> row)
        {
            string table = _owner.ResolveTable("SIM621");
            string partNo = Get(row, "partNo");
            string moNo = Get(row, "moNo");
            string seqText = Get(row, "seqNo");
            string internalSr = Get(row, "internalSr");
            string barCode = Get(row, "barCode");
            string facCode = Get(row, "facCode");
            string palletNo = Get(row, "palletNo");
            string divisionCode = Get(row, "divisionCode");
            string partVer = Get(row, "partVer");
            string updUser = Get(row, "updUser");
            string product = Get(row, "product");
            string testType = Get(row, "testType");
            string testProject = Get(row, "testProject");
            string dispose = Get(row, "dispose");
            string qty = Get(row, "qty");
            string status = Get(row, "status");
            string startDate = Get(row, "startDate");
            string dateCode = Get(row, "dateCode");
            string testUser = Get(row, "testUser");
            string partNameValue = Get(row, "partName");
            string custName = Get(row, "custName");
            string prodType = Get(row, "prodType");

            // 主程序没给更新人员时用当前登录账号（SAP和BAP 一贯口径，避免 UPD_USER 空着）。
            // SIM621.UPD_USER 是 VARCHAR2(8)：若送来的是登录显示名（可能十几个字节），
            // 不能直接截断成半个名字，先退到当前数据库登录账号（例如 APITECH），再退到 ASCII 前缀。
            updUser = FitUpdUser(updUser, _owner.CurrentUser);

            int seqNo = 0;
            bool hasSeq = seqText.Length > 0;
            if (hasSeq && !int.TryParse(seqText, out seqNo))
            {
                throw new BridgeException("invalid", "序号（SEQ_NO）必须是数字：" + seqText);
            }

            const string withSeq = @"INSERT INTO {0}(PART_NO, MO_NO, SEQ_NO, INTERNAL_SR, BAR_CODE, FAC_CODE, PALLET_NO, DIVISION_CODE, PART_VER,
                  UPD_USER, UPD_DATE, UPD_TIME, PRODUCT, TEST_TYPE, TEST_PROJECT, DISPOSE, QTY, STATUS, START_DATE, DATE_CODE,
                  TEST_USER, PART_NAME, CUST_NAME, PROD_TYPE)
                VALUES(:part_no, :mo_no, :seq_no, :internal_sr, :bar_code, :fac_code, :pallet_no, :division_code, :part_ver,
                  :upd_user, TO_CHAR(SYSDATE,'YYYYMMDD'), TO_CHAR(SYSDATE,'HH24:MI:SS'), :product, :test_type, :test_project,
                  :dispose, :qty, :status, :start_date, :date_code, :test_user, :part_name, :cust_name, :prod_type)";

            const string withoutSeq = @"INSERT INTO {0}(PART_NO, MO_NO, INTERNAL_SR, BAR_CODE, FAC_CODE, PALLET_NO, DIVISION_CODE, PART_VER,
                  UPD_USER, UPD_DATE, UPD_TIME, PRODUCT, TEST_TYPE, TEST_PROJECT, DISPOSE, QTY, STATUS, START_DATE, DATE_CODE,
                  TEST_USER, PART_NAME, CUST_NAME, PROD_TYPE)
                VALUES(:part_no, :mo_no, :internal_sr, :bar_code, :fac_code, :pallet_no, :division_code, :part_ver,
                  :upd_user, TO_CHAR(SYSDATE,'YYYYMMDD'), TO_CHAR(SYSDATE,'HH24:MI:SS'), :product, :test_type, :test_project,
                  :dispose, :qty, :status, :start_date, :date_code, :test_user, :part_name, :cust_name, :prod_type)";

            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = string.Format(hasSeq ? withSeq : withoutSeq, table);
                _owner.SetLastSql(cmd.CommandText);
                cmd.Parameters.Add("part_no", OracleType.VarChar).Value = Nullable(partNo, 30);
                cmd.Parameters.Add("mo_no", OracleType.VarChar).Value = Nullable(moNo, 30);
                if (hasSeq)
                {
                    cmd.Parameters.Add("seq_no", OracleType.Int32).Value = seqNo;
                }
                cmd.Parameters.Add("internal_sr", OracleType.VarChar).Value = Nullable(internalSr, 30);
                cmd.Parameters.Add("bar_code", OracleType.VarChar).Value = Nullable(barCode, 40);
                cmd.Parameters.Add("fac_code", OracleType.VarChar).Value = Nullable(facCode, 10);
                cmd.Parameters.Add("pallet_no", OracleType.VarChar).Value = Nullable(palletNo, 30);
                cmd.Parameters.Add("division_code", OracleType.VarChar).Value = Nullable(divisionCode, 10);
                cmd.Parameters.Add("part_ver", OracleType.VarChar).Value = Nullable(partVer, 10);
                cmd.Parameters.Add("upd_user", OracleType.VarChar).Value = Nullable(updUser, 8);
                cmd.Parameters.Add("product", OracleType.VarChar).Value = Nullable(product, 20);
                cmd.Parameters.Add("test_type", OracleType.VarChar).Value = Nullable(testType, 20);
                cmd.Parameters.Add("test_project", OracleType.VarChar).Value = Nullable(testProject, 30);
                cmd.Parameters.Add("dispose", OracleType.VarChar).Value = Nullable(dispose, 20);
                cmd.Parameters.Add("qty", OracleType.VarChar).Value = Nullable(qty, 20);
                cmd.Parameters.Add("status", OracleType.VarChar).Value = Nullable(status, 10);
                cmd.Parameters.Add("start_date", OracleType.VarChar).Value = Nullable(startDate, 8);
                cmd.Parameters.Add("date_code", OracleType.VarChar).Value = Nullable(dateCode, 8);
                cmd.Parameters.Add("test_user", OracleType.VarChar).Value = Nullable(testUser, 20);
                cmd.Parameters.Add("part_name", OracleType.VarChar).Value = Nullable(partNameValue, 60);
                cmd.Parameters.Add("cust_name", OracleType.VarChar).Value = Nullable(custName, 40);
                cmd.Parameters.Add("prod_type", OracleType.VarChar).Value = Nullable(prodType, 20);
                int affected = cmd.ExecuteNonQuery();
                if (affected <= 0)
                {
                    throw new BridgeException("notsaved",
                        "SIM621 新增没有写入任何数据（影响行数 0），请确认账号是否有 INSERT 权限");
                }
                return new Dictionary<string, object>
                {
                    // 整批新增时序号由库里/人工决定，这里回 0
                    ["seqNo"] = seqNo,
                    ["affected"] = affected,
                };
            }
        }

        /// <summary>
        /// 主窗口「修改」的写库语句（还原自 C_SIM529 的 UpdateSQL.ModifySQL）：
        /// 只改内控 / 外控 / 处置 / 数量 / 开始日期 / 周期 / 测试人员，其余列保持原值。
        /// 更新时间戳与更新人由库端/个人工号写入。
        /// </summary>
        internal int UpdateElab(string rowId, string internalSr, string barCode, string updUser,
            string dispose, string qty, string startDate, string dateCode, string testUser)
        {
            if (string.IsNullOrWhiteSpace(rowId))
            {
                throw new BridgeException("badarg", "缺少 ROWID，无法定位这笔记录");
            }
            string table = _owner.ResolveTable("SIM621");
            updUser = FitUpdUser(updUser, _owner.CurrentUser);
            const string sqlTemplate = @"UPDATE {0}
                   SET INTERNAL_SR=:internal_sr,
                       BAR_CODE=:bar_code,
                       UPD_USER=:upd_user,
                       UPD_DATE=TO_CHAR(SYSDATE,'YYYYMMDD'),
                       UPD_TIME=TO_CHAR(SYSDATE,'HH24:MI:SS'),
                       DISPOSE=:dispose,
                       QTY=:qty,
                       START_DATE=:start_date,
                       DATE_CODE=:date_code,
                       TEST_USER=:test_user
                 WHERE ROWID = CHARTOROWID(:rid)";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = string.Format(sqlTemplate, table);
                _owner.SetLastSql(cmd.CommandText);
                cmd.Parameters.Add("internal_sr", OracleType.VarChar).Value = Nullable(internalSr, 30);
                cmd.Parameters.Add("bar_code", OracleType.VarChar).Value = Nullable(barCode, 40);
                cmd.Parameters.Add("upd_user", OracleType.VarChar).Value = Nullable(updUser, 8);
                cmd.Parameters.Add("dispose", OracleType.VarChar).Value = Nullable(dispose, 20);
                cmd.Parameters.Add("qty", OracleType.VarChar).Value = Nullable(qty, 20);
                cmd.Parameters.Add("start_date", OracleType.VarChar).Value = Nullable(startDate, 8);
                cmd.Parameters.Add("date_code", OracleType.VarChar).Value = Nullable(dateCode, 8);
                cmd.Parameters.Add("test_user", OracleType.VarChar).Value = Nullable(testUser, 20);
                cmd.Parameters.Add("rid", OracleType.VarChar).Value = rowId.Trim();
                int affected = cmd.ExecuteNonQuery();
                if (affected <= 0)
                {
                    throw new BridgeException("notfound", "没有找到对应记录（ROWID 可能已变化，请重新查询）");
                }
                return affected;
            }
        }

        /// <summary>主窗口「删除」：按 ROWID 删除整笔 SIM621（还原自 UpdateSQL.DeleteSQL）。</summary>
        internal int DeleteElab(string rowId)
        {
            if (string.IsNullOrWhiteSpace(rowId))
            {
                throw new BridgeException("badarg", "缺少 ROWID，无法定位这笔记录");
            }
            string table = _owner.ResolveTable("SIM621");
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = "DELETE FROM " + table + " WHERE ROWID = CHARTOROWID(:rid)";
                _owner.SetLastSql(cmd.CommandText);
                cmd.Parameters.Add("rid", OracleType.VarChar).Value = rowId.Trim();
                int affected = cmd.ExecuteNonQuery();
                if (affected <= 0)
                {
                    throw new BridgeException("notfound", "没有找到对应记录（ROWID 可能已变化，请重新查询）");
                }
                return affected;
            }
        }

        /* ################################  报告上传回写 / 签核  ################################ */

        /// <summary>
        /// 报告上传后回写 SIM621（还原自 TFORM2 的 UpdateSQL.ModifySQL）：
        /// 文件名、版本、共享路径、上传人员、完成日期、测试结果。ROWID 原样从查询结果（ROWID_STR）带回来。
        /// </summary>
        internal int UpdateReport(string rowId, string fileName, string fileVer, string filePath,
            string uploadUser, string endDate, string result)
        {
            if (string.IsNullOrWhiteSpace(rowId))
            {
                throw new BridgeException("badarg", "缺少 ROWID，无法定位这笔记录");
            }
            string table = _owner.ResolveTable("SIM621");
            const string sqlTemplate = @"UPDATE {0} SET FILE_NAME=:file_name, FILE_VER=:file_ver, FILE_PATH=:file_path,
                  UPLOAD_USER=:upload_user, END_DATE=:end_date, RESULT=:result
                WHERE ROWID = CHARTOROWID(:rid)";
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandText = string.Format(sqlTemplate, table);
                _owner.SetLastSql(cmd.CommandText);
                cmd.Parameters.Add("file_name", OracleType.VarChar).Value = Nullable(fileName, 100);
                cmd.Parameters.Add("file_ver", OracleType.VarChar).Value = Nullable(fileVer, 20);
                // 共享路径可能很长，不截断：真超长就让它报 ORA-12899，比悄悄截断后打不开要好
                cmd.Parameters.Add("file_path", OracleType.VarChar).Value = Nullable(filePath);
                cmd.Parameters.Add("upload_user", OracleType.VarChar).Value = Nullable(uploadUser, 20);
                cmd.Parameters.Add("end_date", OracleType.VarChar).Value = Nullable(endDate, 8);
                cmd.Parameters.Add("result", OracleType.VarChar).Value = Nullable(result, 10);
                cmd.Parameters.Add("rid", OracleType.VarChar).Value = rowId.Trim();
                int affected = cmd.ExecuteNonQuery();
                if (affected <= 0)
                {
                    throw new BridgeException("notfound", "没有找到对应记录（ROWID 可能已变化，请重新查询）");
                }
                return affected;
            }
        }

        /// <summary>
        /// 呈核：调库里的 SEND_ORT_SIM621(:XROWID, :XPART_NO, :XPRODUCT, :XUPD_TIME)，
        /// 四个参数都是 VarChar / Input（原程式就是 TStoredProc + ftString/ptInput）。
        /// 过程体在库里看不到，按命名与入参看是「把这笔 ORT 上传结果同步给排程/看板」的钩子。
        /// 过程抛的原话（例如「該單據已簽核!」）不吞：OracleException 原样往上抛，
        /// 由 Program.cs 统一翻成 {ok:false, code:"sql", message:"ORA-…原话"} 交给主程序显示。
        /// </summary>
        internal void SignOff(string rowId, string partNo, string product, string updTime)
        {
            if (string.IsNullOrWhiteSpace(rowId))
            {
                throw new BridgeException("badarg", "缺少 ROWID，无法签核这笔记录");
            }
            string time = string.IsNullOrWhiteSpace(updTime)
                ? DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture)
                : updTime.Trim();
            using (OracleCommand cmd = _owner.Connection.CreateCommand())
            {
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.CommandText = "SEND_ORT_SIM621";
                _owner.SetLastSql("CALL SEND_ORT_SIM621(XROWID, XPART_NO, XPRODUCT, XUPD_TIME)");
                OracleParameter rid = cmd.Parameters.Add("XROWID", OracleType.VarChar);
                rid.Direction = ParameterDirection.Input;
                rid.Value = rowId.Trim();
                OracleParameter part = cmd.Parameters.Add("XPART_NO", OracleType.VarChar);
                part.Direction = ParameterDirection.Input;
                part.Value = Nullable(partNo, 30);
                OracleParameter prod = cmd.Parameters.Add("XPRODUCT", OracleType.VarChar);
                prod.Direction = ParameterDirection.Input;
                prod.Value = Nullable(product);
                OracleParameter upd = cmd.Parameters.Add("XUPD_TIME", OracleType.VarChar);
                upd.Direction = ParameterDirection.Input;
                upd.Value = time;
                cmd.ExecuteNonQuery();
            }
        }

        /* ################################  表名解析（可选项降级）  ################################ */

        /// <summary>
        /// 可选表：解析不到（表不存在 / 当前账号没权限）时返回 null 并记一条 warning，不抛。
        /// 用到的可选表：SIM94/SIM92/SIM53/BMM04/HMM01/SIM620/IVM540_ORT/IVM81。
        /// SIM621 是主表，必须用 _owner.ResolveTable 直接解析（失败会抛 notable）。
        /// </summary>
        private string OptionalTable(string logical, List<string> warnings)
        {
            try
            {
                return _owner.ResolveTable(logical);
            }
            catch (BridgeException)
            {
                Warn(warnings, logical + " 表不可访问，相关字段未带出");
                return null;
            }
        }

        /// <summary>链接表的候选写法：解析结果 + 链接名、裸名 + 链接名、APITECH.裸名 + 链接名</summary>
        private List<string> LinkedTables(string logical, string link)
        {
            List<string> list = new List<string>();
            try
            {
                list.Add(_owner.ResolveTable(logical) + link);
            }
            catch (BridgeException)
            {
                // 本地解析不到（BMRP2 的表常常只存在于链接那头），下面直接试带链接名的写法
            }
            catch (OracleException)
            {
                // 解析时的探测查询本身失败（链接没建），同样退回下面的候选
            }
            string[] fallback = { logical + link, "APITECH." + logical + link };
            foreach (string name in fallback)
            {
                if (!list.Contains(name))
                {
                    list.Add(name);
                }
            }
            return list;
        }

        /// <summary>
        /// 链接表上的单值查询：模板里的 {0} 是表名，:k 是唯一的输入参数。
        /// 逐个候选试，全都不通就记一条 warning 返回 null —— 绝不抛（这些只是辅助字段）。
        /// </summary>
        private object LinkedScalar(string logical, string link, string sqlTemplate, string keyValue,
            List<string> warnings)
        {
            string failed = "";
            foreach (string table in LinkedTables(logical, link))
            {
                try
                {
                    using (OracleCommand cmd = _owner.Connection.CreateCommand())
                    {
                        cmd.CommandText = string.Format(sqlTemplate, table);
                        _owner.SetLastSql(cmd.CommandText);
                        if (keyValue != null)
                        {
                            cmd.Parameters.Add("k", OracleType.VarChar).Value = keyValue.Trim();
                        }
                        return cmd.ExecuteScalar();
                    }
                }
                catch (OracleException ex)
                {
                    failed = OraText(ex);
                }
            }
            Warn(warnings, logical + " 表不可访问，相关字段未带出"
                            + (failed.Length == 0 ? "" : "（" + failed + "）"));
            return null;
        }

        /// <summary>
        /// 可选表上按单键（:k）取一个值。表/列出问题时只记 warning 并返回空串。
        /// keyValue 传 null 表示模板里不带 :k（如聚合查询）。
        /// </summary>
        private string OptionalValue(string logical, string table, string sqlTemplate, string keyValue,
            List<string> warnings)
        {
            try
            {
                using (OracleCommand cmd = _owner.Connection.CreateCommand())
                {
                    cmd.CommandText = string.Format(sqlTemplate, table);
                    _owner.SetLastSql(cmd.CommandText);
                    if (keyValue != null)
                    {
                        cmd.Parameters.Add("k", OracleType.VarChar).Value = keyValue.Trim();
                    }
                    return Text(cmd.ExecuteScalar());
                }
            }
            catch (OracleException ex)
            {
                Warn(warnings, logical + " 查询失败：" + OraText(ex));
                return "";
            }
        }

        /* ################################  小工具  ################################ */

        /// <summary>往 warnings 里加一句（同一条只留一次）</summary>
        private static void Warn(List<string> warnings, string text)
        {
            if (!string.IsNullOrEmpty(text) && !warnings.Contains(text))
            {
                warnings.Add(text);
            }
        }

        /// <summary>Oracle 错误压成一行（写进 warnings / 提示窗时好用）</summary>
        private static string OraText(OracleException ex)
        {
            return (ex.Message ?? "").Replace("\r", " ").Replace("\n", " ").Trim();
        }

        /// <summary>执行结果转字符串（DBNull / null → 空串）</summary>
        private static string Text(object value)
        {
            if (value == null || value == DBNull.Value)
            {
                return "";
            }
            return (Convert.ToString(value, CultureInfo.InvariantCulture) ?? "").Trim();
        }

        /// <summary>执行结果转整数（COUNT / 序号用，DBNull、非数字都按 0）</summary>
        private static int ToInt(object value)
        {
            if (value == null || value == DBNull.Value)
            {
                return 0;
            }
            string text = value as string ?? Convert.ToString(value, CultureInfo.InvariantCulture);
            if (string.IsNullOrWhiteSpace(text))
            {
                return 0;
            }
            if (decimal.TryParse(text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out decimal number))
            {
                return (int)number;
            }
            return 0;
        }

        /// <summary>从 row 字典里取值（键名不区分大小写；缺失 / null 都返回空串）</summary>
        private static string Get(IDictionary<string, object> row, string key)
        {
            if (row == null)
            {
                return "";
            }
            foreach (KeyValuePair<string, object> pair in row)
            {
                if (string.Equals(pair.Key, key, StringComparison.OrdinalIgnoreCase))
                {
                    if (pair.Value == null || pair.Value == DBNull.Value)
                    {
                        return "";
                    }
                    return (Convert.ToString(pair.Value, CultureInfo.InvariantCulture) ?? "").Trim();
                }
            }
            return "";
        }

        /// <summary>空串 → DBNull（Oracle 里空串就是 NULL，这里显式一点更清楚）</summary>
        private static object Nullable(string value)
        {
            return string.IsNullOrEmpty(value) ? (object)DBNull.Value : value;
        }

        /// <summary>空串 → DBNull，超长按 SAP和BAP 字段宽度截断（避免 ORA-12899）</summary>
        private static object Nullable(string value, int maxLength)
        {
            if (string.IsNullOrEmpty(value))
            {
                return DBNull.Value;
            }
            return value.Length > maxLength ? value.Substring(0, maxLength) : value;
        }

        /// <summary>
        /// SIM621.UPD_USER 只能放 8 个字节（例如个人工号 22400616）。
        /// 优先保留主程序送来的、符合 8 个 ASCII 字符以内的值；不合规（例如门户登录显示名）时先退回数据库登录账号
        /// （共用账号 APITECH），仍不合规才取原值的 ASCII 前缀，避免 ORA-12899 或把中文截成乱码。
        /// </summary>
        private static string FitUpdUser(string value, string fallback)
        {
            string text = (value ?? "").Trim();
            if (FitsUpdUser(text))
            {
                return text;
            }
            string dbUser = (fallback ?? "").Trim();
            if (FitsUpdUser(dbUser))
            {
                return dbUser;
            }
            char[] buffer = new char[8];
            int count = 0;
            foreach (char c in text)
            {
                if (c > 127 || count >= buffer.Length)
                {
                    break;
                }
                buffer[count++] = c;
            }
            if (count > 0)
            {
                return new string(buffer, 0, count);
            }
            return "";
        }

        private static bool FitsUpdUser(string value)
        {
            if (string.IsNullOrEmpty(value) || value.Length > 8)
            {
                return false;
            }
            foreach (char c in value)
            {
                if (c > 127)
                {
                    return false;
                }
            }
            return true;
        }

        /// <summary>模糊查询一律 %值%</summary>
        private static string Like(string text)
        {
            return "%" + (text ?? "").Trim() + "%";
        }

        /// <summary>条数上限：默认 300，最多 3000（老库别让人一把捞穿）</summary>
        private static int Clamp(int limit)
        {
            int value = limit <= 0 ? 300 : limit;
            return Math.Min(value, 3000);
        }

        /// <summary>SELECT * 里有没有这一列（SIM94 老版本没有 INTERNAL_SR）</summary>
        private static bool HasColumn(OracleDataReader reader, string name)
        {
            for (int i = 0; i < reader.FieldCount; i++)
            {
                if (string.Equals(reader.GetName(i), name, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>按列名不区分大小写取单元格（SELECT * 拿到的列名大小写看库，不能写死）</summary>
        private static string Cell(OracleDataReader reader, string name)
        {
            for (int i = 0; i < reader.FieldCount; i++)
            {
                if (string.Equals(reader.GetName(i), name, StringComparison.OrdinalIgnoreCase))
                {
                    return Cell(reader, i);
                }
            }
            return "";
        }

        /// <summary>按列序号取单元格（数字列按 0.#### 收敛，和 Sim44Repository 的写法一致）</summary>
        private static string Cell(OracleDataReader reader, int index)
        {
            if (reader.IsDBNull(index))
            {
                return "";
            }
            object value = reader.GetValue(index);
            if (value is double || value is decimal || value is float)
            {
                return Convert.ToDouble(value, CultureInfo.InvariantCulture)
                    .ToString("0.####", CultureInfo.InvariantCulture);
            }
            return (Convert.ToString(value, CultureInfo.InvariantCulture) ?? "").Trim();
        }

        /// <summary>整表读成「列名 → 值」的扁平字典（列名保持 Oracle 原样，含 ROWID_STR）</summary>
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
