using Newtonsoft.Json.Linq;
using NLog;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;

namespace ORT一键报告.Services.Sap
{
    /// <summary>
    /// SIM44（SAP和BAP 回线工令）服务：统一管理「登录态 + 连接设置 + 凭据」，
    /// 界面只跟这一层打交道，不直接碰桥接进程。
    /// 登录态是进程级的（程序开着就一直有效），密码按用户意愿加密存本机。
    /// </summary>
    public sealed class SapService : IDisposable
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapBridgeClient _client = new();
        private readonly object _gate = new();

        /// <summary>当前是否已登录数据库</summary>
        public bool IsLoggedIn => !string.IsNullOrEmpty(_client.CurrentUser);

        /// <summary>
        /// 当前连库账号：管理员配置的读写共用账号（登录成功后）。
        /// 只用于显示连的是谁，业务审计请用 <see cref="IdentityUser"/>。
        /// </summary>
        public string CurrentUser => _client.CurrentUser;

        /// <summary>
        /// 登录者的身份账号（个人工号，用来验证"你是谁"）。
        /// 数据库连接随后会切换成管理员配置的共用账号，但 UPD_USER 一类字段必须写个人工号。
        /// </summary>
        public string IdentityUser { get; private set; } = "";

        /// <summary>当前实际连的数据源（SAP=BSFC / BAP=BMRP2，用于界面显示）</summary>
        public string CurrentSource => _client.CurrentSource;

        /// <summary>
        /// 管理员配置「读写共用账号」：个人账号只验证身份，查表/写表用它。
        /// 写入程序的共享数据库，所有连同一个数据文件夹的电脑下次登录/切库时生效。
        /// 非管理员（未提升权限）调用会抛 <see cref="UnauthorizedAccessException"/>。
        /// </summary>
        public void SaveBusinessCredential(string businessUser, string plainPassword)
        {
            SapAdminCredentialStore.Save(businessUser, plainPassword);
        }

        /// <summary>
        /// 用管理员配置的共用账号，分别登录默认库和月排程库做验证（不改动当前会话）。
        /// 成功时 message 返回验证通过的库清单；失败时返回各库的错误原因。
        /// </summary>
        public (bool ok, string message) TestBusinessCredential()
        {
            SapAdminCredential admin = SapAdminCredentialStore.Read();
            string businessUser = admin?.BusinessUser;
            if (string.IsNullOrWhiteSpace(businessUser))
            {
                return (false, "管理员尚未配置 SAP和BAP 读写共用账号。");
            }
            string businessPassword = SapAdminCredentialStore.DecryptPassword(admin.BusinessPasswordEnc);
            if (string.IsNullOrEmpty(businessPassword))
            {
                return (false, $"共用账号 {businessUser} 的密码解不出来，请管理员重新填写。");
            }
            SapSettings settings = ReadSettings();
            List<string> sources = new();
            void AddSource(string value)
            {
                value = (value ?? "").Trim();
                if (!string.IsNullOrEmpty(value)
                    && !sources.Exists(s => string.Equals(s, value, StringComparison.OrdinalIgnoreCase)))
                {
                    sources.Add(value);
                }
            }
            AddSource(settings.DataSource);
            AddSource(settings.DataSourceFor(SapSettings.ScheduleDomain));
            List<string> verified = new();
            List<string> failures = new();
            foreach (string source in sources)
            {
                try
                {
                    using SapBridgeClient client = new();
                    _ = client.Login(businessUser, businessPassword, source, settings.Table, 20000);
                    verified.Add(source);
                }
                catch (Exception ex)
                {
                    _logger.Warn($"共用账号 {businessUser} 在 {source} 验证失败：{ex.Message}");
                    failures.Add($"{source}：{ex.Message}");
                }
            }
            return failures.Count > 0
                ? (false, string.Join("；", failures))
                : (true, string.Join("、", verified));
        }

        /// <summary>
        /// 用管理员配置的读写共用账号顶替当前连接。未配置/解不开/登录失败都返回明确原因，
        /// 由 <see cref="Login"/> 把我方会话整体退出，避免把共用账号的错误误报成个人密码错误。
        /// </summary>
        private (bool ok, string message) SwitchToSharedAccount(SapAdminCredential admin, SapSettings settings,
            string dataSource)
        {
            string businessUser = admin?.BusinessUser?.Trim();
            if (string.IsNullOrWhiteSpace(businessUser))
            {
                return (false, "管理员尚未配置 SAP和BAP 读写共用账号，请联系管理员在「连接设置 → 管理员配置共用账号」中设置。");
            }
            string businessPassword = SapAdminCredentialStore.DecryptPassword(admin.BusinessPasswordEnc);
            if (string.IsNullOrEmpty(businessPassword))
            {
                return (false, $"共用账号 {businessUser} 的密码无法解密（配置损坏），请管理员重新配置。");
            }
            try
            {
                _ = _client.Login(businessUser, businessPassword, dataSource, settings.Table);
                return (true, "");
            }
            catch (SapException ex)
            {
                _logger.Warn($"共用账号 {businessUser} 登录失败（{ex.Code}）：{ex.Message}");
                return (false, $"管理员配置的共用账号 {businessUser} 登录失败：{ex.Message}");
            }
        }

        /// <summary>上次登录的警告（登录成功但表访问不到等），空表示正常</summary>
        public string LastLoginWarning { get; private set; } = "";

        /// <summary>桥接程序路径（诊断用）</summary>
        public string BridgePath => _client.BridgePath;

        /// <summary>读取本机连接设置（读不到用默认值）</summary>
        public static SapSettings ReadSettings()
        {
            try
            {
                return LocalSettingsStore.Read()?.Sim44 ?? new SapSettings();
            }
            catch
            {
                return new SapSettings();
            }
        }

        /// <summary>保存本机连接设置（只动 Sim44 这一段）</summary>
        public static void SaveSettings(Action<SapSettings> change)
        {
            LocalSettingsStore.Update(s =>
            {
                s.Sim44 ??= new SapSettings();
                change?.Invoke(s.Sim44);
            });
        }

        /// <summary>环境自检：桥接程序在不在、32 位 Oracle 客户端能不能加载</summary>
        public (bool ok, string message) SelfTest()
        {
            return _client.SelfTest();
        }

        /* ###############################  登录  ################################ */

        /// <summary>
        /// 登录结果分类，界面据此决定提示什么。
        /// </summary>
        public enum LoginOutcome
        {
            /// <summary>成功</summary>
            Success,
            /// <summary>账号或密码不对</summary>
            BadCredential,
            /// <summary>密码已过期，必须先在 SAP和BAP/数据库那边改</summary>
            PasswordExpired,
            /// <summary>连不上数据库（不在内网 / 服务未开）</summary>
            Network,
            /// <summary>环境问题（缺桥接程序、缺 Oracle 客户端）</summary>
            Environment,
            /// <summary>登录成功，但这个账号访问不到 SIM44 表（缺授权/同义词）</summary>
            NoTable,
            /// <summary>个人身份验证通过，但管理员尚未配置读写共用账号</summary>
            SharedAccountMissing,
            /// <summary>个人身份验证通过，但管理员配置的共用账号登录失败</summary>
            SharedAccountFailed,
            /// <summary>其它错误</summary>
            Other,
        }

        /// <summary>
        /// 用「个人账号 + 明文密码」验证身份；随后切到管理员配置的读写共用账号执行查表/写表。
        /// remember 为 true 时把个人密码 DPAPI 加密存到本机。
        /// <paramref name="dataSourceOverride"/> 非空时连这个库（SAP=BSFC / BAP=BMRP2 用），否则用设置里的默认库。
        /// </summary>
        public (LoginOutcome outcome, string user, string message) Login(string user, string password, bool remember,
            string dataSourceOverride = null)
        {
            lock (_gate)
            {
                SapSettings settings = ReadSettings();
                string dataSource = string.IsNullOrWhiteSpace(dataSourceOverride)
                    ? settings.DataSource
                    : dataSourceOverride.Trim();
                LastLoginWarning = "";
                try
                {
                    string actual = _client.Login(user, password, dataSource, settings.Table);
                    DateTime now = DateTime.Now;
                    SapCredential existing = SapCredentialStore.Read();
                    bool sameUser = existing != null &&
                                    string.Equals(existing.Username, actual, StringComparison.OrdinalIgnoreCase);
                    if (remember)
                    {
                        // 换了账号就重新算有效期起点（新账号的密码周期未知，按今天算）
                        DateTime? changedAt = sameUser ? existing.LastChangedAt : now;
                        SapCredentialStore.Save(actual, password, changedAt, now);
                        SaveSettings(s => { s.LastUser = actual; });
                    }
                    else if (sameUser)
                    {
                        SapCredentialStore.Touch(actual, now);
                    }
                    IdentityUser = actual;
                    // 第 2 步：换成管理员配置的读写共用账号。个人账号只用 CONNECT 权限验证身份，
                    // 不需要任何表权限；数据访问全部由共用账号完成。
                    SapAdminCredential admin = SapAdminCredentialStore.Read();
                    if (admin == null || string.IsNullOrWhiteSpace(admin.BusinessUser))
                    {
                        string missing = "管理员尚未配置 SAP和BAP 读写共用账号，请联系管理员在「连接设置 → 管理员配置共用账号」中设置。";
                        _logger.Warn($"SAP和BAP 个人身份验证成功（{actual}），但{missing}");
                        _client.Logout();
                        IdentityUser = "";
                        return (LoginOutcome.SharedAccountMissing, actual, missing);
                    }
                    (bool sharedOk, string sharedMessage) = SwitchToSharedAccount(admin, settings, dataSource);
                    if (!sharedOk)
                    {
                        _logger.Warn($"SAP和BAP 个人身份验证成功（{actual}），但共用账号切换失败：{sharedMessage}");
                        _client.Logout();
                        IdentityUser = "";
                        return (LoginOutcome.SharedAccountFailed, actual, sharedMessage);
                    }
                    LastLoginWarning = _client.LastLoginWarning ?? "";
                    _logger.Info($"SAP和BAP 登录成功：身份 {actual} @ {dataSource}"
                                 + $"／共用账号 {_client.CurrentUser}"
                                 + (string.IsNullOrWhiteSpace(_client.LastLoginDiagnostics)
                                     ? ""
                                     : "（表解析：" + _client.LastLoginDiagnostics + "）")
                                 + (string.IsNullOrWhiteSpace(LastLoginWarning)
                                     ? ""
                                     : "｜警告：" + LastLoginWarning));
                    // 登录算成功；表访问不到的情况放在 message 里，界面当警告显示而不是当成登录失败
                    return (LoginOutcome.Success, actual, LastLoginWarning);
                }
                catch (SapException ex)
                {
                    _logger.Warn($"SIM44 登录失败（{ex.Code}）：{ex.Message}"
                                 + (string.IsNullOrWhiteSpace(ex.Detail) ? "" : "｜SQL：" + ex.Detail));
                    LoginOutcome outcome = ex.Code switch
                    {
                        "auth" => LoginOutcome.BadCredential,
                        "expired" => LoginOutcome.PasswordExpired,
                        "net" => LoginOutcome.Network,
                        "notable" => LoginOutcome.NoTable,
                        "nobridge" or "crashed" or "badreply" => LoginOutcome.Environment,
                        _ => LoginOutcome.Other,
                    };
                    _client.Logout();
                    IdentityUser = "";
                    LastLoginWarning = "";
                    return (outcome, "", ex.Message);
                }
                catch (Exception ex)
                {
                    _logger.Error(ex, "SIM44 登录异常");
                    _client.Logout();
                    IdentityUser = "";
                    LastLoginWarning = "";
                    return (LoginOutcome.Other, "", ex.Message);
                }
            }
        }

        /// <summary>
        /// 用本机保存的凭据自动登录。没有凭据 / 解不开密码时返回 false（调用方再弹登录框）。
        /// </summary>
        public bool TryAutoLogin(out string message)
        {
            message = "";
            SapCredential cred = SapCredentialStore.Read();
            if (cred == null || string.IsNullOrWhiteSpace(cred.Username))
            {
                return false;
            }
            string password = SapCredentialStore.DecryptPassword(cred.PasswordEnc);
            if (password == null)
            {
                message = "本机保存的密码已无法解密（可能换了电脑或 Windows 账号）";
                return false;
            }
            (LoginOutcome outcome, _, string error) = Login(cred.Username, password, remember: true);
            if (outcome == LoginOutcome.Success)
            {
                return true;
            }
            message = error;
            return false;
        }

        /// <summary>退出登录（清连接，不清本机凭据）</summary>
        public void Logout()
        {
            lock (_gate)
            {
                _client.Logout();
                IdentityUser = "";
                LastLoginWarning = "";
            }
        }

        /// <summary>本机凭据状态（用户名 / 上次改密 / 剩余天数）</summary>
        public SapCredentialStatus GetCredentialStatus()
        {
            SapCredential cred = SapCredentialStore.Read();
            SapSettings settings = ReadSettings();
            int? daysLeft = SapCredentialStore.DaysUntilExpiry(cred?.LastChangedAt);
            return new SapCredentialStatus
            {
                HasCredential = cred != null && !string.IsNullOrWhiteSpace(cred.Username),
                User = cred?.Username ?? settings.LastUser ?? "",
                LastChangedAt = cred?.LastChangedAt,
                LastLoginAt = cred?.LastLoginAt,
                DaysLeft = daysLeft,
                HasSavedPassword = cred != null && !string.IsNullOrWhiteSpace(cred.PasswordEnc),
            };
        }

        /// <summary>忘记密码时清掉本机凭据</summary>
        public void ForgetCredential()
        {
            lock (_gate)
            {
                _client.Logout();
            }
            SapCredentialStore.Clear();
        }

        /* ###############################  数据操作  ################################ */

        /// <summary>
        /// 查询 SIM44。未登录时抛 <see cref="SapException"/>（Code=nologin）。
        /// </summary>
        public JArray Query(string moNo, string partNo, string lineName, DateTime? dateFrom, DateTime? dateTo,
            int limit = 200)
        {
            RequireLogin();
            return _client.Query(moNo, partNo, lineName,
                dateFrom?.ToString("yyyy/MM/dd") ?? "", dateTo?.ToString("yyyy/MM/dd") ?? "", limit);
        }

        /// <summary>按工令取现有记录（用于判断「新增/修改」与查重）</summary>
        public JArray GetByMoNo(string moNo)
        {
            RequireLogin();
            return _client.GetByMoNo(moNo);
        }

        /// <summary>新增一笔工令</summary>
        public int Insert(Sim44Row row)
        {
            RequireLogin();
            return _client.Insert(row.ToJson());
        }

        /// <summary>修改一笔工令（按工令定位）</summary>
        public int Update(Sim44Row row)
        {
            RequireLogin();
            return _client.Update(row.ToJson());
        }

        /// <summary>机种名/料号查 BMM04</summary>
        public JArray LookupPart(string text, int limit = 50)
        {
            RequireLogin();
            return _client.LookupPart(text, limit);
        }

        /// <summary>线别查 SIM11</summary>
        public JArray LookupLine(string text, int limit = 50)
        {
            RequireLogin();
            return _client.LookupLine(text, limit);
        }

        /* ###############################  ORT 测试记录 / 报告上传（SIM621）  ################################ */

        /// <summary>
        /// 按外控条码带出栈板号(ORT_NO)/内控、按机种带出版本/品名规格/客户别/产品别、按工号带姓名，
        /// 并判断工令是否在 ORT 排程内、取下一个序号。口令与原程式一致（见 docs/legacy-sql/C_SIM529.txt）。
        /// 表不可访问时对应字段留空，原因放进 <see cref="OrtLookupResult.Warnings"/>。
        /// </summary>
        public OrtLookupResult LookupOrt(string barcode, string partNo, string empNo, string internalSr = null,
            string expectedMo = null)
        {
            RequireLogin();
            JObject row = _client.OrtLookup(barcode ?? "", partNo ?? "", empNo ?? "", internalSr ?? "", expectedMo ?? "");
            var result = new OrtLookupResult
            {
                PalletNo = JsonText(row, "palletNo"),
                InternalSr = JsonText(row, "internalSr"),
                MoNo = JsonText(row, "moNo"),
                PartNo = JsonText(row, "partNo"),
                PartVer = JsonText(row, "partVer"),
                PartName = JsonText(row, "partName"),
                CustName = JsonText(row, "custName"),
                ProdType = JsonText(row, "prodType"),
                EmpName = JsonText(row, "empName"),
                Week = JsonText(row, "week"),
                SeqNo = int.TryParse(JsonText(row, "seqNo"), out int seq) ? seq : 0,
                OrtPlanned = string.Equals(JsonText(row, "ortPlanned"), "true", StringComparison.OrdinalIgnoreCase),
                ExpectedMoMatched = !string.Equals(JsonText(row, "expectedMoMatched"), "false",
                    StringComparison.OrdinalIgnoreCase),
                CandidateAmbiguous = string.Equals(JsonText(row, "candidateAmbiguous"), "true",
                    StringComparison.OrdinalIgnoreCase)
            };
            foreach (JToken warning in row?["warnings"] as JArray ?? new JArray())
            {
                result.Warnings.Add(warning.ToString());
            }
            foreach (JToken item in row?["candidates"] as JArray ?? new JArray())
            {
                if (item is JObject candidate)
                {
                    result.Candidates.Add(new OrtLookupCandidate
                    {
                        MoNo = JsonText(candidate, "moNo"),
                        PalletNo = JsonText(candidate, "palletNo"),
                        InternalSr = JsonText(candidate, "internalSr"),
                        PartNo = JsonText(candidate, "partNo"),
                        RwYn = JsonText(candidate, "rwYn"),
                        SeqNo = JsonText(candidate, "seqNo"),
                    });
                }
            }
            return result;
        }

        /// <summary>
        /// 查询 SIM621 测试记录（报告上传窗口用）：机种 / 测试项目 / 栈板号(ORT_NO) / 测试人员 / 开始日期区间。
        /// ORT_NO 就是 PALLET_NO，与老程式 TFORM2 的查询一致。
        /// </summary>
        public List<OrtReportRecord> QueryOrtRecords(string partNo, string testProject, string palletNo,
            string testUser, string dateFrom, string dateTo, int limit = 300)
        {
            RequireLogin();
            JArray rows = _client.OrtQuery(partNo ?? "", testProject ?? "", palletNo ?? "", testUser ?? "",
                dateFrom ?? "", dateTo ?? "", limit);
            var list = new List<OrtReportRecord>();
            foreach (JToken token in rows ?? new JArray())
            {
                if (token is not JObject item)
                {
                    continue;
                }
                list.Add(ToOrtReportRecord(item));
            }
            return list;
        }

        /// <summary>
        /// 主窗口（TMASTERFM）的多条件查询：机种 / 工令 / 测试项目 / 测试人员 / 外控 / 内控 / 开始日期区间。
        /// 行里带 ROWID_STR，可直接用于主窗口修改、删除。
        /// </summary>
        public List<OrtReportRecord> QueryElabRecords(string partNo, string moNo, string testProject,
            string testUser, string barCode, string internalSr, string dateFrom, string dateTo,
            bool uploadedOnly = false, int limit = 1000)
        {
            RequireLogin();
            JArray rows = _client.ElabQuery(partNo ?? "", moNo ?? "", testProject ?? "", testUser ?? "",
                barCode ?? "", internalSr ?? "", dateFrom ?? "", dateTo ?? "", uploadedOnly, limit);
            var list = new List<OrtReportRecord>();
            foreach (JToken token in rows ?? new JArray())
            {
                if (token is JObject item)
                {
                    list.Add(ToOrtReportRecord(item));
                }
            }
            return list;
        }

        private static OrtReportRecord ToOrtReportRecord(JObject item)
        {
            return new OrtReportRecord
            {
                RowId = JsonText(item, "ROWID_STR"),
                SeqNo = JsonText(item, "SEQ_NO"),
                PalletNo = JsonText(item, "PALLET_NO"),
                FacCode = JsonText(item, "FAC_CODE"),
                DivisionCode = JsonText(item, "DIVISION_CODE"),
                PartNo = JsonText(item, "PART_NO"),
                MoNo = JsonText(item, "MO_NO"),
                BarCode = JsonText(item, "BAR_CODE"),
                InternalSr = JsonText(item, "INTERNAL_SR"),
                PartVer = JsonText(item, "PART_VER"),
                Product = JsonText(item, "PRODUCT"),
                TestType = JsonText(item, "TEST_TYPE"),
                TestProject = JsonText(item, "TEST_PROJECT"),
                TestUser = JsonText(item, "TEST_USER"),
                Qty = JsonText(item, "QTY"),
                StartDate = JsonText(item, "START_DATE"),
                DateCode = JsonText(item, "DATE_CODE"),
                Dispose = JsonText(item, "DISPOSE"),
                Result = JsonText(item, "RESULT"),
                FileName = JsonText(item, "FILE_NAME"),
                FileVer = JsonText(item, "FILE_VER"),
                FilePath = JsonText(item, "FILE_PATH"),
                UploadUser = JsonText(item, "UPLOAD_USER"),
                EndDate = JsonText(item, "END_DATE"),
                Status = JsonText(item, "STATUS"),
                UpdUser = JsonText(item, "UPD_USER"),
                UpdDate = JsonText(item, "UPD_DATE"),
                UpdTime = JsonText(item, "UPD_TIME"),
                PartName = JsonText(item, "PART_NAME"),
                CustName = JsonText(item, "CUST_NAME"),
                ProdType = JsonText(item, "PROD_TYPE")
            };
        }

        /// <summary>新增一笔 SIM621（登记测试记录）；返回影响行数，序号从桥接带回</summary>
        public int InsertOrtRecord(OrtRecordRequest request, out int seqNo)
        {
            RequireLogin();
            if (request == null)
            {
                throw new SapException("badarg", "没有要登记的内容");
            }
            var row = new JObject
            {
                ["partNo"] = request.PartNo,
                ["moNo"] = request.MoNo,
                ["seqNo"] = request.SeqNo,
                ["internalSr"] = request.InternalSr,
                ["barCode"] = request.BarCode,
                ["facCode"] = request.FacCode,
                ["palletNo"] = request.PalletNo,
                ["divisionCode"] = request.DivisionCode,
                ["partVer"] = request.PartVer,
                ["updUser"] = request.UpdUser,
                ["product"] = request.Product,
                ["testType"] = request.TestType,
                ["testProject"] = request.TestProject,
                ["dispose"] = request.Dispose,
                ["qty"] = request.Qty,
                ["status"] = request.Status,
                ["startDate"] = request.StartDate,
                ["dateCode"] = request.DateCode,
                ["testUser"] = request.TestUser,
                ["partName"] = request.PartName,
                ["custName"] = request.CustName,
                ["prodType"] = request.ProdType
            };
            return _client.OrtInsert(row, out seqNo);
        }

        /// <summary>
        /// 主窗口「修改」：内控 / 外控 / 处置 / 数量 / 开始日期 / 周期 / 测试人员（按 ROWID 定位）。
        /// </summary>
        public int UpdateElabRecord(string rowId, string internalSr, string barCode, string updUser,
            string dispose, string qty, string startDate, string dateCode, string testUser)
        {
            RequireLogin();
            return _client.ElabUpdate(rowId, internalSr, barCode, updUser, dispose, qty,
                startDate, dateCode, testUser);
        }

        /// <summary>主窗口「删除」：按 ROWID 删除整笔 SIM621。</summary>
        public int DeleteElabRecord(string rowId)
        {
            RequireLogin();
            return _client.ElabDelete(rowId);
        }

        /// <summary>按 ROWID 更新报告列（报告名/版本/路径/上传人/完成日期/测试结果）</summary>
        public int UpdateOrtReport(string rowId, string fileName, string fileVer, string filePath,
            string uploadUser, string endDate, string result)
        {
            RequireLogin();
            return _client.OrtUpdateReport(rowId, fileName, fileVer, filePath, uploadUser, endDate, result);
        }

        /// <summary>呈核：调存储过程 SEND_ORT_SIM621（老程式里就是这一步）</summary>
        public void SignOffOrt(string rowId, string partNo, string product)
        {
            RequireLogin();
            _client.OrtSignOff(rowId, partNo, product);
        }

        /// <summary>取 JSON 里的文本（缺字段/空值返回空串，数字也转成文本）</summary>
        private static string JsonText(JObject row, string key)
        {
            JToken token = row?[key];
            return token == null || token.Type == JTokenType.Null ? "" : token.ToString().Trim();
        }

        /// <summary>OQC 测试记录主查询，返回可直接绑表格的 DataTable</summary>
        public System.Data.DataTable QueryOqc(string partNo, string sDate, string eDate, string palletNo,
            string moNo, string barCode, string result, string status, int limit = 300)
        {
            RequireLogin();
            return ToTable(_client.QueryOqc(partNo, sDate, eDate, palletNo, moNo, barCode, result, status, limit));
        }

        /// <summary>OQC 托盘条码明细</summary>
        public System.Data.DataTable DetailOqc(string partNo, string palletNo, string moNo, string barCode, int limit = 500)
        {
            RequireLogin();
            return ToTable(_client.DetailOqc(partNo, palletNo, moNo, barCode, limit));
        }

        /// <summary>OQC 检验明细（外观/内观/尺寸/系统/功能及不良代码、图片；原程式 DETAILSQL2）</summary>
        public System.Data.DataTable DefectsOqc(string partNo, string sDate, string eDate, string palletNo,
            string barCode, string result, int limit = 2000)
        {
            RequireLogin();
            return ToTable(_client.DefectsOqc(partNo, sDate, eDate, palletNo, barCode, result, limit));
        }

        /// <summary>JSON 行集合 → DataTable（列按出现顺序合并）</summary>
        private static System.Data.DataTable ToTable(JArray rows)
        {
            System.Data.DataTable table = new();
            if (rows == null)
            {
                return table;
            }
            foreach (JToken token in rows)
            {
                if (token is not JObject item)
                {
                    continue;
                }
                foreach (JProperty property in item.Properties())
                {
                    if (!table.Columns.Contains(property.Name))
                    {
                        table.Columns.Add(property.Name, typeof(string));
                    }
                }
            }
            foreach (JToken token in rows)
            {
                if (token is not JObject item)
                {
                    continue;
                }
                System.Data.DataRow row = table.NewRow();
                foreach (JProperty property in item.Properties())
                {
                    row[property.Name] = property.Value?.ToString() ?? "";
                }
                table.Rows.Add(row);
            }
            return table;
        }

        /// <summary>月排程（IVM540）查询</summary>
        public System.Data.DataTable QuerySchedule(string dateFrom, string dateTo, string pcb, int limit = 500)
        {
            RequireLogin();
            return RunOnSource(SapSettings.ScheduleDomain, () => ToTable(_client.QuerySchedule(dateFrom, dateTo, pcb, limit)));
        }

        /// <summary>小工令 / 月排程 / 機種 / 工令狀況查詢用的事業部代碼（原 C_IVI540_BL 的 DIV 參數，預設 H）</summary>
        public static string ProductionDivision()
        {
            try
            {
                string value = ReadSettings()?.ProductionDivisionCode;
                return string.IsNullOrWhiteSpace(value) ? "H" : value.Trim();
            }
            catch
            {
                return "H";
            }
        }

        /// <summary>
        /// 小工令生產計劃查詢（C_IVI540_BL / TForm1）：
        /// mode = version（BY版本）/ latest（最新版本）/ backup（備份庫）。
        /// 位置在 BMRP2（BAP），跑完切回原資料源；usedVersion 回傳實際查的版本。
        /// </summary>
        public System.Data.DataTable QueryIvm540Plan(string mode, string pcb, string dateFrom, string dateTo,
            string version, string lineNo, string partNo, string moNo, bool changeLineOnly, out string usedVersion,
            int limit = 3000)
        {
            RequireLogin();
            string resolved = "";
            System.Data.DataTable table = RunOnSource(SapSettings.ScheduleDomain, () =>
            {
                JObject reply = _client.QueryIvm540Plan(mode, pcb, dateFrom, dateTo, version, lineNo, partNo, moNo,
                    changeLineOnly, ProductionDivision(), limit);
                resolved = reply.Value<string>("version") ?? "";
                return ToTable(reply["rows"] as JArray ?? new JArray());
            });
            usedVersion = resolved;
            return table;
        }

        /// <summary>工令生產狀況查詢（TFRMQU_MO）；notStarted = 只查未投產工令</summary>
        public System.Data.DataTable QueryIvm540Status(string moNo, string partNo, string endFrom, string endTo,
            bool notStarted, int limit = 3000)
        {
            RequireLogin();
            return RunOnSource(SapSettings.ScheduleDomain,
                () => ToTable(_client.QueryIvm540Status(moNo, partNo, endFrom, endTo, notStarted, ProductionDivision(), limit)));
        }

        /// <summary>機種查詢（C_IVI540_BL / TForm3）</summary>
        public System.Data.DataTable QueryIvm540Model(string partNo, string dateFrom, string dateTo, int limit = 3000)
        {
            RequireLogin();
            return RunOnSource(SapSettings.ScheduleDomain,
                () => ToTable(_client.QueryIvm540Model(partNo, dateFrom, dateTo, ProductionDivision(), limit)));
        }

        /// <summary>月排程表查詢（C_IVI540_BL / TForm4，唯讀）</summary>
        public System.Data.DataTable QueryIvm540Schedule(string dateFrom, string dateTo, string lineNo, string partNo,
            int limit = 3000)
        {
            RequireLogin();
            return RunOnSource(SapSettings.ScheduleDomain,
                () => ToTable(_client.QueryIvm540Schedule(dateFrom, dateTo, lineNo, partNo, ProductionDivision(), limit)));
        }

        /// <summary>
        /// 成品領退料查詢（原 C_IVR621_BL，APITECH.IVM530_MP；不是材料領退的 IVM530 / C_IVM530_BL）。
        /// 這張表在 BAP 庫（BMRP2），查完 RunOnSource 會切回原資料源。
        /// </summary>
        public System.Data.DataTable QueryFinishedGoodsIssue(FinishedGoodsIssueFilter filter)
        {
            RequireLogin();
            return RunOnSource(SapSettings.ScheduleDomain,
                () => ToTable(_client.QueryFinishedGoodsIssue(filter ?? new FinishedGoodsIssueFilter())));
        }

        /// <summary>成品領退料查詢的條碼明細（原 C_IVR621_BL TFORM2：IVM530_MP + IVM530_MP_MTL），唯讀</summary>
        public System.Data.DataTable QueryFinishedGoodsIssueDetail(string vchno, string vchSeq)
        {
            RequireLogin();
            return RunOnSource(SapSettings.ScheduleDomain,
                () => ToTable(_client.QueryFinishedGoodsIssueDetail(vchno, vchSeq)));
        }

        /// <summary>
        /// 在指定业务域的库上跑一次查询：旧程式是各连各的库（月排程/准备领用/成品庫存主查詢在 BMRP2），
        /// 跑完（即使查询失败）必须切回进来之前实际所在的库，否则后面的 SIM621/SIM44 查询会留在 BMRP2 上
        /// 报「访问不到 SIM621 表」。
        /// </summary>
        private T RunOnSource<T>(string domain, Func<T> action)
        {
            SapSettings settings = ReadSettings();
            string target = settings.DataSourceFor(domain);
            string original = _client.CurrentSource;
            bool restoreFailed = false;
            try
            {
                return RunOnSourceCore(original, target,
                    source => _ = _client.SwitchSource(source),
                    action,
                    ex =>
                    {
                        restoreFailed = true;
                        _logger.Warn($"切回原数据源 {original} 失败：{ex.Message}");
                    });
            }
            finally
            {
                if (restoreFailed)
                {
                    // 切不回去就别继续留着错误的库连接（否则后面 SIM621 会报误导性的权限/表不存在），
                    // 清掉登录态，后续需要时会自动重新登录回默认库。
                    try
                    {
                        _client.Logout();
                    }
                    catch (Exception ex)
                    {
                        _logger.Warn($"恢复数据源失败后清理会话也失败：{ex.Message}");
                    }
                    IdentityUser = "";
                    LastLoginWarning = "";
                }
            }
        }

        /// <summary>
        /// 切库执行的核心逻辑（独立出来方便单元测试）：
        /// 只有确实切过去了才切回「进来之前实际所在的库 original」，跟 original 是不是默认库无关；
        /// 无论 action 成功还是抛异常都要恢复；恢复失败交给 onRestoreFailed 处理（不吞掉 action 的原始异常）。
        /// </summary>
        internal static T RunOnSourceCore<T>(string original, string target,
            Action<string> switchSource, Func<T> action, Action<Exception> onRestoreFailed)
        {
            if (switchSource == null) throw new ArgumentNullException(nameof(switchSource));
            if (action == null) throw new ArgumentNullException(nameof(action));
            bool switched = false;
            if (!string.IsNullOrWhiteSpace(target)
                && !string.Equals(target, original ?? "", StringComparison.OrdinalIgnoreCase))
            {
                switchSource(target);
                switched = true;
            }
            try
            {
                return action();
            }
            finally
            {
                if (switched && !string.IsNullOrWhiteSpace(original))
                {
                    try
                    {
                        switchSource(original);
                    }
                    catch (Exception ex)
                    {
                        onRestoreFailed?.Invoke(ex);
                    }
                }
            }
        }

        /// <summary>成品库存查询（按料号 + 入库日期区间）</summary>
        public System.Data.DataTable QueryStock(string partNo, string recvDateFrom, string recvDateTo, string palletNo,
            int limit = 500)
        {
            RequireLogin();
            return ToTable(_client.QueryStock(partNo, recvDateFrom, recvDateTo, palletNo, limit));
        }

        /// <summary>
        /// 成品庫存主畫面（C_IVI33 MasterFM）的勾選項清單：廠別、倉別、庫別、物管員、倉管員、儲位與月結年月預設。
        /// </summary>
        public StockQueryOptions LoadStockOptions()
        {
            RequireLogin();
            // 廠別/倉別/物管員/倉管員/儲位/月結年月這些參考表都在 BMRP2（BAP 庫），
            // 原 C_IVI33 主畫面連的也是 BMRP2；跑完 RunOnSource 會切回原資料源。
            return RunOnSource(SapSettings.ScheduleDomain, () => ParseStockOptions(_client.QueryStockOptions()));
        }

        private StockQueryOptions ParseStockOptions(JObject raw)
        {
            StockQueryOptions options = new();
            options.NextCloseYm = JsonText(raw, "nextCloseYm");
            FillStockOptions(raw["facilities"] as JArray, options.Facilities, withName: true);
            FillStockOptions(raw["warehouses"] as JArray, options.Warehouses, withName: true);
            FillStockOptions(raw["inventories"] as JArray, options.Inventories, withName: true);
            FillStockOptions(raw["controllers"] as JArray, options.Controllers, withName: false);
            FillStockOptions(raw["keepers"] as JArray, options.Keepers, withName: false);
            FillStockOptions(raw["locations"] as JArray, options.Locations, withName: false);
            if (raw["warnings"] is JArray warnings)
            {
                foreach (JToken token in warnings)
                {
                    options.Warnings.Add(token?.ToString() ?? "");
                }
            }
            return options;
        }

        private void FillStockOptions(JArray rows, List<StockFilterOption> target, bool withName)
        {
            if (rows == null)
            {
                return;
            }
            foreach (JToken token in rows)
            {
                if (token is not JObject row)
                {
                    continue;
                }
                string code = JsonText(row, "CODE");
                if (code.Length == 0)
                {
                    continue;
                }
                string name = withName ? JsonText(row, "NAME") : "";
                target.Add(new StockFilterOption { Code = code, Name = name });
            }
        }

        /// <summary>
        /// 成品庫存主查詢（還原自 C_IVI33 MasterFM → TIVI332FM）：
        /// StockYm 空 = IVM51 即時庫存；6 位 YYYYMM = IVM61 月結庫存；Rfq 附加 RFQ/客戶銷售資訊欄位。
        /// </summary>
        public System.Data.DataTable QueryStockBalances(StockBalanceFilter filter)
        {
            RequireLogin();
            // IVM51（即時庫存）/ IVM61（月結庫存）/ BMM04 / RFQ 相關表都在 BMRP2（BAP 庫）
            return RunOnSource(SapSettings.ScheduleDomain,
                () => ToTable(_client.QueryStockBalances(filter ?? new StockBalanceFilter())));
        }

        /// <summary>查数据字典，用于「连接设置」里的探测按钮</summary>
        public System.Collections.Generic.List<string> Probe()
        {
            RequireLogin();
            return _client.Probe();
        }

        /// <summary>老程式可能用到的几个数据源（tnsnames 别名），逐个试「能不能看到 SIM621」</summary>
        public static readonly string[] DefaultSourceCandidates =
        [
            "NT_BSFC.WORLD",        // BDE 别名 BSFC 指向的库（192.168.125.33）
            "NT_BSFC_old.WORLD",    // 旧的 BSFC（192.168.125.13）
            "AIX_BSFC2.WORLD",      // BSFC2（192.168.125.28）
            "NT_BSFCE.WORLD"        // BSFCE（192.168.125.37）
        ];

        /// <summary>
        /// 用本机保存的账号密码，逐个数据源试登录并查一次 SIM621，看哪个库能看到 ORT 表。
        /// 用来排查「登录成功但访问不到 SIM621」到底是账号没权限，还是连错了库。
        /// 每个数据源只试一次，避免反复错密码把账号锁掉。
        /// </summary>
        public System.Collections.Generic.List<SapSourceProbe> ProbeDataSources(
            System.Collections.Generic.IReadOnlyList<string> aliases = null)
        {
            SapCredential credential = SapCredentialStore.Read();
            if (credential == null || string.IsNullOrWhiteSpace(credential.Username))
            {
                throw new SapException("nocred", "本机还没有保存 SAP和BAP 账号密码，请先在登录框登录一次并勾选「记住密码」");
            }
            string password = SapCredentialStore.DecryptPassword(credential.PasswordEnc);
            if (string.IsNullOrEmpty(password))
            {
                throw new SapException("nocred", "本机保存的密码解不出来，请重新登录一次");
            }

            System.Collections.Generic.IReadOnlyList<string> list =
                aliases == null || aliases.Count == 0 ? DefaultSourceCandidates : aliases;
            var probes = new System.Collections.Generic.List<SapSourceProbe>();
            foreach (string alias in list)
            {
                var probe = new SapSourceProbe { Alias = alias };
                try
                {
                    using var client = new SapBridgeClient();
                    _ = client.Login(credential.Username, password, alias, "SIM44", 20000);
                    probe.LoginOk = true;
                    try
                    {
                        // 登录成功后再看 SIM621 在不在：查 1 条就能判断（看不到表会抛 notable）
                        _ = client.OrtQuery("", "", "", "", "", "", 1, 20000);
                        probe.CanSeeOrt = true;
                        probe.Message = "可以访问 SIM621";
                    }
                    catch (SapException ex)
                    {
                        probe.Message = "登录成功，但看不到 SIM621：" + ex.Message;
                    }
                }
                catch (SapException ex)
                {
                    probe.Message = "登录失败：" + ex.Message;
                }
                catch (Exception ex)
                {
                    probe.Message = "探测失败：" + ex.Message;
                }
                probes.Add(probe);
                _logger.Info($"数据源探测 {alias}：{(probe.LoginOk ? "登录成功" : "登录失败")}"
                             + $"／{(probe.CanSeeOrt ? "可见 SIM621" : "看不到 SIM621")}｜{probe.Message}");
            }
            return probes;
        }

        /// <summary>
        /// 改的是**个人工号**的数据库密码：另开一条只属于个人账号的桥接连接来改，
        /// 绝不在共用账号的会话上执行（否则会把大家共用的账号密码改掉）。
        /// 成功后会同步更新本机保存的个人密码与「上次改密日期」（90 天重新计时）。
        /// </summary>
        public (bool ok, string message) ChangePassword(string oldPassword, string newPassword)
        {
            RequireLogin();
            string identityUser = IdentityUser;
            if (string.IsNullOrWhiteSpace(identityUser))
            {
                return (false, "当前登录身份未知，请退出后重新登录。");
            }
            SapSettings settings = ReadSettings();
            string dataSource = string.IsNullOrWhiteSpace(CurrentSource) ? settings.DataSource : CurrentSource;
            try
            {
                using SapBridgeClient personal = new();
                _ = personal.Login(identityUser, oldPassword, dataSource, settings.Table);
                personal.ChangePassword(oldPassword, newPassword);
                SapCredentialStore.MarkPasswordChanged(identityUser, newPassword, DateTime.Now);
                _logger.Info($"SAP和BAP 个人账号 {identityUser} 已修改数据库密码（{dataSource}）");
                return (true, "");
            }
            catch (SapException ex)
            {
                _logger.Warn($"SAP和BAP 个人账号 {identityUser} 改密失败（{ex.Code}）：{ex.Message}");
                return (false, ex.Message);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, $"SAP和BAP 个人账号 {identityUser} 改密异常");
                return (false, ex.Message);
            }
        }

        private void RequireLogin()
        {
            if (!IsLoggedIn)
            {
                throw new SapException("nologin", "尚未登录数据库");
            }
        }

        public void Dispose()
        {
            _client.Dispose();
        }
    }

    /// <summary>本机凭据状态（界面显示「密码还有多少天到期」用）</summary>
    public sealed class SapCredentialStatus
    {
        public bool HasCredential { get; set; }
        public bool HasSavedPassword { get; set; }
        public string User { get; set; } = "";
        public DateTime? LastChangedAt { get; set; }
        public DateTime? LastLoginAt { get; set; }

        /// <summary>距离 90 天到期还有几天（负数=已超期；null=不知道上次改密时间）</summary>
        public int? DaysLeft { get; set; }

        /// <summary>是否已到期（公司要求 90 天变更）</summary>
        public bool Expired => DaysLeft is < 0;

        /// <summary>是否快到到期（7 天内）</summary>
        public bool ExpiringSoon => DaysLeft is >= 0 and <= 7;
    }

    /// <summary>回线工令（SIM44 一行）的界面模型</summary>
    public sealed class Sim44Row
    {
        public string MoNo { get; set; } = "";
        public string LineNo { get; set; } = "";
        public string LineName { get; set; } = "";
        public string StartDate { get; set; } = "";
        public string PartNo { get; set; } = "";
        public string MoQty { get; set; } = "";
        public string RmaNo { get; set; } = "";
        public string RmaSeq { get; set; } = "";
        public string UpdUser { get; set; } = "";
        public string UpdDate { get; set; } = "";
        public string UpdTime { get; set; } = "";

        public JObject ToJson()
        {
            return new JObject
            {
                ["moNo"] = MoNo ?? "",
                ["lineNo"] = LineNo ?? "",
                ["lineName"] = LineName ?? "",
                ["startDate"] = StartDate ?? "",
                ["partNo"] = PartNo ?? "",
                ["moQty"] = MoQty ?? "",
                ["rmaNo"] = RmaNo ?? "",
                ["rmaSeq"] = RmaSeq ?? "",
                ["updUser"] = UpdUser ?? "",
            };
        }

        public static Sim44Row FromJson(JToken token)
        {
            return new Sim44Row
            {
                MoNo = token.Value<string>("moNo") ?? "",
                LineNo = token.Value<string>("lineNo") ?? "",
                LineName = token.Value<string>("lineName") ?? "",
                StartDate = token.Value<string>("startDate") ?? "",
                PartNo = token.Value<string>("partNo") ?? "",
                MoQty = token.Value<string>("moQty") ?? "",
                RmaNo = token.Value<string>("rmaNo") ?? "",
                RmaSeq = token.Value<string>("rmaSeq") ?? "",
                UpdUser = token.Value<string>("updUser") ?? "",
                UpdDate = token.Value<string>("updDate") ?? "",
                UpdTime = token.Value<string>("updTime") ?? "",
            };
        }

        /// <summary>界面上识别这一行的简短标签</summary>
        public string Summary => MoNo + " / " + (string.IsNullOrEmpty(LineName) ? LineNo : LineName) + " / " + StartDate;
    }

    /// <summary>
    /// 一次「数据源探测」的结果：这个 tnsnames 别名能不能登录、能不能看到 SIM621。
    /// 用来判断「登录成功却访问不到 SIM621」是账号没权限、还是连错了库。
    /// </summary>
    public sealed class SapSourceProbe
    {
        /// <summary>数据源（tnsnames 别名）</summary>
        public string Alias { get; set; } = "";

        /// <summary>账号密码能不能登录这个库</summary>
        public bool LoginOk { get; set; }

        /// <summary>登录成功且 SIM621 可见</summary>
        public bool CanSeeOrt { get; set; }

        /// <summary>结论说明（失败原因或 SAP和BAP 原话）</summary>
        public string Message { get; set; } = "";

        /// <summary>一行显示文本</summary>
        public string Display => (CanSeeOrt ? "✔ " : "✘ ") + Alias + "："
                                 + (CanSeeOrt
                                     ? "可以访问 SIM621"
                                     : (LoginOk ? "登录成功但看不到 SIM621" : Message));
    }
}
