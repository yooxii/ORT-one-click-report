using Newtonsoft.Json.Linq;
using NLog;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;

namespace ORT一键报告.Services.Mes
{
    /// <summary>
    /// SIM44（MES 回线工令）服务：统一管理「登录态 + 连接设置 + 凭据」，
    /// 界面只跟这一层打交道，不直接碰桥接进程。
    /// 登录态是进程级的（程序开着就一直有效），密码按用户意愿加密存本机。
    /// </summary>
    public sealed class MesService : IDisposable
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly MesBridgeClient _client = new();
        private readonly object _gate = new();

        /// <summary>当前是否已登录数据库</summary>
        public bool IsLoggedIn => !string.IsNullOrEmpty(_client.CurrentUser);

        /// <summary>
        /// 当前连库（作业）账号：配了共用账号时是共用账号，否则就是个人账号。
        /// 只用于显示连的是谁，业务审计请用 <see cref="IdentityUser"/>。
        /// </summary>
        public string CurrentUser => _client.CurrentUser;

        /// <summary>
        /// 登录者的身份账号（个人账号，用来验证"你是谁"）。配了作业账号时，
        /// 数据库连接会切换成作业账号，但 UPD_USER 一类别写个人工号。
        /// </summary>
        public string IdentityUser { get; private set; } = "";

        /// <summary>当前实际连的数据源（SAP=BSFC / BAP=BMRP2，用于界面显示）</summary>
        public string CurrentSource => _client.CurrentSource;

        /// <summary>
        /// 配置「作業（共用）賬號」：个人账号只验证身份，查表/写表用它。
        /// 账密都存在本机 DPAPI 加密文件里，重新登录后生效。
        /// </summary>
        public void SaveBusinessCredential(string businessUser, string plainPassword)
        {
            MesCredentialStore.SaveBusiness(businessUser, plainPassword);
            _logger.Info($"MES 作業賬號已保存：{businessUser}");
        }

        /// <summary>
        /// 试一下刚保存的作業賬號能不能登录（失败会立刻把当前个人连接恢复回来）。
        /// 保存设置时用它当场验密码，避免"保存成功但永远用不上"。
        /// </summary>
        public (bool ok, string message) TestBusinessCredential()
        {
            MesCredential credential = MesCredentialStore.Read();
            string businessUser = credential?.BusinessUser;
            if (string.IsNullOrWhiteSpace(businessUser))
            {
                return (true, "");
            }
            string businessPassword = MesCredentialStore.DecryptPassword(credential.BusinessPasswordEnc);
            if (string.IsNullOrEmpty(businessPassword))
            {
                return (false, $"作業賬號 {businessUser} 的密碼解不出來，请重新填写。");
            }
            MesSettings settings = ReadSettings();
            if (!IsLoggedIn)
            {
                return (true, "");   // 还没登录，等登录时自然会试
            }
            string identityPassword = MesCredentialStore.DecryptPassword(credential.PasswordEnc);
            string target = settings.DataSource;
            try
            {
                _ = _client.Login(businessUser, businessPassword, target, settings.Table);
                return (true, "");
            }
            catch (MesException ex)
            {
                _logger.Warn($"作業賬號 {businessUser} 验证失败（{ex.Code}）：{ex.Message}");
                try
                {
                    if (!string.IsNullOrEmpty(identityPassword) && !string.IsNullOrEmpty(credential.Username))
                    {
                        _ = _client.Login(credential.Username, identityPassword, target, settings.Table);
                        _logger.Info($"已恢复个人账号连接：{credential.Username}");
                    }
                    else
                    {
                        _logger.Warn("没有保存个人密码，无法自动恢复连接；请重新登录。");
                    }
                }
                catch (MesException restoreEx)
                {
                    _logger.Error($"恢复连接失败：{restoreEx.Message}");
                }
                return (false, ex.Message);
            }
        }

        /// <summary>
        /// 用共用账号顶替当前连接。没配置就返回一条提示（保持个人连接，多半看不到表）。
        /// 切换失败也只算警告：身份已经验证过了，界面还能进，只是查表会报没权限。
        /// </summary>
        private string SwitchToBusinessAccount(MesSettings settings, string dataSource, string identityUser,
            string identityPassword)
        {
            MesCredential credential = MesCredentialStore.Read();
            string businessUser = credential?.BusinessUser;
            if (string.IsNullOrWhiteSpace(businessUser))
            {
                return "未配置作業（共用）賬號，当前用个人账号连表；若看不到 MES 表，请在连接设置里填写共用账号。";
            }
            string businessPassword = MesCredentialStore.DecryptPassword(credential.BusinessPasswordEnc);
            if (string.IsNullOrEmpty(businessPassword))
            {
                return $"作業賬號 {businessUser} 的密碼解不出來（可能换了电脑/Windows 账号），请在连接设置里重新填写。";
            }
            try
            {
                _ = _client.Login(businessUser, businessPassword, dataSource, settings.Table);
                return "";
            }
            catch (MesException ex)
            {
                _logger.Warn($"作業賬號 {businessUser} 登录失败（{ex.Code}）：{ex.Message}");
                // 关键：作业账号把原连接顶掉了又没连上，必须用刚才验证过的个人账号恢复，
                // 否则桥接变成「未登录」，后面每次查询都会报 nologin。
                try
                {
                    _ = _client.Login(identityUser, identityPassword, dataSource, settings.Table);
                    _logger.Info($"已恢复个人账号连接：{identityUser} @ {dataSource}");
                }
                catch (MesException restoreEx)
                {
                    _logger.Error($"恢复个人账号连接失败：{restoreEx.Message}");
                }
                return $"身份验证成功，但作業賬號 {businessUser} 登录失败：{ex.Message}";
            }
        }

        /// <summary>上次登录的警告（登录成功但表访问不到等），空表示正常</summary>
        public string LastLoginWarning { get; private set; } = "";

        /// <summary>桥接程序路径（诊断用）</summary>
        public string BridgePath => _client.BridgePath;

        /// <summary>读取本机连接设置（读不到用默认值）</summary>
        public static MesSettings ReadSettings()
        {
            try
            {
                return LocalSettingsStore.Read()?.Sim44 ?? new MesSettings();
            }
            catch
            {
                return new MesSettings();
            }
        }

        /// <summary>保存本机连接设置（只动 Sim44 这一段）</summary>
        public static void SaveSettings(Action<MesSettings> change)
        {
            LocalSettingsStore.Update(s =>
            {
                s.Sim44 ??= new MesSettings();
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
            /// <summary>密码已过期，必须先在 MES/数据库那边改</summary>
            PasswordExpired,
            /// <summary>连不上数据库（不在内网 / 服务未开）</summary>
            Network,
            /// <summary>环境问题（缺桥接程序、缺 Oracle 客户端）</summary>
            Environment,
            /// <summary>登录成功，但这个账号访问不到 SIM44 表（缺授权/同义词）</summary>
            NoTable,
            /// <summary>其它错误</summary>
            Other,
        }

        /// <summary>
        /// 用「账号 + 明文密码」登录。remember 为 true 时把密码 DPAPI 加密存到本机。
        /// <paramref name="dataSourceOverride"/> 非空时连这个库（SAP=BSFC / BAP=BMRP2 用），否则用设置里的默认库。
        /// </summary>
        public (LoginOutcome outcome, string user, string message) Login(string user, string password, bool remember,
            string dataSourceOverride = null)
        {
            lock (_gate)
            {
                MesSettings settings = ReadSettings();
                string dataSource = string.IsNullOrWhiteSpace(dataSourceOverride)
                    ? settings.DataSource
                    : dataSourceOverride.Trim();
                try
                {
                    string actual = _client.Login(user, password, dataSource, settings.Table);
                    DateTime now = DateTime.Now;
                    MesCredential existing = MesCredentialStore.Read();
                    bool sameUser = existing != null &&
                                    string.Equals(existing.Username, actual, StringComparison.OrdinalIgnoreCase);
                    if (remember)
                    {
                        // 换了账号就重新算有效期起点（新账号的密码周期未知，按今天算）
                        DateTime? changedAt = sameUser ? existing.LastChangedAt : now;
                        MesCredentialStore.Save(actual, password, changedAt, now);
                        SaveSettings(s => { s.LastUser = actual; });
                    }
                    else if (sameUser)
                    {
                        MesCredentialStore.Touch(actual, now);
                    }
                    LastLoginWarning = _client.LastLoginWarning ?? "";
                    IdentityUser = actual;
                    // 第 2 步：换成「作業（共用）賬號」重新连一次 —— 个人账号只负责证明"你是谁"，
                    // 真正查表/写表都用共用账号（老程式就是 apitech 这类账号在干活）。
                    // 共用账号登不进时**必须把个人连接恢复回来**，否则后面所有查询都会变成 nologin。
                    string businessWarning = SwitchToBusinessAccount(settings, dataSource, user, password);
                    if (!string.IsNullOrWhiteSpace(businessWarning))
                    {
                        LastLoginWarning = string.IsNullOrWhiteSpace(LastLoginWarning)
                            ? businessWarning
                            : LastLoginWarning + "｜" + businessWarning;
                    }
                    _logger.Info($"MES 登录成功：身份 {actual} @ {dataSource}"
                                 + $"／作業賬號 {(_client.CurrentUser ?? actual)}"
                                 + (string.IsNullOrWhiteSpace(_client.LastLoginDiagnostics)
                                     ? ""
                                     : "（表解析：" + _client.LastLoginDiagnostics + "）")
                                 + (string.IsNullOrWhiteSpace(LastLoginWarning)
                                     ? ""
                                     : "｜警告：" + LastLoginWarning));
                    // 登录算成功；表访问不到的情况放在 message 里，界面当警告显示而不是当成登录失败
                    return (LoginOutcome.Success, actual, LastLoginWarning);
                }
                catch (MesException ex)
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
                    return (outcome, "", ex.Message);
                }
                catch (Exception ex)
                {
                    _logger.Error(ex, "SIM44 登录异常");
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
            MesCredential cred = MesCredentialStore.Read();
            if (cred == null || string.IsNullOrWhiteSpace(cred.Username))
            {
                return false;
            }
            string password = MesCredentialStore.DecryptPassword(cred.PasswordEnc);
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
            }
        }

        /// <summary>本机凭据状态（用户名 / 上次改密 / 剩余天数）</summary>
        public MesCredentialStatus GetCredentialStatus()
        {
            MesCredential cred = MesCredentialStore.Read();
            MesSettings settings = ReadSettings();
            int? daysLeft = MesCredentialStore.DaysUntilExpiry(cred?.LastChangedAt);
            return new MesCredentialStatus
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
            MesCredentialStore.Clear();
        }

        /* ###############################  数据操作  ################################ */

        /// <summary>
        /// 查询 SIM44。未登录时抛 <see cref="MesException"/>（Code=nologin）。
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
        public OrtLookupResult LookupOrt(string barcode, string partNo, string empNo)
        {
            RequireLogin();
            JObject row = _client.OrtLookup(barcode ?? "", partNo ?? "", empNo ?? "");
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
                OrtPlanned = string.Equals(JsonText(row, "ortPlanned"), "true", StringComparison.OrdinalIgnoreCase)
            };
            foreach (JToken warning in row?["warnings"] as JArray ?? new JArray())
            {
                result.Warnings.Add(warning.ToString());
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
                list.Add(new OrtReportRecord
                {
                    RowId = JsonText(item, "ROWID_STR"),
                    PalletNo = JsonText(item, "PALLET_NO"),
                    PartNo = JsonText(item, "PART_NO"),
                    MoNo = JsonText(item, "MO_NO"),
                    BarCode = JsonText(item, "BAR_CODE"),
                    InternalSr = JsonText(item, "INTERNAL_SR"),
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
                    PartName = JsonText(item, "PART_NAME"),
                    CustName = JsonText(item, "CUST_NAME"),
                    ProdType = JsonText(item, "PROD_TYPE")
                });
            }
            return list;
        }

        /// <summary>新增一笔 SIM621（登记测试记录）；返回影响行数，序号从桥接带回</summary>
        public int InsertOrtRecord(OrtRecordRequest request, out int seqNo)
        {
            RequireLogin();
            if (request == null)
            {
                throw new MesException("badarg", "没有要登记的内容");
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
            return RunOnSource(MesSettings.ScheduleDomain, () => ToTable(_client.QuerySchedule(dateFrom, dateTo, pcb, limit)));
        }

        /// <summary>准备领用单（IVM530_MP）查询</summary>
        public System.Data.DataTable QueryPrepareIssue(string dateFrom, string dateTo, string user, string vchnoFrom,
            string vchnoTo, string partFrom, string partTo, int limit = 500)
        {
            RequireLogin();
            return RunOnSource(MesSettings.ScheduleDomain,
                () => ToTable(_client.QueryPrepareIssue(dateFrom, dateTo, user, vchnoFrom, vchnoTo, partFrom, partTo, limit)));
        }

        /// <summary>
        /// 在指定业务域的库上跑一次查询：旧程式是各连各的库（月排程/准备领用在 BMRP2），
        /// 跑完再切回默认库，避免影响后面的 SIM621/SIM44 查询。
        /// </summary>
        private T RunOnSource<T>(string domain, Func<T> action)
        {
            MesSettings settings = ReadSettings();
            string target = settings.DataSourceFor(domain);
            string current = _client.CurrentSource;
            try
            {
                if (!string.IsNullOrWhiteSpace(target)
                    && !string.Equals(target, current, System.StringComparison.OrdinalIgnoreCase))
                {
                    _ = _client.SwitchSource(target);
                }
                return action();
            }
            finally
            {
                if (!string.IsNullOrWhiteSpace(current)
                    && !string.Equals(current, settings.DataSource, System.StringComparison.OrdinalIgnoreCase))
                {
                    try
                    {
                        _ = _client.SwitchSource(current);
                    }
                    catch (MesException ex)
                    {
                        _logger.Warn($"切回默认数据源失败：{ex.Message}");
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
        public System.Collections.Generic.List<MesSourceProbe> ProbeDataSources(
            System.Collections.Generic.IReadOnlyList<string> aliases = null)
        {
            MesCredential credential = MesCredentialStore.Read();
            if (credential == null || string.IsNullOrWhiteSpace(credential.Username))
            {
                throw new MesException("nocred", "本机还没有保存 MES 账号密码，请先在登录框登录一次并勾选「记住密码」");
            }
            string password = MesCredentialStore.DecryptPassword(credential.PasswordEnc);
            if (string.IsNullOrEmpty(password))
            {
                throw new MesException("nocred", "本机保存的密码解不出来，请重新登录一次");
            }

            System.Collections.Generic.IReadOnlyList<string> list =
                aliases == null || aliases.Count == 0 ? DefaultSourceCandidates : aliases;
            var probes = new System.Collections.Generic.List<MesSourceProbe>();
            foreach (string alias in list)
            {
                var probe = new MesSourceProbe { Alias = alias };
                try
                {
                    using var client = new MesBridgeClient();
                    _ = client.Login(credential.Username, password, alias, "SIM44", 20000);
                    probe.LoginOk = true;
                    try
                    {
                        // 登录成功后再看 SIM621 在不在：查 1 条就能判断（看不到表会抛 notable）
                        _ = client.OrtQuery("", "", "", "", "", "", 1, 20000);
                        probe.CanSeeOrt = true;
                        probe.Message = "可以访问 SIM621";
                    }
                    catch (MesException ex)
                    {
                        probe.Message = "登录成功，但看不到 SIM621：" + ex.Message;
                    }
                }
                catch (MesException ex)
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
        /// 改数据库密码：成功后会同步更新本机保存的密码与「上次改密日期」（90 天重新计时）。
        /// </summary>
        public (bool ok, string message) ChangePassword(string oldPassword, string newPassword)
        {
            RequireLogin();
            try
            {
                _client.ChangePassword(oldPassword, newPassword);
                MesCredentialStore.MarkPasswordChanged(CurrentUser, newPassword, DateTime.Now);
                _logger.Info($"SIM44 账号 {CurrentUser} 已修改数据库密码");
                return (true, "");
            }
            catch (MesException ex)
            {
                _logger.Warn($"SIM44 改密失败（{ex.Code}）：{ex.Message}");
                return (false, ex.Message);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "SIM44 改密异常");
                return (false, ex.Message);
            }
        }

        private void RequireLogin()
        {
            if (!IsLoggedIn)
            {
                throw new MesException("nologin", "尚未登录数据库");
            }
        }

        public void Dispose()
        {
            _client.Dispose();
        }
    }

    /// <summary>本机凭据状态（界面显示「密码还有多少天到期」用）</summary>
    public sealed class MesCredentialStatus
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
    public sealed class MesSourceProbe
    {
        /// <summary>数据源（tnsnames 别名）</summary>
        public string Alias { get; set; } = "";

        /// <summary>账号密码能不能登录这个库</summary>
        public bool LoginOk { get; set; }

        /// <summary>登录成功且 SIM621 可见</summary>
        public bool CanSeeOrt { get; set; }

        /// <summary>结论说明（失败原因或 MES 原话）</summary>
        public string Message { get; set; } = "";

        /// <summary>一行显示文本</summary>
        public string Display => (CanSeeOrt ? "✔ " : "✘ ") + Alias + "："
                                 + (CanSeeOrt
                                     ? "可以访问 SIM621"
                                     : (LoginOk ? "登录成功但看不到 SIM621" : Message));
    }
}
