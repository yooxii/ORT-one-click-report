using NLog;
using Newtonsoft.Json.Linq;
using ORT一键报告.Models;
using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ORT一键报告.Services.Sap
{
    /// <summary>
    /// SIM44 桥接进程客户端。
    /// 为什么要多一个进程：SAP和BAP 的 Oracle 8.1.7 客户端（C:\oracle\ora81）只有 32 位，
    /// 而本程序是 AnyCPU（64 位 Windows 上跑 64 位），进程内根本加载不了 32 位 OCI。
    /// 所以把「连 Oracle」这件事交给随程序发布的 SapBridge.exe（x86，模块 sim44），
    /// 双方用 stdin/stdout 一行一条 JSON 通信。
    /// </summary>
    public sealed class SapBridgeClient : IDisposable
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly object _gate = new();

        private Process _process;
        private StreamWriter _stdin;
        private StreamReader _stdout;

        /// <summary>桥接程序文件名（随主程序发布在 SapBridge 子目录）</summary>
        public const string BridgeFileName = "SapBridge.exe";

        /// <summary>桥接模块名：sim44 = SAP和BAP 回线工令（同一支 exe 里以后还会加别的模块）</summary>
        public const string BridgeArguments = "sim44";

        /// <summary>当前登录的数据库账号（未登录为空）</summary>
        public string CurrentUser { get; private set; }

        /// <summary>当前连接的数据源（tnsnames 别名），切换平台/业务域时变化</summary>
        public string CurrentSource { get; private set; } = "";

        /// <summary>桥接程序实际路径（找不到时为预期路径，用于报错提示）</summary>
        public string BridgePath => ResolveBridgePath();

        /// <summary>
        /// 按「程序目录\SapBridge\、程序目录\、本机设置里的覆盖路径」顺序找桥接程序。
        /// </summary>
        private static string ResolveBridgePath()
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string[] candidates =
            [
                Path.Combine(baseDir, "SapBridge", BridgeFileName),
                Path.Combine(baseDir, BridgeFileName),
            ];
            foreach (string candidate in candidates)
            {
                if (File.Exists(candidate))
                {
                    return candidate;
                }
            }
            // 允许在设置里指定（比如放到共用目录）
            try
            {
                string custom = LocalSettingsStore.Read()?.Sim44?.BridgePath;
                if (!string.IsNullOrWhiteSpace(custom) && File.Exists(custom))
                {
                    return custom;
                }
            }
            catch
            {
                // 设置读不到不阻塞（下面会给出明确错误）
            }
            return candidates[0];
        }

        /// <summary>
        /// 离线自检：桥接程序在不在、能不能加载 32 位 Oracle 客户端。
        /// 不连数据库、不用账号，随时可点。
        /// </summary>
        public (bool ok, string message) SelfTest()
        {
            string path = ResolveBridgePath();
            if (!File.Exists(path))
            {
                return (false, "找不到桥接程序：" + path);
            }
            try
            {
                ProcessStartInfo psi = new()
                {
                    FileName = path,
                    Arguments = BridgeArguments + " --selftest",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = new UTF8Encoding(false),
                    StandardErrorEncoding = new UTF8Encoding(false),
                };
                using Process process = Process.Start(psi);
                string output = process.StandardOutput.ReadToEnd();
                if (!process.WaitForExit(20000))
                {
                    try { process.Kill(); } catch { }
                    return (false, "桥接程序自检超时");
                }
                JObject result = JObject.Parse(output.Trim());
                bool ok = result.Value<bool?>("ok") == true;
                return (ok, result.Value<string>("message") ?? "");
            }
            catch (Exception ex)
            {
                return (false, "自检失败：" + ex.Message);
            }
        }

        /// <summary>启动桥接进程（已在运行则复用）</summary>
        private void EnsureStarted()
        {
            if (_process != null && !_process.HasExited)
            {
                return;
            }
            string path = ResolveBridgePath();
            if (!File.Exists(path))
            {
                throw new SapException("nobridge",
                    "找不到 SAP和BAP 桥接程序（SapBridge.exe）。请确认安装包完整，或重新解压发布包。路径：" + path);
            }
            ProcessStartInfo psi = new()
            {
                FileName = path,
                Arguments = BridgeArguments,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = new UTF8Encoding(false),
                StandardErrorEncoding = new UTF8Encoding(false),
                WorkingDirectory = Path.GetDirectoryName(path) ?? AppDomain.CurrentDomain.BaseDirectory,
            };
            _process = Process.Start(psi);
            if (_process == null)
            {
                throw new SapException("nobridge", "无法启动 SIM44 桥接程序：" + path);
            }
            // .NET Framework 的 ProcessStartInfo 没有 StandardInputEncoding，
            // 直接包一层 UTF-8 写入器，保证中文在两端一致（桥接进程读 stdin 也用 UTF-8）。
            _stdin = new StreamWriter(_process.StandardInput.BaseStream, new UTF8Encoding(false))
            {
                AutoFlush = true,
            };
            _stdout = _process.StandardOutput;
            // 错误流不读会阻塞子进程，起个后台任务丢掉
            _ = Task.Run(() =>
            {
                try
                {
                    string line;
                    while ((line = _process.StandardError.ReadLine()) != null)
                    {
                        _logger.Debug("[SapBridge] " + line);
                    }
                }
                catch
                {
                    // 进程退出时的正常异常
                }
            });
            _logger.Info($"SIM44 桥接进程已启动：{path}（PID={_process.Id}）");
        }

        /// <summary>
        /// 发一条请求并等响应（同一条管道，必须串行）。
        /// 请求/响应都会写进日志（密码字段打码），出错时连 SQL 一起记下来，方便离线排查。
        /// </summary>
        private JObject Send(JObject request, int timeoutMs)
        {
            lock (_gate)
            {
                EnsureStarted();
                string line = request.ToString(Newtonsoft.Json.Formatting.None);
                _logger.Debug("→ " + MaskSecrets(line));
                System.Diagnostics.Stopwatch watch = System.Diagnostics.Stopwatch.StartNew();
                _stdin.WriteLine(line);
                Task<string> readTask = _stdout.ReadLineAsync();
                if (!readTask.Wait(timeoutMs))
                {
                    Kill();
                    throw new SapException("timeout", "数据库无响应（超时 " + timeoutMs / 1000 + " 秒），请检查网络后重试");
                }
                string response = readTask.Result;
                watch.Stop();
                if (response == null)
                {
                    int exitCode = -1;
                    try { exitCode = _process.HasExited ? _process.ExitCode : -1; } catch { }
                    Kill();
                    throw new SapException("crashed", "SIM44 桥接程序异常退出（exit=" + exitCode + "）");
                }
                JObject reply;
                try
                {
                    reply = JObject.Parse(response);
                }
                catch (Exception ex)
                {
                    throw new SapException("badreply", "桥接程序返回了无法解析的内容：" + ex.Message);
                }
                if (reply.Value<bool?>("ok") != true)
                {
                    string code = reply.Value<string>("code") ?? "error";
                    string message = reply.Value<string>("message") ?? "未知错误";
                    string sql = reply.Value<string>("sql") ?? "";
                    _logger.Warn($"← 失败〔{code}〕{watch.ElapsedMilliseconds}ms：{message}"
                                 + (string.IsNullOrWhiteSpace(sql) ? "" : "｜SQL：" + sql));
                    throw new SapException(code, message) { Detail = sql };
                }
                _logger.Debug($"← 成功 {watch.ElapsedMilliseconds}ms：" + MaskSecrets(reply.ToString(Newtonsoft.Json.Formatting.None)));
                return reply;
            }
        }

        /// <summary>日志里把密码字段打码（绝不让密码进日志）</summary>
        private static string MaskSecrets(string json)
        {
            if (string.IsNullOrEmpty(json))
            {
                return "";
            }
            return System.Text.RegularExpressions.Regex.Replace(json,
                "\"(pass|oldPass|newPass)\"\\s*:\\s*\"[^\"]*\"",
                "\"$1\":\"***\"");
        }

        /* ###############################  业务命令  ################################ */

        /// <summary>上次登录时桥接程序报告的「表解析结果」（SIM44 → 实际表名 等），供日志与界面诊断用</summary>
        public string LastLoginDiagnostics { get; private set; } = "";

        /// <summary>上次登录时的警告（例如登录成功但表访问不到），空表示一切正常</summary>
        public string LastLoginWarning { get; private set; } = "";

        /// <summary>登录数据库（成功后桥接进程保持连接）</summary>
        public string Login(string user, string password, string dataSource, string table, int timeoutMs = 30000)
        {
            JObject request = new()
            {
                ["op"] = "login",
                ["user"] = user ?? "",
                ["pass"] = password ?? "",
                ["dataSource"] = dataSource ?? "",
                ["table"] = table ?? "",
            };
            JObject reply = Send(request, timeoutMs);
            CurrentUser = reply.Value<string>("user") ?? user;
            CurrentSource = dataSource ?? "";
            LastLoginDiagnostics = reply["tables"] is JArray tables
                ? string.Join("；", tables.Select(t => t.ToString()))
                : "";
            LastLoginWarning = reply.Value<string>("warning") ?? "";
            return CurrentUser;
        }

        /// <summary>退出登录（保留进程，下次登录更快）</summary>
        public void Logout()
        {
            CurrentUser = "";
            try
            {
                if (_process != null && !_process.HasExited)
                {
                    _ = Send(new JObject { ["op"] = "logout" }, 10000);
                }
            }
            catch
            {
                // 退出失败无所谓，下次登录会重新建立连接
            }
        }

        /// <summary>按条件查询 SIM44</summary>
        public JArray Query(string moNo, string partNo, string lineName, string dateFrom, string dateTo,
            int limit = 200, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "query",
                ["moNo"] = moNo ?? "",
                ["partNo"] = partNo ?? "",
                ["lineName"] = lineName ?? "",
                ["dateFrom"] = dateFrom ?? "",
                ["dateTo"] = dateTo ?? "",
                ["limit"] = limit,
            }, timeoutMs);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>按工令取现有记录</summary>
        public JArray GetByMoNo(string moNo, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject { ["op"] = "get", ["moNo"] = moNo ?? "" }, timeoutMs);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>新增一条</summary>
        public int Insert(JObject row, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject { ["op"] = "insert", ["row"] = row }, timeoutMs);
            return reply.Value<int?>("affected") ?? 0;
        }

        /// <summary>按工令修改一条</summary>
        public int Update(JObject row, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject { ["op"] = "update", ["row"] = row }, timeoutMs);
            return reply.Value<int?>("affected") ?? 0;
        }

        /// <summary>机种名/料号查 BMM04</summary>
        public JArray LookupPart(string text, int limit = 50, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject { ["op"] = "lookupPart", ["text"] = text ?? "", ["limit"] = limit },
                timeoutMs);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>线别查 SIM11</summary>
        public JArray LookupLine(string text, int limit = 50, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject { ["op"] = "lookupLine", ["text"] = text ?? "", ["limit"] = limit },
                timeoutMs);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>
        /// 查数据字典（表在哪、有没有同义词），用于排障。
        /// 需要已登录。
        /// </summary>
        public System.Collections.Generic.List<string> Probe(int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject { ["op"] = "probe" }, timeoutMs);
            System.Collections.Generic.List<string> lines = new();
            if (reply["lines"] is JArray items)
            {
                foreach (JToken item in items)
                {
                    lines.Add(item.ToString());
                }
            }
            return lines;
        }

        /// <summary>
        /// 切换到另一个数据源（同一个账号密码）：不同旧程式连不同的库
        /// （SIM621/SIM44 在 BSFC，月排程/准备领用在 BMRP2）。需要已登录。
        /// </summary>
        public string SwitchSource(string dataSource, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "switchsource",
                ["dataSource"] = dataSource ?? "",
            }, timeoutMs);
            string actual = reply.Value<string>("dataSource") ?? dataSource ?? "";
            CurrentSource = actual;
            return actual;
        }

        /// <summary>OQC 测试记录主查询（托盘级汇总）</summary>
        public JArray QueryOqc(string partNo, string sDate, string eDate, string palletNo, string moNo,
            string barCode, string result, string status, int limit = 300)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "oqcquery",
                ["partNo"] = partNo ?? "",
                ["sDate"] = sDate ?? "",
                ["eDate"] = eDate ?? "",
                ["palletNo"] = palletNo ?? "",
                ["moNo"] = moNo ?? "",
                ["barCode"] = barCode ?? "",
                ["result"] = result ?? "",
                ["status"] = status ?? "",
                ["limit"] = limit,
            }, 60000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>OQC 托盘下的条码明细（SIM94）</summary>
        public JArray DetailOqc(string partNo, string palletNo, string moNo, string barCode, int limit = 500)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "oqcdetail",
                ["partNo"] = partNo ?? "",
                ["palletNo"] = palletNo ?? "",
                ["moNo"] = moNo ?? "",
                ["barCode"] = barCode ?? "",
                ["limit"] = limit,
            }, 60000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>OQC 检验明细（SIM98 + SIM96 + SIM560，原程式 DETAILSQL2）</summary>
        public JArray DefectsOqc(string partNo, string sDate, string eDate, string palletNo, string barCode,
            string result, int limit = 2000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "oqcdefects",
                ["partNo"] = partNo ?? "",
                ["sDate"] = sDate ?? "",
                ["eDate"] = eDate ?? "",
                ["palletNo"] = palletNo ?? "",
                ["barCode"] = barCode ?? "",
                ["result"] = result ?? "",
                ["limit"] = limit,
            }, 60000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>月排程（IVM540）：按生产日期区间 + 可选 PCB 查</summary>
        public JArray QuerySchedule(string dateFrom, string dateTo, string pcb, int limit = 500)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "schedquery",
                ["dateFrom"] = dateFrom ?? "",
                ["dateTo"] = dateTo ?? "",
                ["pcb"] = pcb ?? "",
                ["limit"] = limit,
            }, 60000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>
        /// 小工令生產計劃查詢（還原自 C_IVI540_BL）：mode = version（BY版本）/ latest（最新版本）/ backup（備份庫）。
        /// 回傳整個回應（rows + version）。
        /// </summary>
        public JObject QueryIvm540Plan(string mode, string pcb, string dateFrom, string dateTo, string version,
            string lineNo, string partNo, string moNo, bool changeLineOnly, string division, int limit = 3000)
        {
            return Send(new JObject
            {
                ["op"] = "ivm540plan",
                ["mode"] = mode ?? "version",
                ["pcb"] = pcb ?? "",
                ["dateFrom"] = dateFrom ?? "",
                ["dateTo"] = dateTo ?? "",
                ["version"] = version ?? "",
                ["lineNo"] = lineNo ?? "",
                ["partNo"] = partNo ?? "",
                ["moNo"] = moNo ?? "",
                ["changeLineOnly"] = changeLineOnly ? "true" : "false",
                ["division"] = division ?? "",
                ["limit"] = limit,
            }, 90000);
        }

        /// <summary>工令生產狀況查詢（TFRMQU_MO）；notStarted = 未投產工令</summary>
        public JArray QueryIvm540Status(string moNo, string partNo, string endFrom, string endTo, bool notStarted,
            string division, int limit = 3000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "ivm540status",
                ["moNo"] = moNo ?? "",
                ["partNo"] = partNo ?? "",
                ["endFrom"] = endFrom ?? "",
                ["endTo"] = endTo ?? "",
                ["notStarted"] = notStarted ? "true" : "false",
                ["division"] = division ?? "",
                ["limit"] = limit,
            }, 90000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>機種查詢（TForm3）</summary>
        public JArray QueryIvm540Model(string partNo, string dateFrom, string dateTo, string division, int limit = 3000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "ivm540model",
                ["partNo"] = partNo ?? "",
                ["dateFrom"] = dateFrom ?? "",
                ["dateTo"] = dateTo ?? "",
                ["division"] = division ?? "",
                ["limit"] = limit,
            }, 90000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>月排程表查詢（TForm4）</summary>
        public JArray QueryIvm540Schedule(string dateFrom, string dateTo, string lineNo, string partNo, string division,
            int limit = 3000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "ivm540schedule",
                ["dateFrom"] = dateFrom ?? "",
                ["dateTo"] = dateTo ?? "",
                ["lineNo"] = lineNo ?? "",
                ["partNo"] = partNo ?? "",
                ["division"] = division ?? "",
                ["limit"] = limit,
            }, 90000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>
        /// 成品領退料查詢（原 C_IVR621_BL，APITECH.IVM530_MP）：完整條件見 FinishedGoodsIssueFilter
        /// （申請日期、申請人、倉管員、申請單號、部門區間、料號、除帳單號、列印批號、列印日期、單據、結案狀態、保管人）。
        /// </summary>
        public JArray QueryFinishedGoodsIssue(FinishedGoodsIssueFilter filter)
        {
            filter ??= new FinishedGoodsIssueFilter();
            JObject reply = Send(new JObject
            {
                ["op"] = "finishedissuequery",
                ["dateFrom"] = filter.DateFrom ?? "",
                ["dateTo"] = filter.DateTo ?? "",
                ["applicant"] = filter.Applicant ?? "",
                ["keeper"] = filter.Keeper ?? "",
                ["vchnoFrom"] = filter.VchnoFrom ?? "",
                ["vchnoTo"] = filter.VchnoTo ?? "",
                ["deptFrom"] = filter.DeptFrom ?? "",
                ["deptTo"] = filter.DeptTo ?? "",
                ["partFrom"] = filter.PartFrom ?? "",
                ["partTo"] = filter.PartTo ?? "",
                ["actVchno"] = filter.ActVchno ?? "",
                ["postBatchNo"] = filter.PostBatchNo ?? "",
                ["printDateFrom"] = filter.PrintDateFrom ?? "",
                ["printDateTo"] = filter.PrintDateTo ?? "",
                ["docType"] = filter.DocType ?? "",
                ["closeState"] = filter.CloseState ?? "",
                ["custodian"] = filter.Custodian ?? "",
                ["limit"] = filter.Limit,
            }, 90000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>成品領退料查詢的條碼明細（原 C_IVR621_BL TFORM2）：IVM530_MP + IVM530_MP_MTL</summary>
        public JArray QueryFinishedGoodsIssueDetail(string vchno, string vchSeq)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "finishedissuedetail",
                ["vchno"] = vchno ?? "",
                ["vchSeq"] = vchSeq ?? "",
            }, 60000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>成品库存（SIM92/SIM96/SIM94 在库栈板，还原自 C_IVI33）</summary>
        public JArray QueryStock(string partNo, string recvDateFrom, string recvDateTo, string palletNo, int limit = 500)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "stockquery",
                ["partNo"] = partNo ?? "",
                ["recvDateFrom"] = recvDateFrom ?? "",
                ["recvDateTo"] = recvDateTo ?? "",
                ["palletNo"] = palletNo ?? "",
                ["limit"] = limit,
            }, 90000);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>成品庫存主畫面（C_IVI33 MasterFM）的廠別/倉別/庫別/物管員/倉管員/儲位選項與月結年月預設</summary>
        public JObject QueryStockOptions()
        {
            JObject reply = Send(new JObject { ["op"] = "stockoptions" }, 90000);
            return reply["options"] as JObject ?? new JObject();
        }

        /// <summary>成品庫存主查詢（IVM51 即時 / IVM61 月結，C_IVI33 MasterFM → TIVI332FM）</summary>
        public JArray QueryStockBalances(StockBalanceFilter filter)
        {
            filter ??= new StockBalanceFilter();
            JObject reply = Send(new JObject
            {
                ["op"] = "stockbalance",
                ["partNo"] = filter.PartNo ?? "",
                ["stockYm"] = filter.StockYm ?? "",
                ["rfq"] = filter.Rfq ? "true" : "false",
                ["facCodes"] = new JArray(filter.FacCodes ?? new System.Collections.Generic.List<string>()),
                ["wareCodes"] = new JArray(filter.WareCodes ?? new System.Collections.Generic.List<string>()),
                ["invCodes"] = new JArray(filter.InvCodes ?? new System.Collections.Generic.List<string>()),
                ["ctrls"] = new JArray(filter.Ctrls ?? new System.Collections.Generic.List<string>()),
                ["keepers"] = new JArray(filter.Keepers ?? new System.Collections.Generic.List<string>()),
                ["locations"] = new JArray(filter.Locations ?? new System.Collections.Generic.List<string>()),
                ["limit"] = filter.Limit,
            }, 90000);
            return reply["rows"] as JArray ?? [];
        }

        /* ------------------------------ ORT（SIM621）报告上传 ------------------------------ */

        /// <summary>
        /// ORT 扫码带出（还原自 C_SIM529 主窗体的联动）：栈板 / 内控 / 工令 / 机种 / 版本 / 品名规格 /
        /// 客户别 / 产品别 / 工号姓名 / 序号 / 是否 ORT 计划内。
        /// 返回响应里的 row；可选表取不到时 row["warnings"] 里会有提示（不影响其它字段）。
        /// </summary>
        public JObject OrtLookup(string barcode, string partNo, string empNo, string internalSr = null,
            string expectedMo = null, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "ortlookup",
                ["barcode"] = barcode ?? "",
                ["partNo"] = partNo ?? "",
                ["empNo"] = empNo ?? "",
                ["internalSr"] = internalSr ?? "",
                ["expectedMo"] = expectedMo ?? "",
            }, timeoutMs);
            return reply["row"] as JObject ?? new JObject();
        }

        /// <summary>ORT Test Report 查询（SIM621，返回行里带 ROWID_STR，供上传回写/签核定位）</summary>
        public JArray OrtQuery(string partNo, string testProject, string palletNo, string testUser,
            string dateFrom, string dateTo, int limit = 300, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "ortquery",
                ["partNo"] = partNo ?? "",
                ["testProject"] = testProject ?? "",
                ["palletNo"] = palletNo ?? "",
                ["testUser"] = testUser ?? "",
                ["dateFrom"] = dateFrom ?? "",
                ["dateTo"] = dateTo ?? "",
                ["limit"] = limit,
            }, timeoutMs);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>主窗口（TMASTERFM）的多条件查询：机种/工令/项目/人员/外控/内控/日期，可只看已上传</summary>
        public JArray ElabQuery(string partNo, string moNo, string testProject, string testUser,
            string barCode, string internalSr, string dateFrom, string dateTo, bool uploadedOnly,
            int limit = 1000, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "elabquery",
                ["partNo"] = partNo ?? "",
                ["moNo"] = moNo ?? "",
                ["testProject"] = testProject ?? "",
                ["testUser"] = testUser ?? "",
                ["barCode"] = barCode ?? "",
                ["internalSr"] = internalSr ?? "",
                ["dateFrom"] = dateFrom ?? "",
                ["dateTo"] = dateTo ?? "",
                ["uploadedOnly"] = uploadedOnly,
                ["limit"] = limit,
            }, timeoutMs);
            return reply["rows"] as JArray ?? [];
        }

        /// <summary>
        /// 新增一笔 SIM621（row 里带 seqNo = 逐笔新增，不带 = 整批新增）。
        /// 返回影响行数，顺带带出用了哪个序号（整批新增时为 0）。
        /// </summary>
        public int OrtInsert(JObject row, out int seqNo, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject { ["op"] = "ortinsert", ["row"] = row }, timeoutMs);
            seqNo = reply.Value<int?>("seqNo") ?? 0;
            return reply.Value<int?>("affected") ?? 0;
        }

        /// <summary>报告上传后回写 SIM621（文件名/版本/共享路径/上传人员/完成日期/测试结果），按 ROWID 定位</summary>
        public int OrtUpdateReport(string rowId, string fileName, string fileVer, string filePath,
            string uploadUser, string endDate, string result, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "ortupdatereport",
                ["rowId"] = rowId ?? "",
                ["fileName"] = fileName ?? "",
                ["fileVer"] = fileVer ?? "",
                ["filePath"] = filePath ?? "",
                ["uploadUser"] = uploadUser ?? "",
                ["endDate"] = endDate ?? "",
                ["result"] = result ?? "",
            }, timeoutMs);
            return reply.Value<int?>("affected") ?? 0;
        }

        /// <summary>主窗口修改：内控/外控/处置/数量/开始日期/周期/测试人员，按 ROWID 定位</summary>
        public int ElabUpdate(string rowId, string internalSr, string barCode, string updUser,
            string dispose, string qty, string startDate, string dateCode, string testUser,
            int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "elabupdate",
                ["rowId"] = rowId ?? "",
                ["internalSr"] = internalSr ?? "",
                ["barCode"] = barCode ?? "",
                ["updUser"] = updUser ?? "",
                ["dispose"] = dispose ?? "",
                ["qty"] = qty ?? "",
                ["startDate"] = startDate ?? "",
                ["dateCode"] = dateCode ?? "",
                ["testUser"] = testUser ?? "",
            }, timeoutMs);
            return reply.Value<int?>("affected") ?? 0;
        }

        /// <summary>主窗口删除：按 ROWID 删除一笔 SIM621</summary>
        public int ElabDelete(string rowId, int timeoutMs = 30000)
        {
            JObject reply = Send(new JObject
            {
                ["op"] = "elabdelete",
                ["rowId"] = rowId ?? "",
            }, timeoutMs);
            return reply.Value<int?>("affected") ?? 0;
        }

        /// <summary>
        /// 呈核：调库里的 SEND_ORT_SIM621。过程里抛的原话（例如「該單據已簽核!」）
        /// 会以 SapException 抛上来，Message 里带 ORA- 码，调用方原样显示即可。
        /// </summary>
        public void OrtSignOff(string rowId, string partNo, string product, int timeoutMs = 30000)
        {
            _ = Send(new JObject
            {
                ["op"] = "ortsignoff",
                ["rowId"] = rowId ?? "",
                ["partNo"] = partNo ?? "",
                ["product"] = product ?? "",
            }, timeoutMs);
        }

        /// <summary>改数据库密码</summary>
        public void ChangePassword(string oldPassword, string newPassword, int timeoutMs = 30000)
        {
            _ = Send(new JObject
            {
                ["op"] = "changePassword",
                ["oldPass"] = oldPassword ?? "",
                ["newPass"] = newPassword ?? "",
            }, timeoutMs);
        }

        private void Kill()
        {
            try
            {
                if (_process != null && !_process.HasExited)
                {
                    _process.Kill();
                }
            }
            catch
            {
                // 杀掉失败不影响后续（下次调用会重新拉起）
            }
            _process?.Dispose();
            _process = null;
            _stdin = null;
            _stdout = null;
            CurrentUser = "";
        }

        public void Dispose()
        {
            lock (_gate)
            {
                try
                {
                    if (_process != null && !_process.HasExited)
                    {
                        _stdin?.WriteLine("{\"op\":\"quit\"}");
                        if (!_process.WaitForExit(2000))
                        {
                            _process.Kill();
                        }
                    }
                }
                catch
                {
                    // 退出流程不抛
                }
                finally
                {
                    _process?.Dispose();
                    _process = null;
                    _stdin = null;
                    _stdout = null;
                    CurrentUser = "";
                }
            }
        }
    }

    /// <summary>SIM44 访问异常（Code 对应桥接程序给出的分类：auth / net / expired / dup / notfound …）</summary>
    public sealed class SapException : Exception
    {
        public SapException(string code, string message) : base(message)
        {
            Code = code ?? "";
        }

        public string Code { get; }

        /// <summary>出错时桥接程序回传的 SQL（只用于写日志/排障，不弹给用户）</summary>
        public string Detail { get; set; } = "";

        /// <summary>账号或密码不对</summary>
        public bool IsAuth => Code == "auth" || Code == "expired";

        /// <summary>连不上数据库服务器</summary>
        public bool IsNetwork => Code == "net";

        /// <summary>没有桥接程序 / 客户端环境不对</summary>
        public bool IsEnvironment => Code is "nobridge" or "noadapter" or "crashed" or "badreply" or "timeout";
    }
}
