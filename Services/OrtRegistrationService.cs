using NLog;
using ORT一键报告.Models;
using ORT一键报告.Services.Sap;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 「登记 SAP和BAP 测试记录」（SIM621）的编排层：把领用/计划字段拼成请求 → 用条码查 SAP和BAP 带出栈板/内控/版本…
    /// → 校验 → 写库 → 把 ORT_NO 与登记时间回填到领用/计划行。
    ///
    /// 对应老程式 C_SIM529 的「新增」流程（选类别/项目 → 外控条码回车带出 → 选处置结果 → 开始时间 →
    /// 测试人员 → 数量 → 确认），SQL 见 docs/legacy-sql/C_SIM529.txt。
    ///
    /// 约定：登记失败不影响主记录保存；这里只回报结论，由调用方提示与记录。
    /// </summary>
    public sealed class OrtRegistrationService
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly SapService _sap;
        private readonly IPermissionService _permission;

        public OrtRegistrationService(SapService sap, IPermissionService permission)
        {
            _sap = sap;
            _permission = permission;
        }

        /// <summary>
        /// 确保已登录：先试本机保存的凭据，不行就弹登录框（owner 做属主）。返回 false 表示放弃。
        /// </summary>
        public bool EnsureLogin(Window owner)
        {
            if (_sap.IsLoggedIn)
            {
                return true;
            }
            if (_sap.TryAutoLogin(out _))
            {
                return true;
            }
            Window login = new Plans.Views.WindowSapLogin(_sap);
            if (owner != null && owner.IsVisible)
            {
                login.Owner = owner;
            }
            return login.ShowDialog() == true;
        }

        /// <summary>
        /// 把一对「领用 + 计划」拼成 SIM621 请求。SN 有多行时只取第一行（一份报告对应一个栈板）。
        /// 拼不出来时返回 null 并给出原因。
        /// </summary>
        public OrtRecordRequest BuildRequest(Requisition requisition, Plan plan, SapSettings settings,
            out string error)
        {
            error = "";
            settings ??= new SapSettings();
            string sn = FirstLine(requisition?.SN);
            string model = FirstNonEmpty(plan?.ModelName, requisition?.ModelName);
            if (string.IsNullOrWhiteSpace(sn))
            {
                error = "这条记录没有 S/N（外控条码），无法登记测试记录";
                return null;
            }
            if (string.IsNullOrWhiteSpace(model))
            {
                error = "这条记录没有机种，无法登记测试记录";
                return null;
            }

            DateTime? start = plan?.StartDate ?? requisition?.RequisitionDate;
            var request = new OrtRecordRequest
            {
                BarCode = sn,
                PartNo = model,
                // SIM621.MO_NO 是 MES 工令（领退表 WorkOrder / SIM94 带出的 MO），
                // 不是回线 RT 工令；ReturnRtOrder 只用于计划↔领退配对。
                MoNo = FirstNonEmpty(requisition?.WorkOrder, plan?.JobNo),
                Product = OrtRecordRules.ProductOf(plan?.Stage),
                TestType = string.IsNullOrWhiteSpace(settings.OrtTestType) ? "Reliability" : settings.OrtTestType,
                TestProject = plan?.TestItem ?? "",
                Dispose = OrtRecordRules.DisposeOf(requisition?.Disposition),
                Qty = FirstNonEmpty(plan?.SampleSize, requisition?.OutQty),
                StartDate = start?.ToString("yyyyMMdd") ?? "",
                TestUser = !string.IsNullOrWhiteSpace(settings.OrtTestUser)
                    ? settings.OrtTestUser.Trim()
                    : ResolveTester(plan?.Owner, settings),
                DivisionCode = string.IsNullOrWhiteSpace(settings.OrtDivisionCode) ? "H" : settings.OrtDivisionCode,
                PartVer = requisition?.Rev ?? "",
                UpdUser = ResolveUpdUser(_sap.IdentityUser, _permission.CurrentUser, _sap.CurrentUser)
            };
            request.DateCode = start.HasValue ? OrtRecordRules.WeekCodeOf(start.Value) : "";
            return request;
        }

        /// <summary>
        /// SIM621.UPD_USER 是 VARCHAR2(8)，原程式写的是个人工号（例如 22400616）。
        /// 程序登录名经门户登录后可能是显示名（例如 "Lucas Li(B 李志斌)"），直接写会超长（ORA-12899）。
        /// 所以优先用 SAP和BAP 登录验证通过的个人工号，其次才是本地登录账号 / 共用账号里不超过 8 个 ASCII 字符的值。
        /// </summary>
        internal static string ResolveUpdUser(string sapIdentity, string operatorName, string dbUser)
        {
            foreach (string candidate in new[] { sapIdentity, operatorName, dbUser })
            {
                string value = (candidate ?? "").Trim();
                if (value.Length > 0 && value.Length <= 8 && value.All(c => c <= 127))
                {
                    return value;
                }
            }
            return "";
        }

        /// <summary>
        /// 用条码把 SAP和BAP 里的栈板/内控/工令/版本/品名规格/客户/产品别补齐（查不到就保留原值）。
        /// </summary>
        public (bool ok, string message) FillFromSap(OrtRecordRequest request, OrtLookupResult selectedLookup = null)
        {
            if (request == null)
            {
                return (false, "没有要登记的内容");
            }
            try
            {
                // 已经由上一步选好 SIM94 行的，直接复用，避免再次查询或回退到默认正常行；
                // 手工登记则按 request.MoNo 让桥接在同条码多行中选对应的工令行。
                OrtLookupResult lookup = selectedLookup
                    ?? _sap.LookupOrt(request.BarCode, request.PartNo, request.TestUser, null, request.MoNo);
                if (!string.IsNullOrWhiteSpace(lookup.PalletNo))
                {
                    request.PalletNo = lookup.PalletNo;
                }
                if (!string.IsNullOrWhiteSpace(lookup.InternalSr))
                {
                    request.InternalSr = lookup.InternalSr;
                }
                if (!string.IsNullOrWhiteSpace(lookup.MoNo)
                    && (selectedLookup != null || lookup.ExpectedMoMatched || string.IsNullOrWhiteSpace(request.MoNo)))
                {
                    request.MoNo = lookup.MoNo.Trim();
                }
                if (!string.IsNullOrWhiteSpace(lookup.PartNo) && string.IsNullOrWhiteSpace(request.PartNo))
                {
                    request.PartNo = lookup.PartNo;
                }
                if (!string.IsNullOrWhiteSpace(lookup.PartVer))
                {
                    request.PartVer = lookup.PartVer;
                }
                request.PartName = lookup.PartName;
                request.CustName = lookup.CustName;
                request.ProdType = lookup.ProdType;
                if (lookup.SeqNo > 0)
                {
                    request.SeqNo = lookup.SeqNo.ToString();
                }
                if (!string.IsNullOrWhiteSpace(lookup.Week))
                {
                    request.DateCode = lookup.Week;
                }
                if (lookup.Warnings.Count > 0)
                {
                    _logger.Info($"登记测试记录带出时的提示：{string.Join("；", lookup.Warnings)}");
                    return (true, string.Join("；", lookup.Warnings));
                }
                if (!lookup.OrtPlanned)
                {
                    return (true, "SAP和BAP 的 ORT 排程里没有查到这条工令（SIM94_YN='Y'），若确认要登记可继续。");
                }
                return (true, "");
            }
            catch (SapException ex)
            {
                _logger.Warn($"查 SAP和BAP 带出信息失败：{ex.Message}");
                return (false, "查 SAP和BAP 带出信息失败：" + ex.Message);
            }
        }

        /// <summary>
        /// 登记一笔：先补齐带出信息 → 必填校验 → 查重（同栈板+同工令）→ 插入。
        /// 返回 (是否成功, 提示)；成功时 request 里的 PalletNo/SeqNo 已回填。
        /// </summary>
        public (bool ok, string message) Register(OrtRecordRequest request, bool skipIfExists = true,
            OrtLookupResult selectedLookup = null)
        {
            if (request == null)
            {
                return (false, "没有要登记的内容");
            }
            try
            {
                (bool fillOk, string fillMessage) = FillFromSap(request, selectedLookup);
                if (!fillOk)
                {
                    return (false, fillMessage);
                }

                string missing = OrtRecordRules.ValidateForRegister(request);
                if (!string.IsNullOrEmpty(missing))
                {
                    return (false, missing);
                }

                if (skipIfExists && Exists(request))
                {
                    return (true, $"这笔已经登记过（ORT_NO={request.PalletNo}），跳过。");
                }

                int affected = _sap.InsertOrtRecord(request, out int seqNo);
                if (affected <= 0)
                {
                    return (false, "SAP和BAP 没有写入任何数据，请核对字段后再试。");
                }
                if (seqNo > 0)
                {
                    request.SeqNo = seqNo.ToString();
                }
                _logger.Info($"SAP和BAP 测试记录登记成功：{request.BarCode} / 工令 {request.MoNo} / ORT_NO {request.PalletNo}"
                             + $" / 项目 {request.TestProject} / 处置 {request.Dispose}");
                return (true, fillMessage);
            }
            catch (SapException ex)
            {
                _logger.Error($"登记 SAP和BAP 测试记录失败：{ex.Message}");
                return (false, ex.Message);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "登记 SAP和BAP 测试记录失败");
                return (false, ex.Message);
            }
        }

        /// <summary>查重：同一个栈板 + 同一个工令已经有记录就认为登记过</summary>
        private bool Exists(OrtRecordRequest request)
        {
            if (string.IsNullOrWhiteSpace(request.PalletNo))
            {
                return false;
            }
            try
            {
                List<OrtReportRecord> rows = _sap.QueryOrtRecords("", "", request.PalletNo, "", "", "", 50);
                string key = OrtRecordRules.DuplicateKey(request.PalletNo, request.MoNo);
                return rows.Any(row => OrtRecordRules.DuplicateKey(row.PalletNo, row.MoNo) == key);
            }
            catch (Exception ex)
            {
                // 查重失败不拦路：宁可多一条，也不让用户登记不了（真正的重复由 SAP和BAP 那边报）
                _logger.Warn($"登记前查重失败，继续登记：{ex.Message}");
                return false;
            }
        }

        /// <summary>计划表「负责人」→ 工号（设置里一行一个 名字=工号）；对不上返回空串让用户填</summary>
        private static string ResolveTester(string owner, SapSettings settings)
        {
            if (string.IsNullOrWhiteSpace(owner))
            {
                return "";
            }
            string map = settings?.OrtTesterMap ?? "";
            foreach (string pair in map.Split(new[] { ';', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                int index = pair.IndexOf('=');
                if (index <= 0)
                {
                    continue;
                }
                string name = pair.Substring(0, index).Trim();
                string empNo = pair.Substring(index + 1).Trim();
                if (name.Length == 0 || empNo.Length == 0)
                {
                    continue;
                }
                if (owner.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return empNo;
                }
            }
            // 本身就像工号（全数字）就直接用
            string trimmed = owner.Trim();
            return trimmed.All(char.IsDigit) ? trimmed : "";
        }

        private static string FirstLine(string text)
        {
            return (text ?? "").Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(item => item.Trim())
                .FirstOrDefault(item => item.Length > 0) ?? "";
        }

        private static string FirstNonEmpty(params string[] values)
        {
            foreach (string value in values ?? Array.Empty<string>())
            {
                if (!string.IsNullOrWhiteSpace(value))
                {
                    return value.Trim();
                }
            }
            return "";
        }
    }
}
