using NLog;
using ORT一键报告.Models;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace ORT一键报告.Services
{
    /// <summary>备用验证网址要求的图形验证码（字节 + MIME 类型）</summary>
    public sealed class BackupCaptchaImage
    {
        public byte[] Bytes { get; set; }
        public string ContentType { get; set; }
    }

    /// <summary>提交备用验证网址登录后的结果分类</summary>
    public enum BackupLoginResultKind
    {
        /// <summary>验证通过</summary>
        Success,
        /// <summary>仍停留在登录页，需要（重新）输入验证码</summary>
        CaptchaRequired,
        /// <summary>站点明确拒绝（账号/密码/网域错误、账号被锁或停用等）</summary>
        InvalidCredentials,
        /// <summary>网络、服务端或页面无法识别等非凭据问题</summary>
        ServiceError
    }

    /// <summary>一次提交备用验证网址登录的结果</summary>
    public sealed class BackupLoginResult
    {
        public BackupLoginResultKind Kind { get; set; }
        /// <summary>给用户看的提示（站点提示优先）</summary>
        public string Message { get; set; }
    }

    /// <summary>
    /// 一次备用网址验证的会话（一个独立的 HttpClient + CookieContainer）。
    /// 登录页每次提交失败都会换发新的 JSESSIONID 与表单 TOKEN，并把新表单（含验证码地址）回显在响应里，
    /// 所以这里保存最近一次解析到的表单信息，重试时用新的 TOKEN 与新会话取新验证码。
    /// </summary>
    public sealed class PortalBackupLoginAttempt : IDisposable
    {
        internal PortalBackupLoginAttempt(HttpClient client, Uri pageUri)
        {
            Client = client;
            PageUri = pageUri;
        }

        internal HttpClient Client { get; }
        internal SimpleCookieJar Cookies { get; } = new();
        internal Uri LoginUri { get; private set; }
        internal Uri CaptchaImageUri { get; private set; }
        internal Dictionary<string, string> HiddenFields { get; } = new(StringComparer.OrdinalIgnoreCase);
        internal string LoginNameField { get; private set; } = "loginName";
        internal string PasswordField { get; private set; } = "password";
        internal string CaptchaFieldName { get; private set; } = "captchaNum";
        internal bool HasDomainSelect { get; private set; }

        /// <summary>当前页面 URL（解析相对地址与发送 Referer 用）</summary>
        public Uri PageUri { get; private set; }

        /// <summary>当前登录表单是否需要图形验证码</summary>
        public bool RequiresCaptcha { get; private set; }

        /// <summary>登录页上的网域选项</summary>
        public List<BackupLoginDomainOption> Domains { get; private set; } = [];

        /// <summary>网页默认选中的网域（无选中项时按浏览器行为取第一项）</summary>
        public string DefaultDomain { get; private set; } = "";

        internal void Apply(BackupLoginForm form, Uri pageUri)
        {
            PageUri = pageUri ?? PageUri;
            LoginUri = form.Action ?? new Uri(PageUri, "login.do");
            HiddenFields.Clear();
            foreach (KeyValuePair<string, string> pair in form.HiddenFields)
            {
                HiddenFields[pair.Key] = pair.Value;
            }
            LoginNameField = string.IsNullOrWhiteSpace(form.LoginNameField) ? "loginName" : form.LoginNameField;
            PasswordField = string.IsNullOrWhiteSpace(form.PasswordField) ? "password" : form.PasswordField;
            CaptchaFieldName = string.IsNullOrWhiteSpace(form.CaptchaFieldName) ? "captchaNum" : form.CaptchaFieldName;
            CaptchaImageUri = form.CaptchaImageUri;
            RequiresCaptcha = form.RequiresCaptcha;
            HasDomainSelect = form.HasDomainSelect;
            Domains = [.. form.Domains];
            DefaultDomain = form.DefaultDomain ?? "";
        }

        public void Dispose() => Client.Dispose();
    }

    /// <summary>解析出来的登录表单（内部模型，便于单测直接断言）</summary>
    internal sealed class BackupLoginForm
    {
        public Uri Action { get; set; }
        public Dictionary<string, string> HiddenFields { get; } = new(StringComparer.OrdinalIgnoreCase);
        public string LoginNameField { get; set; }
        public string PasswordField { get; set; }
        public string CaptchaFieldName { get; set; }
        public Uri CaptchaImageUri { get; set; }
        public bool RequiresCaptcha { get; set; }
        public bool RequiresOtp { get; set; }
        public bool HasDomainSelect { get; set; }
        public List<BackupLoginDomainOption> Domains { get; } = [];
        public string DefaultDomain { get; set; } = "";
    }

    /// <summary>
    /// 这个站点自己的小 Cookie 罐：按名字保存服务器 Set-Cookie 下发的值，每次请求手工带回 Cookie 头。
    /// 不用 CookieContainer：实测 .NET Framework 的 CookieContainer 在站点登录失败回显
    /// （Set-Cookie 换发新 JSESSIONID、同时重发不带 Path 的 locale）后，会把新 JSESSIONID 错配到路径上，
    /// 导致下一次提交带不上新会话；这里手工管理并手工跟随重定向，行为与浏览器/curl 一致。
    /// </summary>
    internal sealed class SimpleCookieJar
    {
        private readonly Dictionary<string, string> _cookies = new(StringComparer.Ordinal);

        public void StoreFrom(HttpResponseMessage response)
        {
            if (response?.Headers == null || !response.Headers.TryGetValues("Set-Cookie", out IEnumerable<string> values))
            {
                return;
            }
            foreach (string header in values)
            {
                // 同一条头里若用逗号拼了多个 Cookie，只在「逗号后面紧跟 name=」处拆（Expires=Thu, 01 Jan… 的逗号不拆）
                foreach (string piece in Regex.Split(header ?? "", @",(?=\s*[^;,=\s]+=)"))
                {
                    StoreOne(piece);
                }
            }
        }

        private void StoreOne(string setCookie)
        {
            string text = (setCookie ?? "").Trim();
            if (text.Length == 0)
            {
                return;
            }
            string[] parts = text.Split(';');
            string first = parts[0];
            int eq = first.IndexOf('=');
            if (eq <= 0)
            {
                return;
            }
            string name = first.Substring(0, eq).Trim();
            string value = first.Substring(eq + 1).Trim();
            if (name.Length == 0)
            {
                return;
            }
            bool remove = value.Length == 0 || value == "\"\"";
            foreach (string attribute in parts.Skip(1))
            {
                string attr = attribute.Trim();
                if (attr.StartsWith("Max-Age=", StringComparison.OrdinalIgnoreCase))
                {
                    if (int.TryParse(attr.Substring("Max-Age=".Length).Trim(), out int seconds) && seconds <= 0)
                    {
                        remove = true;
                    }
                }
                else if (attr.StartsWith("Expires=", StringComparison.OrdinalIgnoreCase))
                {
                    string expiresText = attr.Substring("Expires=".Length).Trim();
                    if (DateTimeOffset.TryParse(expiresText, CultureInfo.InvariantCulture,
                            DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTimeOffset expires)
                        && expires <= DateTimeOffset.UtcNow)
                    {
                        remove = true;
                    }
                }
            }
            if (remove)
            {
                _cookies.Remove(name);
            }
            else
            {
                _cookies[name] = value;
            }
        }

        public void Apply(HttpRequestMessage request)
        {
            if (_cookies.Count == 0)
            {
                return;
            }
            request.Headers.TryAddWithoutValidation("Cookie",
                string.Join("; ", _cookies.Select(p => p.Key + "=" + p.Value)));
        }
    }

    /// <summary>手工跟随重定向后的响应快照（字节、按 charset 解码的文本、最终地址、状态码、响应头文本）</summary>
    internal sealed class BackupHttpResult
    {
        public HttpStatusCode StatusCode { get; set; }
        public byte[] Bytes { get; set; }
        public string Text { get; set; }
        public Uri FinalUri { get; set; }
        public string ResponseHeaders { get; set; }
        public string MediaType { get; set; }
        public bool IsSuccessStatusCode => (int)StatusCode >= 200 && (int)StatusCode <= 299;
    }

    /// <summary>
    /// 备用验证网址（Agentflow WebAgenda 门户）的最小登录客户端：
    /// 取登录页 → 解析隐藏 TOKEN / 表单动作 / 网域选项 / 验证码图片地址 → 取图形验证码（字节）→
    /// 提交登录 → 根据回显页面判断是成功、验证码要重输，还是账号密码错误。
    /// 只做协议，不碰数据库和界面；账号、密码由调用方传入。
    /// </summary>
    public class PortalBackupClient
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private readonly Func<HttpMessageHandler> _handlerFactory;

        private const string UserAgent =
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/158.0.0.0 Safari/537.36 Edg/158.0.0.0";

        static PortalBackupClient()
        {
            try
            {
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            }
            catch
            {
                // 老系统上设不了就交给系统默认
            }
        }

        public PortalBackupClient()
        {
        }

        /// <summary>单测注入假消息处理器用；正式运行走无参构造（真实 HttpClientHandler + CookieContainer）</summary>
        internal PortalBackupClient(Func<HttpMessageHandler> handlerFactory)
        {
            _handlerFactory = handlerFactory;
        }

        private HttpClient CreateClient()
        {
            HttpMessageHandler handler;
            if (_handlerFactory != null)
            {
                handler = _handlerFactory();
            }
            else
            {
                handler = new HttpClientHandler
                {
                    // Cookie 与重定向都由本类手工处理（见 SimpleCookieJar / SendAsync）
                    UseCookies = false,
                    AllowAutoRedirect = false,
                    AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate
                };
            }
            HttpClient client = new(handler, disposeHandler: true) { Timeout = TimeSpan.FromSeconds(30) };
            client.DefaultRequestHeaders.TryAddWithoutValidation("User-Agent", UserAgent);
            client.DefaultRequestHeaders.TryAddWithoutValidation("Accept",
                "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8");
            client.DefaultRequestHeaders.TryAddWithoutValidation("Accept-Language", "zh-TW,zh;q=0.9,en;q=0.8");
            return client;
        }

        /// <summary>
        /// 发送一个请求并手工跟随最多 10 次重定向：每一跳都把响应下发的 Cookie 收进会话罐、下一跳通过 Cookie 头带回；
        /// 303/302/301 按浏览器行为改用 GET 且不带原请求体。返回时响应已读完释放（快照在 <see cref="BackupHttpResult"/> 里）。
        /// </summary>
        private static async Task<BackupHttpResult> SendAsync(PortalBackupLoginAttempt attempt, HttpMethod method,
            Uri uri, string body, Uri referer, string origin, CancellationToken ct)
        {
            Uri current = uri;
            Uri currentReferer = referer;
            HttpMethod currentMethod = method;
            string currentBody = body;
            for (int redirects = 0; ; redirects++)
            {
                using HttpRequestMessage request = new(currentMethod, current);
                if (currentReferer != null)
                {
                    request.Headers.Referrer = currentReferer;
                }
                if (redirects == 0 && !string.IsNullOrWhiteSpace(origin))
                {
                    request.Headers.TryAddWithoutValidation("Origin", origin);
                }
                if (currentBody != null)
                {
                    request.Content = new ByteArrayContent(Encoding.UTF8.GetBytes(currentBody));
                    request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/x-www-form-urlencoded");
                }
                attempt.Cookies.Apply(request);

                using HttpResponseMessage response = await attempt.Client.SendAsync(request, ct).ConfigureAwait(false);
                attempt.Cookies.StoreFrom(response);
                byte[] bytes = await response.Content.ReadAsByteArrayAsync().ConfigureAwait(false);
                int code = (int)response.StatusCode;
                bool isRedirect = code == 301 || code == 302 || code == 303 || code == 307 || code == 308;
                if (isRedirect && response.Headers.Location != null && redirects < 10)
                {
                    Uri next = response.Headers.Location.IsAbsoluteUri
                        ? response.Headers.Location
                        : new Uri(current, response.Headers.Location);
                    currentReferer = current;
                    current = next;
                    if (code != 307 && code != 308)
                    {
                        currentMethod = HttpMethod.Get;
                        currentBody = null;
                    }
                    continue;
                }
                StringBuilder headerText = new();
                foreach (KeyValuePair<string, IEnumerable<string>> h in response.Headers)
                {
                    headerText.Append(h.Key).Append(": ").AppendLine(string.Join(" | ", h.Value));
                }
                return new BackupHttpResult
                {
                    StatusCode = response.StatusCode,
                    Bytes = bytes,
                    Text = DecodeHtml(response, bytes),
                    FinalUri = current,
                    ResponseHeaders = headerText.ToString(),
                    MediaType = response.Content.Headers.ContentType?.MediaType
                };
            }
        }

        /* ###############################  取登录页  ################################ */

        /// <summary>
        /// 打开备用网址登录页并解析表单。返回的会话由调用方负责释放（成功登录或放弃时 Dispose）。
        /// 失败抛 <see cref="PortalAuthException"/>（ServiceError）。
        /// </summary>
        public async Task<PortalBackupLoginAttempt> ConnectAsync(string url, CancellationToken ct = default)
        {
            if (!Uri.TryCreate((url ?? "").Trim(), UriKind.Absolute, out Uri pageUri)
                || (pageUri.Scheme != Uri.UriSchemeHttp && pageUri.Scheme != Uri.UriSchemeHttps))
            {
                throw new PortalAuthException(PortalLoginStatus.ServiceError, "备用验证网址格式不正确（需要 http/https 完整地址）");
            }

            HttpClient client = CreateClient();
            PortalBackupLoginAttempt attempt = new(client, pageUri);
            try
            {
                _logger.Info($"打开备用验证网址：{pageUri}");
                BackupHttpResult response = await SendAsync(attempt, HttpMethod.Get, pageUri, null, null, null, ct)
                    .ConfigureAwait(false);
                string html = response.Text;
                if (!response.IsSuccessStatusCode)
                {
                    throw new PortalAuthException(PortalLoginStatus.ServiceError,
                        $"备用网址返回 HTTP {(int)response.StatusCode}");
                }
                Uri finalUri = response.FinalUri ?? pageUri;
                BackupLoginForm form = ParseLoginForm(html, finalUri);
                if (form == null)
                {
                    throw new PortalAuthException(PortalLoginStatus.ServiceError,
                        "备用网址返回的页面里没有登录表单，无法用它验证身份");
                }
                attempt.Apply(form, finalUri);
                _logger.Info($"备用网址登录页解析完成：需要验证码={attempt.RequiresCaptcha}，网域选项={attempt.Domains.Count} 个");
                return attempt;
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested)
            {
                attempt.Dispose();
                throw;
            }
            catch (PortalAuthException)
            {
                attempt.Dispose();
                throw;
            }
            catch (Exception ex)
            {
                attempt.Dispose();
                _logger.Warn(ex, "打开备用验证网址失败");
                throw new PortalAuthException(PortalLoginStatus.ServiceError,
                    $"连不上备用网址（{pageUri.Host}）：{ex.Message}");
            }
        }

        /* ###############################  验证码图片  ################################ */

        /// <summary>用当前会话取一张新的图形验证码（每次请求带随机参数，避免浏览器/代理缓存旧图）</summary>
        public async Task<BackupCaptchaImage> LoadCaptchaAsync(PortalBackupLoginAttempt attempt, CancellationToken ct = default)
        {
            if (attempt == null)
            {
                throw new PortalAuthException(PortalLoginStatus.ServiceError, "备用网址验证会话不存在");
            }
            Uri captchaUri = attempt.CaptchaImageUri;
            if (captchaUri == null)
            {
                throw new PortalAuthException(PortalLoginStatus.ServiceError, "备用网址登录页要求验证码，但没有找到验证码图片地址");
            }
            string separator = string.IsNullOrEmpty(captchaUri.Query) ? "?" : "&";
            Uri requestUri = new(captchaUri.AbsoluteUri + separator + "random=" + Guid.NewGuid().ToString("N"));
            try
            {
                BackupHttpResult response = await SendAsync(attempt, HttpMethod.Get, requestUri, null, attempt.PageUri, null, ct)
                    .ConfigureAwait(false);
                byte[] bytes = response.Bytes;
                string mediaType = response.MediaType;
                string imageType = DetectImageContentType(bytes, mediaType);
                if (!response.IsSuccessStatusCode || imageType == null)
                {
                    throw new PortalAuthException(PortalLoginStatus.ServiceError,
                        $"读取备用网址验证码失败（HTTP {(int)response.StatusCode}）");
                }
                return new BackupCaptchaImage { Bytes = bytes, ContentType = imageType };
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested)
            {
                throw;
            }
            catch (PortalAuthException)
            {
                throw;
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "读取备用网址验证码失败");
                throw new PortalAuthException(PortalLoginStatus.ServiceError, "读取备用网址验证码失败：" + ex.Message);
            }
        }

        /* ###############################  提交登录  ################################ */

        /// <summary>
        /// 提交登录表单（隐藏字段原样带回，账号/密码/网域/验证码按浏览器表单字段名提交）。
        /// 网络/服务异常统一折算为 <see cref="BackupLoginResultKind.ServiceError"/>，由调用方决定怎么提示。
        /// </summary>
        public async Task<BackupLoginResult> SubmitAsync(PortalBackupLoginAttempt attempt, string account,
            string password, string captcha, string domainName, CancellationToken ct = default)
        {
            if (attempt == null)
            {
                return new BackupLoginResult { Kind = BackupLoginResultKind.ServiceError, Message = "备用网址验证会话不存在" };
            }
            try
            {
                List<KeyValuePair<string, string>> fields = [];
                foreach (KeyValuePair<string, string> pair in attempt.HiddenFields)
                {
                    fields.Add(pair);
                }
                SetField(fields, attempt.LoginNameField, account ?? "");
                SetField(fields, attempt.PasswordField, password ?? "");
                if (attempt.HasDomainSelect)
                {
                    SetField(fields, "domainName", domainName ?? "");
                }
                if (attempt.RequiresCaptcha)
                {
                    SetField(fields, attempt.CaptchaFieldName, (captcha ?? "").Trim());
                }

                string formBody;
                using (FormUrlEncodedContent content = new(fields))
                {
                    formBody = await content.ReadAsStringAsync().ConfigureAwait(false);
                }
                BackupHttpResult response = await SendAsync(attempt, HttpMethod.Post, attempt.LoginUri, formBody,
                    attempt.PageUri, attempt.LoginUri.GetLeftPart(UriPartial.Authority), ct).ConfigureAwait(false);
                string html = response.Text;
                _logger.Info($"备用网址提交登录：账号={account?.Trim()}，HTTP {(int)response.StatusCode}，"
                    + $"最终地址={response.FinalUri?.AbsoluteUri}，验证码={(string.IsNullOrWhiteSpace(captcha) ? "未填" : "已填")}，网域={domainName}");

                if (!response.IsSuccessStatusCode)
                {
                    int code = (int)response.StatusCode;
                    if (code == 401 || code == 403)
                    {
                        return new BackupLoginResult { Kind = BackupLoginResultKind.InvalidCredentials, Message = "备用网址拒绝了本次登录" };
                    }
                    return new BackupLoginResult { Kind = BackupLoginResultKind.ServiceError, Message = $"备用网址返回 HTTP {code}" };
                }

                if (LooksLikeErrorPage(html))
                {
                    return new BackupLoginResult { Kind = BackupLoginResultKind.ServiceError, Message = "备用网址返回了错误页面，请稍后再试" };
                }

                Uri finalUri = response.FinalUri ?? attempt.LoginUri;
                BackupLoginForm form = ParseLoginForm(html, finalUri);
                string toast = ExtractToastMessage(html);
                if (form != null)
                {
                    // 服务端每次提交失败都会换新会话，并把新 TOKEN 表单回显在响应里；先更新再判断，保证重试取到的验证码属于新会话
                    attempt.Apply(form, finalUri);
                    if (form.RequiresOtp)
                    {
                        return new BackupLoginResult
                        {
                            Kind = BackupLoginResultKind.ServiceError,
                            Message = "备用网址要求额外的动态验证码（OTP），暂时无法在这里完成验证"
                        };
                    }
                    if (!string.IsNullOrWhiteSpace(toast))
                    {
                        if (IsCaptchaErrorMessage(toast) || IsSessionExpiredMessage(toast))
                        {
                            return new BackupLoginResult { Kind = BackupLoginResultKind.CaptchaRequired, Message = toast };
                        }
                        if (attempt.RequiresCaptcha && string.IsNullOrWhiteSpace(captcha))
                        {
                            return new BackupLoginResult { Kind = BackupLoginResultKind.CaptchaRequired, Message = "请输入验证码" };
                        }
                        return new BackupLoginResult { Kind = BackupLoginResultKind.InvalidCredentials, Message = toast };
                    }
                    if (attempt.RequiresCaptcha && string.IsNullOrWhiteSpace(captcha))
                    {
                        return new BackupLoginResult { Kind = BackupLoginResultKind.CaptchaRequired, Message = "请输入验证码" };
                    }
                    return new BackupLoginResult
                    {
                        Kind = BackupLoginResultKind.InvalidCredentials,
                        Message = "备用网址未通过验证，请检查账号、密码或登录网域"
                    };
                }

                // 没有登录表单了：正常情况是登录成功被重定向到门户主页；登录页残片仍按未通过处理
                if (LooksLikeLoginPage(html))
                {
                    return new BackupLoginResult
                    {
                        Kind = string.IsNullOrWhiteSpace(toast) ? BackupLoginResultKind.InvalidCredentials : BackupLoginResultKind.CaptchaRequired,
                        Message = toast ?? "备用网址未通过验证，请检查账号、密码或登录网域"
                    };
                }
                _logger.Info("备用网址验证通过");
                return new BackupLoginResult { Kind = BackupLoginResultKind.Success, Message = "" };
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested)
            {
                throw;
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "提交备用网址验证失败");
                return new BackupLoginResult { Kind = BackupLoginResultKind.ServiceError, Message = "提交备用网址验证失败：" + ex.Message };
            }
        }

        private static void SetField(List<KeyValuePair<string, string>> fields, string name, string value)
        {
            fields.RemoveAll(p => string.Equals(p.Key, name, StringComparison.OrdinalIgnoreCase));
            fields.Add(new KeyValuePair<string, string>(name, value ?? ""));
        }

        /* ###############################  页面解析  ################################ */

        /// <summary>
        /// 从登录页 HTML 里找含 loginName + password 输入框的表单并解析。
        /// 只处理常规服务端渲染表单（这个站点就是），解析前先去掉 HTML 注释，避免把注释掉的旧控件当真。
        /// </summary>
        internal static BackupLoginForm ParseLoginForm(string html, Uri pageUri)
        {
            if (string.IsNullOrWhiteSpace(html) || pageUri == null)
            {
                return null;
            }
            string cleaned = StripHtmlComments(html);
            MatchCollection forms = Regex.Matches(cleaned, @"<form\b[^>]*>[\s\S]*?</form>", RegexOptions.IgnoreCase);
            foreach (Match match in forms)
            {
                string formText = match.Value;
                Match formTagMatch = Regex.Match(formText, @"^<form\b[^>]*>", RegexOptions.IgnoreCase);
                string formTag = formTagMatch.Success ? formTagMatch.Value : "";
                List<string> inputTags = [];
                Dictionary<string, string> inputByName = new(StringComparer.OrdinalIgnoreCase);
                foreach (Match input in Regex.Matches(formText, @"<input\b[^>]*>", RegexOptions.IgnoreCase))
                {
                    string name = GetAttribute(input.Value, "name");
                    if (string.IsNullOrWhiteSpace(name))
                    {
                        continue;
                    }
                    inputTags.Add(input.Value);
                    if (!inputByName.ContainsKey(name))
                    {
                        inputByName[name] = input.Value;
                    }
                }
                if (!inputByName.ContainsKey("loginName") || !inputByName.ContainsKey("password"))
                {
                    continue;
                }

                BackupLoginForm form = new()
                {
                    Action = ResolveUri(pageUri, GetAttribute(formTag, "action")),
                    LoginNameField = GetAttribute(inputByName["loginName"], "name"),
                    PasswordField = GetAttribute(inputByName["password"], "name")
                };
                foreach (string input in inputTags)
                {
                    if (!string.Equals(GetAttribute(input, "type"), "hidden", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    string name = GetAttribute(input, "name");
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        form.HiddenFields[name] = GetAttribute(input, "value") ?? "";
                    }
                }

                // 验证码：页面渲染了 captchaNum 输入框或名为 captcha* 的图片，就认为这个网址需要图形验证码
                if (inputByName.TryGetValue("captchaNum", out string captchaInput))
                {
                    form.CaptchaFieldName = GetAttribute(captchaInput, "name") ?? "captchaNum";
                }
                foreach (Match img in Regex.Matches(formText, @"<img\b[^>]*>", RegexOptions.IgnoreCase))
                {
                    string id = GetAttribute(img.Value, "id");
                    string src = GetAttribute(img.Value, "src");
                    if (string.IsNullOrWhiteSpace(src))
                    {
                        continue;
                    }
                    if (string.Equals(id, "captchaImg", StringComparison.OrdinalIgnoreCase)
                        || src.IndexOf("captcha", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        form.CaptchaImageUri = ResolveUri(pageUri, src);
                        if (form.CaptchaImageUri != null)
                        {
                            break;
                        }
                    }
                }
                form.RequiresCaptcha = form.CaptchaFieldName != null || form.CaptchaImageUri != null;
                form.RequiresOtp = inputByName.ContainsKey("authenticator");

                // 登录网域下拉（多 AD 站点才有）：name="domainName"
                Match selectMatch = Regex.Match(formText, @"<select\b[^>]*>[\s\S]*?</select>", RegexOptions.IgnoreCase);
                foreach (Match select in Regex.Matches(formText, @"<select\b[^>]*>[\s\S]*?</select>", RegexOptions.IgnoreCase))
                {
                    Match openTag = Regex.Match(select.Value, @"^<select\b[^>]*>", RegexOptions.IgnoreCase);
                    if (!string.Equals(GetAttribute(openTag.Value, "name"), "domainName", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    selectMatch = select;
                    form.HasDomainSelect = true;
                    bool anySelected = false;
                    foreach (Match option in Regex.Matches(select.Value, @"<option\b([^>]*)>([\s\S]*?)</option>", RegexOptions.IgnoreCase))
                    {
                        string optionTag = option.Groups[1].Value;
                        string text = CleanInnerText(option.Groups[2].Value);
                        string value = GetAttribute(optionTag, "value") ?? text;
                        form.Domains.Add(new BackupLoginDomainOption { Value = value ?? "", Text = text ?? "" });
                        if (Regex.IsMatch(optionTag, @"\bselected\b", RegexOptions.IgnoreCase))
                        {
                            form.DefaultDomain = value ?? "";
                            anySelected = true;
                        }
                    }
                    if (!anySelected && form.Domains.Count > 0)
                    {
                        // 和浏览器一致：没有 selected 属性时默认选第一项
                        form.DefaultDomain = form.Domains[0].Value;
                    }
                    break;
                }
                return form;
            }
            return null;
        }

        /// <summary>取出站点用 eipToast 弹出的错误提示（没有返回 null）</summary>
        internal static string ExtractToastMessage(string html)
        {
            if (string.IsNullOrWhiteSpace(html))
            {
                return null;
            }
            // 注意：整页里还有若干“换行缩进写的” eipToast 函数定义/模板（如闲置过久、请启用 Cookie 等），
            // 它们不是本次真正弹出的提示。站点真正回显的错误是附在页面末尾、单行内联字面量
            // setTimeout(function() {eipToast({message: '…'})});，所以这里不跨行匹配，并在多个候选里取最后一个。
            MatchCollection matches = Regex.Matches(html,
                @"eipToast[ \t]*\([ \t]*\{[ \t]*message[ \t]*:[ \t]*(?:'((?:[^'\\]|\\.)*)'|""((?:[^""\\]|\\.)*)"")");
            if (matches.Count == 0)
            {
                return null;
            }
            Match match = matches[matches.Count - 1];
            string raw = match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value;
            try
            {
                raw = Regex.Unescape(raw);
            }
            catch
            {
                // 转义不合法就按原样显示
            }
            return WebUtility.HtmlDecode(raw ?? "").Trim();
        }

        internal static bool IsCaptchaErrorMessage(string message)
            => !string.IsNullOrWhiteSpace(message)
               && (message.IndexOf("驗證碼", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("验证码", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("captcha", StringComparison.OrdinalIgnoreCase) >= 0);

        internal static bool IsSessionExpiredMessage(string message)
            => !string.IsNullOrWhiteSpace(message)
               && (message.IndexOf("閒置", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("闲置", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("中斷", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("中断", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("過久", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("过久", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("timeout", StringComparison.OrdinalIgnoreCase) >= 0
                   || message.IndexOf("session expired", StringComparison.OrdinalIgnoreCase) >= 0);

        private static bool LooksLikeLoginPage(string html)
        {
            string cleaned = StripHtmlComments(html ?? "");
            return Regex.IsMatch(cleaned, @"id\s*=\s*[""']loginForm[""']", RegexOptions.IgnoreCase)
                || Regex.IsMatch(cleaned, @"id\s*=\s*[""']pagebody_login[""']", RegexOptions.IgnoreCase)
                || Regex.IsMatch(cleaned, @"name\s*=\s*[""']captchaNum[""']", RegexOptions.IgnoreCase);
        }

        private static bool LooksLikeErrorPage(string html)
        {
            if (string.IsNullOrWhiteSpace(html))
            {
                return false;
            }
            Match title = Regex.Match(html, @"<title[^>]*>([\s\S]*?)</title>", RegexOptions.IgnoreCase);
            string text = title.Success ? title.Groups[1].Value.Trim() : "";
            if (text.IndexOf("HTTP Status", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("Exception Report", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("Internal Server Error", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("Bad Gateway", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return true;
            }
            return html.IndexOf("Exception Report", StringComparison.OrdinalIgnoreCase) >= 0
                && html.IndexOf("org.apache.", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string StripHtmlComments(string html)
            => Regex.Replace(html ?? "", @"<!--[\s\S]*?-->", " ");

        private static string CleanInnerText(string inner)
        {
            string text = Regex.Replace(inner ?? "", "<[^>]+>", " ");
            text = WebUtility.HtmlDecode(text);
            return Regex.Replace(text, @"\s+", " ").Trim();
        }

        private static Uri ResolveUri(Uri baseUri, string relative)
        {
            if (string.IsNullOrWhiteSpace(relative))
            {
                return null;
            }
            string value = relative.Trim();
            if (Uri.TryCreate(value, UriKind.Absolute, out Uri absolute))
            {
                return absolute;
            }
            return Uri.TryCreate(baseUri, value, out Uri relativeUri) ? relativeUri : null;
        }

        /// <summary>取标签属性值（支持双引号/单引号/无引号，HTML 实体解码；没有返回 null）</summary>
        internal static string GetAttribute(string tag, string name)
        {
            if (string.IsNullOrEmpty(tag) || string.IsNullOrEmpty(name))
            {
                return null;
            }
            Match match = Regex.Match(tag,
                @"\b" + Regex.Escape(name) + @"\s*=\s*(?:""([^""]*)""|'([^']*)'|([^\s>]+))",
                RegexOptions.IgnoreCase);
            if (!match.Success)
            {
                return null;
            }
            string value = match.Groups[1].Success ? match.Groups[1].Value
                : match.Groups[2].Success ? match.Groups[2].Value
                : match.Groups[3].Value;
            return WebUtility.HtmlDecode(value);
        }

        private static string DecodeHtml(HttpResponseMessage response, byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0)
            {
                return "";
            }
            string charset = response?.Content?.Headers?.ContentType?.CharSet;
            Encoding encoding = Encoding.UTF8;
            if (!string.IsNullOrWhiteSpace(charset))
            {
                try
                {
                    encoding = Encoding.GetEncoding(charset.Trim().Trim('"'));
                }
                catch
                {
                    encoding = Encoding.UTF8;
                }
            }
            return encoding.GetString(bytes);
        }

        private static string DetectImageContentType(byte[] bytes, string mediaType)
        {
            if (bytes == null || bytes.Length == 0)
            {
                return null;
            }
            if (bytes.Length >= 3 && bytes[0] == 0xFF && bytes[1] == 0xD8 && bytes[2] == 0xFF)
            {
                return "image/jpeg";
            }
            if (bytes.Length >= 8 && bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47)
            {
                return "image/png";
            }
            if (bytes.Length >= 6 && bytes[0] == 0x47 && bytes[1] == 0x49 && bytes[2] == 0x46)
            {
                return "image/gif";
            }
            if (!string.IsNullOrWhiteSpace(mediaType) && mediaType.StartsWith("image/", StringComparison.OrdinalIgnoreCase))
            {
                return mediaType;
            }
            return null;
        }
    }
}
