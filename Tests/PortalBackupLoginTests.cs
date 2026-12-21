using NUnit.Framework;
using ORT一键报告.Services;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 备用验证网址（Agentflow WebAgenda）登录协议测试：
    /// 1) 登录页解析：隐藏 TOKEN / 表单动作 / 图形验证码 / 登录网域选项，注释掉的旧 OTP 控件不当真；
    /// 2) 站点回显的 eipToast 提示分类：图形验证码错误、会话超时、账号密码错误；
    /// 3) 完整流程：先取页再取验证码图，提交隐藏字段 + 账号密码 + 网域 + 验证码；
    /// 4) 验证码错误后用响应里换发的新 TOKEN 取新图并重试；
    /// 5) 不需要验证码的页面不弹验证码、不提交 captchaNum。
    /// 全部走假消息处理器，不访问真实站点。
    /// </summary>
    [TestFixture]
    public class PortalBackupLoginTests
    {
        private const string Url = "https://pnt16.apitech.com.tw/WebAgenda/index.do";
        private static readonly byte[] JpegBytes = [0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x10, 0xFF, 0xD9];

        private const string IndexTemplate = """
<!DOCTYPE html>
<html><head><title>Agentflow Portal</title></head>
<body class="gray-bg login_bg_image" id="pagebody_login">
<form name="loginForm" id="loginForm" method="post" action="/WebAgenda/login.do" onsubmit="javascript:return checkSubmit()"><div><input type="hidden" name="org.apache.struts.taglib.html.TOKEN" value="__TOKEN__"></div>
<input type="hidden" name="locale" value="default" id="locale">
<select name="domainName" id="domainName" class="form-control"><option value=''>---</option>
<option value='TW'>TW</option>
<option value='DG'>DG</option>
<option value='PHI_AD'>PHI_AD</option></select>
<div class="form-group"><input type="text" name="loginName" value="" class="form-control name"></div>
<div class="form-group"><input type="password" name="password" value="" class="form-control pawd"></div>
<div class="form-group">
<img id="captchaImg" src="/WebAgenda/captchaServlet" style="cursor: pointer;" title="換一張"/>
<input type="text" Class="form-control" name="captchaNum" placeholder="驗證碼" required/>
</div>
<div id="authenticatorDiv" class="form-group"></div>
<!-- <input type="password" name="authenticator" value="" class="form-control authenticator"> -->
<button type="submit" class="btn btn-primary btn-block m-b">登入</button>
<input type="hidden" name="forwardFormLinkKey" value="null"/>
<input type="hidden" name="forwardSsoKey" value=""/>
</form></body></html>
""";

        private const string SuccessHtml = "<html><head><title>Agentflow Portal</title></head><body><div id=\"portalMain\">Welcome</div></body></html>";

        private static string IndexHtml(string token) => IndexTemplate.Replace("__TOKEN__", token);

        private static string ErrorHtml(string newToken, string message)
            => IndexHtml(newToken).Replace("</body>",
                "<script>setTimeout(function() {eipToast({message: '" + message + "',method: 'error'});}, 1000);</script></body>");

        private static HttpResponseMessage Html(string html, HttpStatusCode status = HttpStatusCode.OK)
            => new(status) { Content = new StringContent(html, Encoding.UTF8, "text/html") };

        private static HttpResponseMessage Captcha()
        {
            ByteArrayContent content = new(JpegBytes);
            content.Headers.ContentType = new MediaTypeHeaderValue("image/jpeg");
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = content };
        }

        private static Func<HttpRequestMessage, HttpResponseMessage> RespondHtml(string html)
            => _ => Html(html);

        private static Func<HttpRequestMessage, HttpResponseMessage> RespondCaptcha()
            => _ => Captcha();

        private static Dictionary<string, string> ParseForm(string body)
        {
            Dictionary<string, string> result = new(StringComparer.Ordinal);
            foreach (string pair in (body ?? "").Split(['&'], StringSplitOptions.RemoveEmptyEntries))
            {
                int index = pair.IndexOf('=');
                string key = index < 0 ? pair : pair.Substring(0, index);
                string value = index < 0 ? "" : pair.Substring(index + 1);
                result[WebUtility.UrlDecode(key.Replace('+', ' ')) ?? ""] = WebUtility.UrlDecode(value.Replace('+', ' ')) ?? "";
            }
            return result;
        }

        private static void Run(Func<Task> action) => action().GetAwaiter().GetResult();

        private sealed class CapturedRequest
        {
            public HttpMethod Method { get; set; }
            public Uri Uri { get; set; }
            public string Body { get; set; }
            public Uri Referrer { get; set; }
        }

        private sealed class StubHandler : HttpMessageHandler
        {
            private readonly Queue<Func<HttpRequestMessage, HttpResponseMessage>> _responders;

            public StubHandler(params Func<HttpRequestMessage, HttpResponseMessage>[] responders)
            {
                _responders = new Queue<Func<HttpRequestMessage, HttpResponseMessage>>(responders);
            }

            public List<CapturedRequest> Requests { get; } = [];

            protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
            {
                string body = request.Content == null ? null : request.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                CapturedRequest captured = new()
                {
                    Method = request.Method,
                    Uri = request.RequestUri,
                    Body = body,
                    Referrer = request.Headers.Referrer
                };
                Requests.Add(captured);
                if (_responders.Count == 0)
                {
                    throw new InvalidOperationException("测试桩没有为这次请求准备响应：" + request.Method + " " + request.RequestUri);
                }
                return Task.FromResult(_responders.Dequeue()(request));
            }
        }

        /* ###############################  页面解析  ################################ */

        [Test]
        public void 登录页解析_取得动作到验证码与网域的全部信息()
        {
            BackupLoginForm form = PortalBackupClient.ParseLoginForm(IndexHtml("T1"), new Uri(Url));

            Assert.That(form, Is.Not.Null);
            Assert.That(form.Action.AbsoluteUri, Is.EqualTo("https://pnt16.apitech.com.tw/WebAgenda/login.do"));
            Assert.That(form.LoginNameField, Is.EqualTo("loginName"));
            Assert.That(form.PasswordField, Is.EqualTo("password"));
            Assert.That(form.HiddenFields["org.apache.struts.taglib.html.TOKEN"], Is.EqualTo("T1"));
            Assert.That(form.HiddenFields["locale"], Is.EqualTo("default"));
            Assert.That(form.HiddenFields["forwardFormLinkKey"], Is.EqualTo("null"));
            Assert.That(form.HiddenFields["forwardSsoKey"], Is.EqualTo(""));
            Assert.That(form.RequiresCaptcha, Is.True, "页面有 captchaImg 与 captchaNum，必须判定为需要验证码");
            Assert.That(form.CaptchaFieldName, Is.EqualTo("captchaNum"));
            Assert.That(form.CaptchaImageUri.AbsoluteUri, Is.EqualTo("https://pnt16.apitech.com.tw/WebAgenda/captchaServlet"));
            Assert.That(form.RequiresOtp, Is.False, "注释掉的旧 authenticator 控件不算数");
            Assert.That(form.HasDomainSelect, Is.True);
            Assert.That(form.Domains.Select(d => d.Value).ToArray(), Is.EqualTo(new[] { "", "TW", "DG", "PHI_AD" }));
            Assert.That(form.DefaultDomain, Is.EqualTo(""), "没有 selected 时浏览器默认选第一项（网页默认的 ---）");
        }

        [Test]
        public void 登录页解析_没有验证码控件时不需要验证码_并取选中的网域()
        {
            string html = "<html><body><form name='loginForm' action='login.do'>"
                + "<input type='hidden' name='org.apache.struts.taglib.html.TOKEN' value='N9'>"
                + "<select name='domainName'><option value=''>---</option><option value='DG' selected>DG</option></select>"
                + "<input type='text' name='loginName'><input type='password' name='password'>"
                + "</form></body></html>";

            BackupLoginForm form = PortalBackupClient.ParseLoginForm(html, new Uri(Url));

            Assert.That(form, Is.Not.Null);
            Assert.That(form.RequiresCaptcha, Is.False);
            Assert.That(form.CaptchaImageUri, Is.Null);
            Assert.That(form.DefaultDomain, Is.EqualTo("DG"));
            Assert.That(form.Action.AbsoluteUri, Is.EqualTo("https://pnt16.apitech.com.tw/WebAgenda/login.do"));
        }

        [Test]
        public void 非登录表单页面_解析返回空()
        {
            Assert.That(PortalBackupClient.ParseLoginForm("<html><body>系统维护中</body></html>", new Uri(Url)), Is.Null);
            Assert.That(PortalBackupClient.ParseLoginForm(null, new Uri(Url)), Is.Null);
        }

        [Test]
        public void 回显提示_能区分验证码错误与账号密码错误和会话超时()
        {
            string captchaMessage = PortalBackupClient.ExtractToastMessage(ErrorHtml("T2", "圖形驗證碼錯誤、請重新輸入。"));
            string passwordMessage = PortalBackupClient.ExtractToastMessage(ErrorHtml("T3", "登入帳號密碼錯誤、請重新輸入。"));
            string timeoutMessage = PortalBackupClient.ExtractToastMessage(ErrorHtml("T4", "因網頁閒置過久，請再登入一次"));

            Assert.That(captchaMessage, Is.EqualTo("圖形驗證碼錯誤、請重新輸入。"));
            Assert.That(passwordMessage, Is.EqualTo("登入帳號密碼錯誤、請重新輸入。"));
            Assert.That(timeoutMessage, Is.EqualTo("因網頁閒置過久，請再登入一次"));
            Assert.That(PortalBackupClient.IsCaptchaErrorMessage(captchaMessage), Is.True);
            Assert.That(PortalBackupClient.IsCaptchaErrorMessage(passwordMessage), Is.False);
            Assert.That(PortalBackupClient.IsSessionExpiredMessage(timeoutMessage), Is.True);
            Assert.That(PortalBackupClient.IsSessionExpiredMessage(passwordMessage), Is.False);
            Assert.That(PortalBackupClient.ExtractToastMessage(IndexHtml("T5")), Is.Null, "普通登录页没有错误提示");

            // 真实响应整页里还有“闲置过久 / 启用 Cookie”等模板定义（多为跨行写法），不能把第一条误当作本次弹窗
            string withTemplates = ErrorHtml("T6", "圖形驗證碼錯誤、請重新輸入。").Replace("<body", "<script>"
                + "function noticeTimeout(){ eipToast({\n    message: '您未動作時間過久、或是於其他瀏覽器登入系統'\n}); }"
                + "function noticeCookie(){ eipToast({message: '請啟用 Cookie 再登入系統。'}); }"
                + "</script><body");
            Assert.That(PortalBackupClient.ExtractToastMessage(withTemplates), Is.EqualTo("圖形驗證碼錯誤、請重新輸入。"),
                "应取页面末尾实际弹出的那条提示，而不是页面里的模板定义");
        }

        /* ###############################  完整流程  ################################ */

        [Test]
        public void 完整流程_取页取图提交隐藏字段与凭据_成功判定()
        {
            Run(async () =>
            {
                StubHandler handler = new(
                    RespondHtml(IndexHtml("T1")),
                    RespondCaptcha(),
                    RespondHtml(SuccessHtml));
                PortalBackupClient client = new(() => handler);

                PortalBackupLoginAttempt attempt = await client.ConnectAsync(Url);
                Assert.That(attempt, Is.Not.Null);
                Assert.That(attempt.RequiresCaptcha, Is.True);
                Assert.That(attempt.Domains.Count, Is.EqualTo(4));
                Assert.That(attempt.DefaultDomain, Is.EqualTo(""));

                BackupCaptchaImage captcha = await client.LoadCaptchaAsync(attempt);
                Assert.That(captcha.ContentType, Is.EqualTo("image/jpeg"));
                Assert.That(captcha.Bytes, Is.EqualTo(JpegBytes));

                BackupLoginResult result = await client.SubmitAsync(attempt, "22400616", "p@ss +&=", "F4ZSD", "DG");
                attempt.Dispose();

                Assert.That(result.Kind, Is.EqualTo(BackupLoginResultKind.Success), result.Message);
                Assert.That(handler.Requests.Count, Is.EqualTo(3));
                Assert.That(handler.Requests[0].Method, Is.EqualTo(HttpMethod.Get));
                Assert.That(handler.Requests[0].Uri.AbsoluteUri, Is.EqualTo(Url));
                Assert.That(handler.Requests[1].Method, Is.EqualTo(HttpMethod.Get));
                Assert.That(handler.Requests[1].Uri.AbsolutePath, Is.EqualTo("/WebAgenda/captchaServlet"));
                Assert.That(handler.Requests[1].Uri.Query, Does.Contain("random="), "每次取验证码都带随机参数防缓存");
                CapturedRequest post = handler.Requests[2];
                Assert.That(post.Method, Is.EqualTo(HttpMethod.Post));
                Assert.That(post.Uri.AbsoluteUri, Is.EqualTo("https://pnt16.apitech.com.tw/WebAgenda/login.do"));
                Assert.That(post.Referrer, Is.EqualTo(new Uri(Url)));
                Dictionary<string, string> form = ParseForm(post.Body);
                Assert.That(form["org.apache.struts.taglib.html.TOKEN"], Is.EqualTo("T1"));
                Assert.That(form["locale"], Is.EqualTo("default"));
                Assert.That(form["forwardFormLinkKey"], Is.EqualTo("null"));
                Assert.That(form["forwardSsoKey"], Is.EqualTo(""));
                Assert.That(form["loginName"], Is.EqualTo("22400616"));
                Assert.That(form["password"], Is.EqualTo("p@ss +&="), "密码里的特殊字符要正确编码提交");
                Assert.That(form["captchaNum"], Is.EqualTo("F4ZSD"));
                Assert.That(form["domainName"], Is.EqualTo("DG"));
            });
        }

        [Test]
        public void 验证码错误_用响应换发的新TOKEN取新图后可重试成功()
        {
            Run(async () =>
            {
                StubHandler handler = new(
                    RespondHtml(IndexHtml("T1")),
                    RespondCaptcha(),
                    RespondHtml(ErrorHtml("T2", "圖形驗證碼錯誤、請重新輸入。")),
                    RespondCaptcha(),
                    RespondHtml(SuccessHtml));
                PortalBackupClient client = new(() => handler);

                PortalBackupLoginAttempt attempt = await client.ConnectAsync(Url);
                await client.LoadCaptchaAsync(attempt);
                BackupLoginResult first = await client.SubmitAsync(attempt, "22400616", "secret", "WRONG", "DG");

                Assert.That(first.Kind, Is.EqualTo(BackupLoginResultKind.CaptchaRequired));
                Assert.That(first.Message, Is.EqualTo("圖形驗證碼錯誤、請重新輸入。"));
                Assert.That(attempt.RequiresCaptcha, Is.True);
                Assert.That(attempt.DefaultDomain, Is.EqualTo(""), "错误回显页是新表单，网域选项已重新解析");

                BackupCaptchaImage second = await client.LoadCaptchaAsync(attempt);
                Assert.That(second.Bytes, Is.EqualTo(JpegBytes));
                BackupLoginResult retry = await client.SubmitAsync(attempt, "22400616", "secret", "2PJW5", "TW");
                attempt.Dispose();

                Assert.That(retry.Kind, Is.EqualTo(BackupLoginResultKind.Success), retry.Message);
                Assert.That(handler.Requests.Count, Is.EqualTo(5));
                Dictionary<string, string> firstForm = ParseForm(handler.Requests[2].Body);
                Dictionary<string, string> retryForm = ParseForm(handler.Requests[4].Body);
                Assert.That(firstForm["org.apache.struts.taglib.html.TOKEN"], Is.EqualTo("T1"));
                Assert.That(retryForm["org.apache.struts.taglib.html.TOKEN"], Is.EqualTo("T2"), "重试必须带响应里换发的新 TOKEN");
                Assert.That(retryForm["captchaNum"], Is.EqualTo("2PJW5"));
                Assert.That(retryForm["domainName"], Is.EqualTo("TW"));
                Assert.That(handler.Requests[3].Uri.Query, Does.Contain("random="));
            });
        }

        [Test]
        public void 账号密码错误_提示沿用站点回显并归为凭据错误()
        {
            Run(async () =>
            {
                StubHandler handler = new(
                    RespondHtml(IndexHtml("T1")),
                    RespondCaptcha(),
                    RespondHtml(ErrorHtml("T9", "登入帳號密碼錯誤、請重新輸入。")));
                PortalBackupClient client = new(() => handler);

                PortalBackupLoginAttempt attempt = await client.ConnectAsync(Url);
                await client.LoadCaptchaAsync(attempt);
                BackupLoginResult result = await client.SubmitAsync(attempt, "22400616", "wrong", "F4ZSD", "");
                attempt.Dispose();

                Assert.That(result.Kind, Is.EqualTo(BackupLoginResultKind.InvalidCredentials));
                Assert.That(result.Message, Is.EqualTo("登入帳號密碼錯誤、請重新輸入。"));
            });
        }

        [Test]
        public void 不需要验证码的网址_直接提交且不带captchaNum()
        {
            Run(async () =>
            {
                string html = "<html><body><form name='loginForm' action='login.do'>"
                    + "<input type='hidden' name='org.apache.struts.taglib.html.TOKEN' value='N1'>"
                    + "<select name='domainName'><option value=''>---</option><option value='DG' selected>DG</option></select>"
                    + "<input type='text' name='loginName'><input type='password' name='password'>"
                    + "</form></body></html>";
                StubHandler handler = new(RespondHtml(html), RespondHtml(SuccessHtml));
                PortalBackupClient client = new(() => handler);

                PortalBackupLoginAttempt attempt = await client.ConnectAsync(Url);
                Assert.That(attempt.RequiresCaptcha, Is.False);
                Assert.That(attempt.DefaultDomain, Is.EqualTo("DG"));
                BackupLoginResult result = await client.SubmitAsync(attempt, "22400616", "secret", "", attempt.DefaultDomain);
                attempt.Dispose();

                Assert.That(result.Kind, Is.EqualTo(BackupLoginResultKind.Success), result.Message);
                Assert.That(handler.Requests.Count, Is.EqualTo(2), "没有验证码时不应请求验证码图片");
                Dictionary<string, string> form = ParseForm(handler.Requests[1].Body);
                Assert.That(form.ContainsKey("captchaNum"), Is.False);
                Assert.That(form["domainName"], Is.EqualTo("DG"));
                Assert.That(form["loginName"], Is.EqualTo("22400616"));
            });
        }

        [Test]
        public void 服务端返回异常页或连不上_归为服务错误而不是密码错误()
        {
            Run(async () =>
            {
                StubHandler handler = new(
                    RespondHtml(IndexHtml("T1")),
                    _ => Html("<html><head><title>HTTP Status 500 – Internal Server Error</title></head><body>Exception Report</body></html>", HttpStatusCode.InternalServerError));
                PortalBackupClient client = new(() => handler);

                PortalBackupLoginAttempt attempt = await client.ConnectAsync(Url);
                BackupLoginResult result = await client.SubmitAsync(attempt, "22400616", "secret", "F4ZSD", "");
                attempt.Dispose();

                Assert.That(result.Kind, Is.EqualTo(BackupLoginResultKind.ServiceError));
                Assert.That(result.Message, Does.Contain("HTTP 500"));
            });

            Run(async () =>
            {
                StubHandler handler = new(_ => Html("<html><body>该页面不是登录页</body></html>"));
                PortalBackupClient client = new(() => handler);
                PortalAuthException ex = Assert.ThrowsAsync<PortalAuthException>(() => client.ConnectAsync(Url));
                Assert.That(ex.Status, Is.EqualTo(ORT一键报告.Models.PortalLoginStatus.ServiceError));
            });
        }
    }
}
