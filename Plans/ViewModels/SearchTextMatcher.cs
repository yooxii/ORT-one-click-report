using System;
using System.Text.RegularExpressions;

namespace ORT一键报告.Plans.ViewModels
{
    /// <summary>
    /// 领退表 / 计划表共用搜索框的匹配器：关键字按正则表达式匹配（不区分大小写），支持
    /// ^开头、$结尾、.任意字符、*重复、[abc]字符集、(A|B)任选、\d 等常用写法，未锚定时按子串匹配。
    /// 正则写错（例如只输入一个「[」）时自动退回普通文字子串搜索，保证搜索框永远可用、不抛异常。
    /// 单次匹配有超时保护，避免极端写法把界面卡住（超时视为不匹配）。
    /// </summary>
    public sealed class SearchTextMatcher
    {
        public const int RegexTimeoutMs = 250;
        private readonly Regex _regex;

        public SearchTextMatcher(string keyword)
        {
            Pattern = (keyword ?? "").Trim();
            if (Pattern.Length == 0)
            {
                return;
            }
            try
            {
                _regex = new Regex(Pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant,
                    TimeSpan.FromMilliseconds(RegexTimeoutMs));
                UsesRegex = true;
            }
            catch (ArgumentException)
            {
                // 不是合法正则：按普通文字搜索
                _regex = null;
                UsesRegex = false;
            }
        }

        public string Pattern { get; }

        public bool IsEmpty => Pattern.Length == 0;

        /// <summary>关键字是否是合法正则（空关键字为 false）。</summary>
        public bool UsesRegex { get; }

        public bool IsMatch(string source)
        {
            if (Pattern.Length == 0)
            {
                return true;
            }
            if (source == null)
            {
                return false;
            }
            if (_regex != null)
            {
                try
                {
                    return _regex.IsMatch(source);
                }
                catch (RegexMatchTimeoutException)
                {
                    return false;
                }
            }
            return source.IndexOf(Pattern, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
