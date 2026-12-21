using ORT一键报告.Models;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;

namespace ORT一键报告.Plans.ViewModels
{
    /// <summary>
    /// 计画表「工作编号（RT / QRT）」排序：忽略开头的字母（Rt、QRT 等），只按后面的数字
    /// （年月 + 序号）大小排序。RT2612003 与 QRT2612003 视为同一个数；
    /// 位数不同先比位数（当作大整数，不转 Int64 以免溢出），空号/没有数字的视为最小。
    /// </summary>
    public sealed class PlanJobNoComparer : IComparer, IComparer<Plan>
    {
        private readonly bool _ascending;

        public PlanJobNoComparer(ListSortDirection direction)
        {
            _ascending = direction == ListSortDirection.Ascending;
        }

        int IComparer.Compare(object x, object y)
        {
            return Compare(x as Plan, y as Plan);
        }

        public int Compare(Plan a, Plan b)
        {
            int result = CompareJobNo(a?.JobNo, b?.JobNo, _ascending);
            if (result != 0)
            {
                return result;
            }
            long ida = a?.Id ?? 0;
            long idb = b?.Id ?? 0;
            int byId = ida.CompareTo(idb);
            return _ascending ? byId : -byId;
        }

        /// <summary>忽略开头非数字字符，取出第一段连续数字（去掉前导 0）；取不到返回空串</summary>
        public static string ExtractNumericPart(string jobNo)
        {
            if (string.IsNullOrWhiteSpace(jobNo))
            {
                return "";
            }
            string text = jobNo.Trim();
            int start = 0;
            while (start < text.Length && !char.IsDigit(text[start]))
            {
                start++;
            }
            if (start >= text.Length)
            {
                return "";
            }
            int end = start;
            while (end < text.Length && char.IsDigit(text[end]))
            {
                end++;
            }
            string digits = text.Substring(start, end - start).TrimStart('0');
            return digits.Length == 0 ? "0" : digits;
        }

        /// <summary>只比较数字部分的大小（大整数按位数 + 逐位比较）；返回 -1 / 0 / 1</summary>
        public static int CompareNumericOnly(string a, string b)
        {
            string na = ExtractNumericPart(a);
            string nb = ExtractNumericPart(b);
            if (na.Length == 0 || nb.Length == 0)
            {
                return na.Length == nb.Length ? 0 : (na.Length == 0 ? -1 : 1);
            }
            if (na.Length != nb.Length)
            {
                return na.Length.CompareTo(nb.Length);
            }
            return string.CompareOrdinal(na, nb);
        }

        public static int CompareJobNo(string a, string b, bool ascending)
        {
            // 只看數字部分：數字相同（例如 RT2612003 / QRT2612003）就視為相同，
            // 不由前綴字母決定先後；Plan 之間的排序再由 Id 作穩定決勝。
            int result = CompareNumericOnly(a, b);
            return ascending ? result : -result;
        }
    }
}
