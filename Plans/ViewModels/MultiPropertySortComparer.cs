using ORT一键报告.Models;
using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Reflection;

namespace ORT一键报告.Plans.ViewModels
{
    /// <summary>排序的一列：属性名 + 升/降序。</summary>
    public sealed class SortKeySpec
    {
        public SortKeySpec(string property, ListSortDirection direction)
        {
            Property = property ?? "";
            Direction = direction;
        }

        public string Property { get; }

        public ListSortDirection Direction { get; }
    }

    /// <summary>
    /// 领退表 / 计划表的多列排序：按 keys 顺序依次比较，前一列相等才比较后一列，所以多列排序会叠加而不是互斥。
    /// 计划表的 JobNo（RT／QRT 工作编号）仍然忽略开头字母、只按后面数字比较；其它字符串字段保留
    /// 「两边都是数字按数值、两边都是日期按日期、否则按区域字符串」的原来规则；日期/数字等强类型直接比较。
    /// 所有列都相等时按 Id 稳定决胜（方向跟随最后一个排序键，默认降序）。
    /// </summary>
    public sealed class MultiPropertyComparer : IComparer, IComparer<Plan>, IComparer<Requisition>
    {
        private static readonly ConcurrentDictionary<(Type, string), PropertyInfo> PropertyCache = new();
        private readonly IReadOnlyList<SortKeySpec> _keys;
        private readonly bool _planJobNoNumeric;

        public MultiPropertyComparer(IEnumerable<SortKeySpec> keys, bool planJobNoNumeric)
        {
            _keys = keys?.Where(k => k != null && !string.IsNullOrWhiteSpace(k.Property)).ToList()
                    ?? new List<SortKeySpec>();
            _planJobNoNumeric = planJobNoNumeric;
        }

        public IReadOnlyList<SortKeySpec> Keys => _keys;

        public int Compare(Plan x, Plan y) => Compare((object)x, (object)y);

        public int Compare(Requisition x, Requisition y) => Compare((object)x, (object)y);

        public int Compare(object x, object y)
        {
            if (ReferenceEquals(x, y))
            {
                return 0;
            }
            if (x == null)
            {
                return -1;
            }
            if (y == null)
            {
                return 1;
            }
            foreach (SortKeySpec key in _keys)
            {
                object a = Read(x, key.Property);
                object b = Read(y, key.Property);
                int result;
                if (_planJobNoNumeric && string.Equals(key.Property, nameof(Plan.JobNo), StringComparison.OrdinalIgnoreCase))
                {
                    result = PlanJobNoComparer.CompareJobNo(Convert.ToString(a), Convert.ToString(b),
                        key.Direction == ListSortDirection.Ascending);
                }
                else
                {
                    result = CompareRaw(a, b);
                    if (key.Direction == ListSortDirection.Descending)
                    {
                        result = -result;
                    }
                }
                if (result != 0)
                {
                    return result;
                }
            }
            // 所有显式列都相同：按 Id 稳定决胜，避免 CustomSort 打乱原顺序
            long ida = ReadId(x);
            long idb = ReadId(y);
            int byId = ida.CompareTo(idb);
            ListSortDirection tie = _keys.Count > 0 ? _keys[_keys.Count - 1].Direction : ListSortDirection.Descending;
            return tie == ListSortDirection.Ascending ? byId : -byId;
        }

        private static object Read(object item, string property)
        {
            if (item == null || string.IsNullOrWhiteSpace(property))
            {
                return null;
            }
            Type type = item.GetType();
            PropertyInfo info = PropertyCache.GetOrAdd((type, property),
                key => key.Item1.GetProperty(key.Item2,
                    BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase));
            try
            {
                return info?.GetValue(item);
            }
            catch
            {
                return null;
            }
        }

        private static long ReadId(object item)
        {
            object value = Read(item, nameof(Plan.Id));
            if (value == null)
            {
                return 0;
            }
            try
            {
                return Convert.ToInt64(value, CultureInfo.InvariantCulture);
            }
            catch
            {
                return 0;
            }
        }

        private static int CompareRaw(object a, object b)
        {
            if (ReferenceEquals(a, b))
            {
                return 0;
            }
            if (a == null)
            {
                return -1;
            }
            if (b == null)
            {
                return 1;
            }
            if (a is string sa && b is string sb)
            {
                return CompareText(sa, sb);
            }
            if (a is IComparable ca && b is IComparable cb && a.GetType() == b.GetType())
            {
                try
                {
                    return ca.CompareTo(cb);
                }
                catch
                {
                    // 落到底下的兜底比较
                }
            }
            try
            {
                decimal da = Convert.ToDecimal(a, CultureInfo.CurrentCulture);
                decimal db = Convert.ToDecimal(b, CultureInfo.CurrentCulture);
                return da.CompareTo(db);
            }
            catch
            {
                return string.Compare(Convert.ToString(a, CultureInfo.CurrentCulture),
                    Convert.ToString(b, CultureInfo.CurrentCulture), StringComparison.CurrentCulture);
            }
        }

        /// <summary>与旧 CompareValues 一致：两边都是数字按数值，两边都是日期按日期，否则按区域字符串。</summary>
        private static int CompareText(string a, string b)
        {
            if (ReferenceEquals(a, b))
            {
                return 0;
            }
            if (a == null)
            {
                return -1;
            }
            if (b == null)
            {
                return 1;
            }
            if (double.TryParse(a, NumberStyles.Any, CultureInfo.CurrentCulture, out double na)
                && double.TryParse(b, NumberStyles.Any, CultureInfo.CurrentCulture, out double nb))
            {
                return na.CompareTo(nb);
            }
            if (DateTime.TryParse(a, CultureInfo.CurrentCulture, DateTimeStyles.None, out DateTime da)
                && DateTime.TryParse(b, CultureInfo.CurrentCulture, DateTimeStyles.None, out DateTime db))
            {
                return da.CompareTo(db);
            }
            return string.Compare(a, b, StringComparison.CurrentCulture);
        }
    }
}
