using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;

namespace SpecHelper.Models
{
    [ComVisible(false)]
    public class SortableBindingList<T> : BindingList<T>
    {
        private bool _isSorted;
        private PropertyDescriptor _sortProperty;
        private ListSortDirection _sortDirection;

        public SortableBindingList()
        {
        }

        public SortableBindingList(IList<T> list) : base(list != null ? new List<T>(list) : new List<T>())
        {
        }

        protected override bool SupportsSortingCore => true;

        protected override bool IsSortedCore => _isSorted;

        protected override PropertyDescriptor SortPropertyCore => _sortProperty;

        protected override ListSortDirection SortDirectionCore => _sortDirection;

        protected override void ApplySortCore(PropertyDescriptor prop, ListSortDirection direction)
        {
            if (prop == null)
            {
                return;
            }

            _sortProperty = prop;
            _sortDirection = direction;
            _isSorted = true;

            var comparer = Comparer<object>.Create(CompareValues);
            List<T> sorted = direction == ListSortDirection.Ascending
                ? Items.OrderBy(item => item == null ? null : prop.GetValue(item), comparer).ToList()
                : Items.OrderByDescending(item => item == null ? null : prop.GetValue(item), comparer).ToList();

            bool prevRaise = RaiseListChangedEvents;
            RaiseListChangedEvents = false;
            try
            {
                ClearItems();
                for (int i = 0; i < sorted.Count; i++)
                {
                    Add(sorted[i]);
                }
            }
            finally
            {
                RaiseListChangedEvents = prevRaise;
            }

            OnListChanged(new ListChangedEventArgs(ListChangedType.Reset, -1));
        }

        protected override void RemoveSortCore()
        {
            _isSorted = false;
            _sortProperty = null;
        }

        private static int CompareValues(object x, object y)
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

            if (x is string sx && y is string sy)
            {
                return CompareNaturalStrings(sx, sy);
            }

            if (x is IComparable comparable && x.GetType() == y.GetType())
            {
                return comparable.CompareTo(y);
            }

            return CompareNaturalStrings(
                Convert.ToString(x, CultureInfo.CurrentCulture),
                Convert.ToString(y, CultureInfo.CurrentCulture));
        }

        public static int CompareNaturalStrings(string left, string right)
        {
            if (ReferenceEquals(left, right))
            {
                return 0;
            }

            if (left == null)
            {
                return -1;
            }

            if (right == null)
            {
                return 1;
            }

            CompareInfo compareInfo = CultureInfo.CurrentCulture.CompareInfo;
            int lenA = left.Length;
            int lenB = right.Length;
            int i = 0;
            int j = 0;

            while (i < lenA && j < lenB)
            {
                bool aIsDigit = IsAsciiDigit(left[i]);
                bool bIsDigit = IsAsciiDigit(right[j]);

                if (aIsDigit && bIsDigit)
                {
                    int endA = i;
                    while (endA < lenA && IsAsciiDigit(left[endA]))
                    {
                        endA++;
                    }

                    int endB = j;
                    while (endB < lenB && IsAsciiDigit(right[endB]))
                    {
                        endB++;
                    }

                    int nzA = i;
                    while (nzA < endA && left[nzA] == '0')
                    {
                        nzA++;
                    }

                    int nzB = j;
                    while (nzB < endB && right[nzB] == '0')
                    {
                        nzB++;
                    }

                    int lenNumA = endA - nzA;
                    int lenNumB = endB - nzB;
                    if (lenNumA != lenNumB)
                    {
                        return lenNumA < lenNumB ? -1 : 1;
                    }

                    for (int k = 0; k < lenNumA; k++)
                    {
                        char da = left[nzA + k];
                        char db = right[nzB + k];
                        if (da != db)
                        {
                            return da < db ? -1 : 1;
                        }
                    }

                    i = endA;
                    j = endB;
                    continue;
                }

                if (aIsDigit != bIsDigit)
                {
                    int cmp = aIsDigit
                        ? compareInfo.Compare("0", 0, 1, right, j, 1, CompareOptions.IgnoreCase)
                        : compareInfo.Compare(left, i, 1, "0", 0, 1, CompareOptions.IgnoreCase);

                    if (cmp != 0)
                    {
                        return cmp;
                    }

                    return aIsDigit ? -1 : 1;
                }

                int charCmp = compareInfo.Compare(left, i, 1, right, j, 1, CompareOptions.IgnoreCase);
                if (charCmp != 0)
                {
                    return charCmp;
                }

                i++;
                j++;
            }

            if (i < lenA)
            {
                return 1;
            }

            if (j < lenB)
            {
                return -1;
            }

            return string.CompareOrdinal(left, right);
        }

        private static bool IsAsciiDigit(char c)
        {
            return c >= '0' && c <= '9';
        }
    }
}
