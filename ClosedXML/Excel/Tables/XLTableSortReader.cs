using System;
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    /// <summary>
    /// Reads the text of a sort of a table, for example <c>First Name DESC, 3</c>. Each item is a field name or a column
    /// number, and it can have an order.
    /// </summary>
    internal static class XLTableSortReader
    {
        /// <summary>
        /// Read the items of the text.
        /// </summary>
        /// <remarks>
        /// A field name can have commas. Thus a comma can separate two items, or it can be a part of a name. If the text has
        /// more than one meaning, the first items are as short as possible. So <c>A, B</c> means the fields <c>A</c> and
        /// <c>B</c>, although the table also has the field <c>A, B</c>.
        /// </remarks>
        /// <exception cref="ArgumentOutOfRangeException">The table does not have a field of the text.</exception>
        internal static List<(Int32 Column, XLSortOrder Order)> Read(XLTable table, String text, XLSortOrder defaultOrder)
        {
            var parts = text.Split(',');

            // Each element has the item that starts at the part, and the index of the part after the item. The element is
            // null if the text from the part to the end has no meaning. Thus the loop starts at the last part.
            var items = new (Int32 Column, XLSortOrder Order, Int32 Next)?[parts.Length];
            for (var first = parts.Length - 1; first >= 0; --first)
            {
                for (var next = first + 1; next <= parts.Length && items[first] is null; ++next)
                {
                    if (next < parts.Length && items[next] is null)
                        continue;

                    var (name, order) = FindField(table, string.Join(',', parts, first, next - first), defaultOrder, out var column);
                    if (column is null && Int32.TryParse(name, out var number) && number >= 1 && number <= table.ColumnCount())
                        column = number;

                    if (column is not null)
                        items[first] = (column.Value, order, next);
                }
            }

            var result = new List<(Int32, XLSortOrder)>();
            if (items[0] is null)
            {
                // The sort of the cells checks a number that is not in the table.
                foreach (var part in parts)
                {
                    var (name, order) = FindField(table, part, defaultOrder, out var column);
                    result.Add((column ?? (Int32.TryParse(name, out var number) ? number : table.GetFieldIndex(name) + 1), order));
                }

                return result;
            }

            for (var item = items[0]; item is var (column, order, next); item = next < items.Length ? items[next] : null)
                result.Add((column, order));

            return result;
        }

        /// <summary>
        /// Find the field of an item. A field name can end with the text of an order, so the method looks for the complete
        /// text first.
        /// </summary>
        /// <returns>The text of the item without the order, and the order.</returns>
        private static (String Name, XLSortOrder Order) FindField(XLTable table, String item, XLSortOrder defaultOrder, out Int32? column)
        {
            column = FindColumn(table, item);
            if (column is not null)
                return (item, defaultOrder);

            var trimmedItem = item.TrimEnd();
            var nameLength = Math.Max(trimmedItem.LastIndexOf(' '), 0);
            var name = trimmedItem.Substring(0, nameLength);
            var lastWord = trimmedItem.AsSpan(nameLength).Trim();
            var isAscending = lastWord.Equals("ASC", StringComparison.OrdinalIgnoreCase);
            var hasOrder = isAscending || lastWord.Equals("DESC", StringComparison.OrdinalIgnoreCase);
            if (!hasOrder || String.IsNullOrWhiteSpace(name))
                return (item.Trim(), defaultOrder);

            column = FindColumn(table, name);
            return (name.Trim(), isAscending ? XLSortOrder.Ascending : XLSortOrder.Descending);
        }

        /// <summary>
        /// Find the column of a field name. The spaces around the text are a part of the name only if there is no field
        /// without them.
        /// </summary>
        private static Int32? FindColumn(XLTable table, String name)
        {
            var fields = table.FieldNames;
            return fields.TryGetValue(name.Trim(), out var field) || fields.TryGetValue(name, out field) ? field.Index + 1 : null;
        }
    }
}
