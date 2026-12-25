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
            var fields = table.GetCalculatedFieldNames();

            // Each element has the item that starts at the part, and the index of the part after the item. The element is
            // null if the text from the part to the end has no meaning. Thus the loop starts at the last part.
            var items = new (Int32 Column, XLSortOrder Order, Int32 Next)?[parts.Length];
            for (var first = parts.Length - 1; first >= 0; --first)
            {
                for (var next = first + 1; next <= parts.Length && items[first] is null; ++next)
                {
                    if (next < parts.Length && items[next] is null)
                        continue;

                    if (ReadItem(table, fields, string.Join(',', parts, first, next - first), defaultOrder) is var (column, order))
                        items[first] = (column, order, next);
                }
            }

            var result = new List<(Int32, XLSortOrder)>();
            if (items[0] is null)
            {
                // The sort of the cells checks a number that is not in the table.
                foreach (var part in parts)
                {
                    if (ReadItem(table, fields, part, defaultOrder) is not { } item)
                    {
                        var (name, order) = SplitOrder(part, defaultOrder);
                        name = name.Trim();
                        item = (Int32.TryParse(name, out var number) ? number : table.GetFieldIndex(name) + 1, order);
                    }

                    result.Add(item);
                }

                return result;
            }

            for (var index = 0; index < items.Length; index = items[index]!.Value.Next)
                result.Add((items[index]!.Value.Column, items[index]!.Value.Order));

            return result;
        }

        /// <summary>
        /// Read a field name or the number of a column of the table. A field name can end with the text of an order, so the
        /// method looks for the complete text first. The spaces around the text are a part of a name only if the text has no
        /// meaning without them.
        /// </summary>
        private static (Int32 Column, XLSortOrder Order)? ReadItem(XLTable table, IReadOnlyDictionary<String, XLTableField> fields, String item, XLSortOrder defaultOrder)
        {
            if (fields.TryGetValue(item.Trim(), out var field))
                return (field.Index + 1, defaultOrder);

            var (name, order) = SplitOrder(item, defaultOrder);
            if (fields.TryGetValue(name.Trim(), out field))
                return (field.Index + 1, order);

            if (Int32.TryParse(name, out var number) && number >= 1 && number <= table.ColumnCount())
                return (number, order);

            if (fields.TryGetValue(item, out field))
                return (field.Index + 1, defaultOrder);

            return fields.TryGetValue(name, out field) ? (field.Index + 1, order) : null;
        }

        /// <summary>
        /// Split the text of an item into the name and the order. The name keeps the spaces around it.
        /// </summary>
        private static (String Name, XLSortOrder Order) SplitOrder(String item, XLSortOrder defaultOrder)
        {
            var trimmedItem = item.TrimEnd();
            var nameLength = Math.Max(trimmedItem.LastIndexOf(' '), 0);
            var name = trimmedItem.Substring(0, nameLength);
            var lastWord = trimmedItem.AsSpan(nameLength).Trim();
            var isAscending = lastWord.Equals("ASC", StringComparison.OrdinalIgnoreCase);
            var hasOrder = isAscending || lastWord.Equals("DESC", StringComparison.OrdinalIgnoreCase);
            if (!hasOrder || String.IsNullOrWhiteSpace(name))
                return (item, defaultOrder);

            return (name, isAscending ? XLSortOrder.Ascending : XLSortOrder.Descending);
        }
    }
}
