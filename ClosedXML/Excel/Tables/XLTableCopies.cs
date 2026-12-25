using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The copies of tables and of their fields.
    /// </summary>
    internal sealed class XLTableCopies
    {
        // The equality of a table uses its address, so compare the objects.
        private readonly Dictionary<XLTable, XLTable> _tables = new(ReferenceEqualityComparer.Instance);
        private readonly Dictionary<XLTableField, XLTableField> _fields = new(ReferenceEqualityComparer.Instance);

        internal void Add(XLTable table, XLTable copy)
        {
            _tables.Add(table, copy);
            var copiedFields = copy.FieldNames.Values.ToLookup(field => field.Index);
            foreach (var field in table.FieldNames.Values)
            {
                if (copiedFields[field.Index].FirstOrDefault() is { } copiedField)
                    _fields.Add(field, copiedField);
            }
        }

        internal bool TryGetTable(XLTable table, [NotNullWhen(true)] out XLTable? copy) => _tables.TryGetValue(table, out copy);

        /// <summary>
        /// Get the copies of the fields. The result does not have a field that the table lost before the copy.
        /// </summary>
        internal IReadOnlyList<XLTableField> GetFields(IReadOnlyList<XLTableField> fields)
        {
            return fields.Select(field => _fields.GetValueOrDefault(field)).OfType<XLTableField>().ToList();
        }

        /// <summary>
        /// Copy the formulas of the columns. A formula can refer to each table, so all copies must have their fields.
        /// </summary>
        internal void CopyCalculatedColumnFormulas()
        {
            foreach (var (field, copy) in _fields)
                copy.CalculatedColumnFormula = field.CalculatedColumnFormula?.CopyTo(copy, this);
        }
    }
}
