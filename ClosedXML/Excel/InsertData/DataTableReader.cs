using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;

namespace ClosedXML.Excel.InsertData
{
    internal class DataTableReader : IInsertDataReader
    {
        private readonly RecordSequence<DataRow> _dataRows;
        private DataTable? _dataTable;

        public DataTableReader(DataTable dataTable)
        {
            _dataTable = dataTable ?? throw new ArgumentNullException(nameof(dataTable));
            _dataRows = new RecordSequence<DataRow>(_dataTable.Rows.Cast<DataRow>());
        }

        public DataTableReader(IEnumerable<DataRow> dataRows)
        {
            if (dataRows == null) throw new ArgumentNullException(nameof(dataRows));

            _dataRows = new RecordSequence<DataRow>(dataRows);
        }

        private DataTable? Table => _dataTable ??= _dataRows.TryGetFirst(out var dataRow) ? dataRow.Table : null;

        public IEnumerable<IEnumerable<XLCellValue>> GetRecords()
        {
            return _dataRows.ReadAll().Select(r => r.ItemArray.Select(XLCellValue.FromInsertedObject));
        }

        public int GetPropertiesCount()
        {
            return Table?.Columns.Count ?? 0;
        }

        public string? GetPropertyName(int propertyIndex)
        {
            if (propertyIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(propertyIndex), "Property index must be non-negative");

            if (Table is not { } dataTable)
                return null;

            if (propertyIndex >= dataTable.Columns.Count)
                throw new ArgumentOutOfRangeException($"{propertyIndex} exceeds the number of the table columns");

            return dataTable.Columns[propertyIndex].Caption;
        }

        public void Dispose() => _dataRows.Dispose();
    }
}
