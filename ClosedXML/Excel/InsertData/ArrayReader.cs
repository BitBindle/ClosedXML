// Keep this file CodeMaid organised and cleaned
using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.InsertData
{
    internal class ArrayReader : IInsertDataReader
    {
        private readonly RecordSequence<XLCellValue[]> _records;

        public ArrayReader(IEnumerable<IEnumerable> data)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));

            _records = new RecordSequence<XLCellValue[]>(data.Select(item => item.Cast<object>().Select(XLCellValue.FromInsertedObject).ToArray()));
        }

        public IEnumerable<IEnumerable<XLCellValue>> GetRecords()
        {
            return _records.ReadAll();
        }

        public int GetPropertiesCount()
        {
            return _records.TryGetFirst(out var record) ? record.Length : 0;
        }

        public string? GetPropertyName(int propertyIndex)
        {
            return null;
        }

        public void Dispose() => _records.Dispose();
    }
}
