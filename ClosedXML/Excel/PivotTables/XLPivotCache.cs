using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ClosedXML.Excel.Exceptions;

namespace ClosedXML.Excel
{
    internal class XLPivotCache : IXLPivotCache
    {
        private readonly XLWorkbook _workbook;
        private readonly Dictionary<String, Int32> _fieldIndexes = new(XLHelper.NameComparer);
        private readonly List<String> _fieldNames = new();

        /// <summary>
        /// Length is a number of fields, in same order as <see cref="_fieldNames"/>.
        /// </summary>
        private readonly List<XLPivotCacheValues> _values = new();

        internal XLPivotCache(IXLPivotSource source, XLWorkbook workbook)
        {
            _workbook = workbook;
            Guid = Guid.NewGuid();
            SetExcelDefaults();
            Source = source;
        }

        #region IXLPivotCache members

        public IReadOnlyList<String> FieldNames => _fieldNames;

        public XLItemsToRetain ItemsToRetainPerField { get; set; }

        public Boolean RefreshDataOnOpen { get; set; }

        public Boolean SaveSourceData { get; set; }

        /// <summary>
        /// Number of fields in the cache.
        /// </summary>
        internal int FieldCount => _fieldNames.Count;

        /// <summary>
        /// Are the records from a refresh? If not, they are from the file, and a file can have no records.
        /// </summary>
        internal bool HasRefreshedRecords { get; private set; }

        /// <summary>
        /// Number of records in the cache. Only a database field has a value for each record.
        /// </summary>
        internal int RecordCount
        {
            get
            {
                foreach (var fieldValues in _values)
                {
                    if (fieldValues.IsDatabaseField)
                        return fieldValues.Count;
                }

                return 0;
            }
        }

        /// <summary>
        /// Get a list with the names and the values of the fields. A refresh doesn't change the list.
        /// </summary>
        internal IReadOnlyList<(String Name, XLPivotCacheValues Values)> GetFields() => _fieldNames.Zip(_values).ToList();

        public IXLPivotCache Refresh()
        {
            // Refresh can only happen if the reference is valid.
            if (!Source.TryGetSource(_workbook, out var sheet, out var foundArea))
                throw new InvalidReferenceException();

            Debug.Assert(sheet is not null && foundArea is not null);
            _workbook.SlicerPivotTables.Synchronize(_workbook);
            var oldCacheFields = GetFields();

            // A calculated field uses names of other fields in its formula. The source doesn't
            // contain it, so keep it. A group field depends on positions and values of the old
            // records. The groups are not valid for the new records, so remove the group field.
            var calculatedFields = new List<(String Name, XLPivotCacheValues Values)>();
            var calculatedFieldNames = new HashSet<String>(XLHelper.NameComparer);
            for (var i = 0; i < _fieldNames.Count; ++i)
            {
                if (_values[i] is { IsDatabaseField: false, Formula: not null })
                {
                    calculatedFields.Add((_fieldNames[i], _values[i]));
                    calculatedFieldNames.Add(_fieldNames[i]);
                }
            }

            // The values and the items of a source field are new, but the field with the same name keeps its number format. The
            // cells of a column can have different formats, so the source gives no new format. Excel sets the format again,
            // because the save asks for a refresh on open.
            var oldFields = new Dictionary<String, XLPivotCacheValues>(XLHelper.NameComparer);
            for (var i = 0; i < _fieldNames.Count; ++i)
            {
                if (_values[i] is { IsDatabaseField: true } oldField && (oldField.NumberFormatValue is not null || oldField.OtherContent is not null))
                    oldFields.Add(_fieldNames[i], oldField);
            }

            _fieldIndexes.Clear();
            _fieldNames.Clear();
            _values.Clear();
            HasRefreshedRecords = true;

            var valueSlice = sheet.Internals.CellsCollection.ValueSlice;
            var area = foundArea.Value;

            // The first row of a table without a header row is a record. The table has the names of its fields. The name of a
            // field can also be different from the result of a formula in its header cell.
            var sourceTable = Source is XLPivotSourceReference { UsesName: true, Name: { } tableName } &&
                              _workbook.TryGetTable(tableName, out var table)
                ? table
                : null;
            var fieldNames = sourceTable?.ReadCalculatedFieldNames() == true
                ? sourceTable.Fields.Select(field => field.LastReadName).ToList()
                : null;
            var firstRow = sourceTable is { ShowHeaderRow: false } ? area.TopRow : area.TopRow + 1;
            for (var column = area.LeftColumn; column <= area.RightColumn; ++column)
            {
                var header = fieldNames is null
                    ? sheet.Cell(area.TopRow, column).GetFormattedString()
                    : fieldNames[column - area.LeftColumn];

                // Pivot tables find fields by name. A source field with the name of a calculated
                // field gets a different name, thus a pivot table keeps the calculated field.
                var fieldName = AdjustedFieldName(header, calculatedFieldNames);
                var oldField = oldFields.GetValueOrDefault(fieldName);
                AddField(fieldName, new XLPivotCacheValues(valueSlice, column, firstRow, area.BottomRow)
                {
                    NumberFormatValue = oldField?.NumberFormatValue,
                    OtherContent = oldField?.GetOtherContentAfterRefresh(),
                });
            }

            foreach (var (name, values) in calculatedFields)
                AddField(name, values);

            UpdatePivotTables();
            return this;

            void UpdatePivotTables()
            {
                // Two pivot tables can have the same conditional format, thus the format must move only one time.
                var movedFormats = new HashSet<XLConditionalFormat>();
                foreach (var worksheet in _workbook.WorksheetsInternal)
                {
                    foreach (var pivotTable in worksheet.PivotTables)
                    {
                        if (pivotTable.PivotCache == this)
                            pivotTable.UpdateCacheFields(oldCacheFields, movedFormats);
                    }
                }
            }
        }

        public IXLPivotCache SetItemsToRetainPerField(XLItemsToRetain value) { ItemsToRetainPerField = value; return this; }

        public IXLPivotCache SetRefreshDataOnOpen() => SetRefreshDataOnOpen(true);

        public IXLPivotCache SetRefreshDataOnOpen(Boolean value) { RefreshDataOnOpen = value; return this; }

        public IXLPivotCache SetSaveSourceData() => SetSaveSourceData(true);

        public IXLPivotCache SetSaveSourceData(Boolean value) { SaveSourceData = value; return this; }

        #endregion

        /// <summary>
        /// Pivot cache definition id from the file.
        /// </summary>
        internal uint? CacheId { get; set; }

        internal Guid Guid { get; }

        /// <summary>
        /// The workbook that contains the cache.
        /// </summary>
        internal XLWorkbook Workbook => _workbook;

        /// <summary>
        /// A source of the in the cache. Can be used to refresh the cache. May not always be
        /// available (e.g. external source)
        /// </summary>
        internal IXLPivotSource Source { get; set; }

        internal String? WorkbookCacheRelId { get; set; }

        /// <summary>
        /// The relationships of the part of the cache to the external workbooks of the <see cref="Source"/>. The source has
        /// their ids. A save to a different file adds them to the new part.
        /// </summary>
        internal IReadOnlyList<(string Id, string Type, Uri Uri)> ExternalRelationships { get; set; } = [];

        internal XLPivotCache AddCachedField(String fieldName, XLPivotCacheValues fieldValues)
        {
            if (_fieldNames.Contains(fieldName, StringComparer.OrdinalIgnoreCase))
            {
                throw new ArgumentException($"Source already contains field {fieldName}.");
            }

            AddField(fieldName, fieldValues);
            return this;
        }

        /// <summary>
        /// Create a copy of the cache for another workbook. The copy has no ids of the file, because the
        /// other workbook has a different file.
        /// </summary>
        internal XLPivotCache CopyTo(XLWorkbook workbook)
        {
            var copy = new XLPivotCache(Source, workbook)
            {
                ItemsToRetainPerField = ItemsToRetainPerField,
                RefreshDataOnOpen = RefreshDataOnOpen,
                SaveSourceData = SaveSourceData,
                ExternalRelationships = ExternalRelationships,
            };

            for (var i = 0; i < _fieldNames.Count; ++i)
                copy.AddField(_fieldNames[i], _values[i].Copy(workbook.Styles));

            return copy;
        }

        /// <summary>
        /// Try to get a field index for a field name.
        /// </summary>
        /// <param name="fieldName">Name of the field.</param>
        /// <param name="index">The found index, start at 0.</param>
        /// <returns>True if source contains the field.</returns>
        internal bool TryGetFieldIndex(String fieldName, out int index)
        {
            return _fieldIndexes.TryGetValue(fieldName, out index);
        }

        internal bool ContainsField(String fieldName) => _fieldIndexes.ContainsKey(fieldName);

        internal XLPivotCacheValues GetFieldValues(int fieldIndex)
        {
            return _values[fieldIndex];
        }

        /// <summary>
        /// Add a shared item for each value of the records of a field. The items of the field in the pivot tables must agree with the
        /// shared items, so each pivot table with items for the field also gets the new ones.
        /// </summary>
        internal void AddSharedItemsOfRecords(int fieldIndex)
        {
            if (!_values[fieldIndex].AddSharedItemsOfRecords())
                return;

            foreach (var worksheet in _workbook.WorksheetsInternal)
            {
                foreach (var pivotTable in worksheet.PivotTables)
                {
                    if (pivotTable.PivotCache == this)
                        pivotTable.AddMissingItems(fieldIndex);
                }
            }
        }

        internal XLPivotCacheSharedItems GetFieldSharedItems(int fieldIndex)
        {
            return _values[fieldIndex].SharedItems;
        }

        internal void AllocateRecordCapacity(int recordCount)
        {
            foreach (var fieldValues in _values)
            {
                if (fieldValues.IsDatabaseField)
                    fieldValues.AllocateCapacity(recordCount);
            }
        }

        /// <summary>
        /// Get indexes of fields that have a value in each record, in the order of the values in a record.
        /// </summary>
        internal int[] GetDatabaseFieldIndexes()
        {
            var count = 0;
            foreach (var fieldValues in _values)
            {
                if (fieldValues.IsDatabaseField)
                    count++;
            }

            var indexes = new int[count];
            var position = 0;
            for (var fieldIndex = 0; fieldIndex < _values.Count; ++fieldIndex)
            {
                if (_values[fieldIndex].IsDatabaseField)
                    indexes[position++] = fieldIndex;
            }

            return indexes;
        }

        private String AdjustedFieldName(String header, ISet<String> reservedNames)
        {
            var modifiedHeader = header;
            var i = 1;
            while (_fieldNames.Contains(modifiedHeader, StringComparer.OrdinalIgnoreCase) || reservedNames.Contains(modifiedHeader))
            {
                i++;
                modifiedHeader = header + i.ToInvariantString();
            }

            return modifiedHeader;
        }

        private void AddField(String fieldName, XLPivotCacheValues fieldValues)
        {
            _fieldIndexes.Add(fieldName, _fieldNames.Count);
            _fieldNames.Add(fieldName);
            _values.Add(fieldValues);
        }

        private void SetExcelDefaults()
        {
            SaveSourceData = true;
        }
    }
}
