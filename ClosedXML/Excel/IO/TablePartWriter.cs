using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using ClosedXML.Excel.Formatting;
using ClosedXML.Extensions;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;
using ClosedXML.Excel.CalcEngine.Visitors;
using System;
using System.Collections.Generic;
using System.Linq;
using static ClosedXML.Excel.XLWorkbook;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// A writer for table definition part.
    /// </summary>
    internal class TablePartWriter
    {
        /// <summary>
        /// Set an id for each table and each field that has no id. The other ids do not change, because a slicer refers
        /// to a table and a column by their ids.
        /// </summary>
        internal static void SetIds(XLWorkbook workbook)
        {
            var tables = workbook.WorksheetsInternal
                .Cast<XLWorksheet>()
                .OrderBy(ws => ws.Position)
                .SelectMany(ws => ws.Tables.Cast<XLTable>())
                .ToList();
            workbook.MaxTableId = SetIds(tables, workbook.MaxTableId, table => table.Id, (table, id) => table.Id = id);

            foreach (var table in tables)
                table.MaxFieldId = SetIds(table.Fields.ToList(), table.MaxFieldId, field => field.Id, (field, id) => field.Id = id);
        }

        private static UInt32 SetIds<T>(List<T> items, UInt32 maxId, Func<T, UInt32?> getId, Action<T, UInt32> setId)
        {
            // The first item keeps an id that the file has two times.
            var usedIds = new HashSet<UInt32>();
            var itemsWithoutId = items.Where(item => getId(item) is not { } id || !usedIds.Add(id)).ToList();
            foreach (var item in itemsWithoutId)
            {
                // Do not use the id of a deleted item. After the largest number, start again at 1.
                do
                {
                    maxId = maxId == UInt32.MaxValue ? 1 : maxId + 1;
                } while (!usedIds.Add(maxId));

                setId(item, maxId);
            }

            return maxId;
        }

        internal static void SynchronizeTableParts(XLTables tables, WorksheetPart worksheetPart, SaveContext context)
        {
            // Remove table definition parts that are not a part of workbook
            foreach (var tableDefinitionPart in worksheetPart.GetPartsOfType<TableDefinitionPart>().ToList())
            {
                var partId = worksheetPart.GetIdOfPart(tableDefinitionPart);
                var xlWorkbookContainsTable = tables.Cast<XLTable>().Any(t => t.RelId == partId);
                if (!xlWorkbookContainsTable)
                {
                    worksheetPart.DeletePart(tableDefinitionPart);
                }
            }

            foreach (var xlTable in tables.Cast<XLTable>())
            {
                if (!worksheetPart.HasPartWithId<TableDefinitionPart>(xlTable.RelId))
                {
                    xlTable.RelId = context.RelIdGenerator.GetNext(RelType.Workbook);
                    worksheetPart.AddNewPart<TableDefinitionPart>(xlTable.RelId);
                }
            }
        }

        internal static void GenerateTableParts(XLTables tables, WorksheetPart worksheetPart, SaveContext context)
        {
            foreach (var xlTable in tables.Cast<XLTable>())
            {
                var relId = xlTable.RelId ?? throw new InvalidOperationException("The table has no relationship ID.");
                var tableDefinitionPart = (TableDefinitionPart)worksheetPart.GetPartById(relId);
                GenerateTableDefinitionPartContent(tableDefinitionPart, xlTable, context);
            }
        }

        private static void GenerateTableDefinitionPartContent(TableDefinitionPart tableDefinitionPart, XLTable xlTable, SaveContext context)
        {
            var reference = xlTable.RangeAddress.FirstAddress + ":" + xlTable.RangeAddress.LastAddress;
            var tableName = GetTableName(xlTable, context);
            var workbook = xlTable.Worksheet.Workbook;

            // A copy of a table and a table from a template have no old part. They have no connection with the data of a query.
            var loadedTable = tableDefinitionPart.Table;
            var table = new Table
            {
                TableType = loadedTable?.TableType,
                ConnectionId = loadedTable?.ConnectionId,
                Published = loadedTable?.Published,
                Comment = xlTable.Comment is { } comment ? new StringValue(comment) : null,
                HeaderRowCellStyle = GetStyleName(xlTable.CellStyles.HeaderRow, workbook),
                DataCellStyle = GetStyleName(xlTable.CellStyles.Data, workbook),
                TotalsRowCellStyle = GetStyleName(xlTable.CellStyles.TotalsRow, workbook),
                Id = xlTable.Id,
                Name = tableName,
                DisplayName = tableName,
                Reference = reference,
                HeaderRowFormatId = GetDxfId(xlTable.Formats.HeaderRow, context),
                DataFormatId = GetDxfId(xlTable.Formats.Data, context),
                TotalsRowFormatId = GetDxfId(xlTable.Formats.TotalsRow, context),
                HeaderRowBorderFormatId = GetDxfId(xlTable.Formats.HeaderRowBorder, context),
                BorderFormatId = GetDxfId(xlTable.Formats.TableBorder, context),
                TotalsRowBorderFormatId = GetDxfId(xlTable.Formats.TotalsRowBorder, context)
            };

            if (!xlTable.ShowHeaderRow)
                table.HeaderRowCount = 0;

            if (xlTable.ShowTotalsRow)
                table.TotalsRowCount = 1;
            else
                table.TotalsRowShown = false;

            var tableColumns = new TableColumns { Count = (UInt32)xlTable.ColumnCount() };
            var loadedColumns = loadedTable?.TableColumns?.Elements<TableColumn>().ToLookup(column => column.Id?.Value);

            foreach (var xlField in xlTable.Fields)
            {
                var fieldName = xlField.LastReadName;
                var tableColumn = new TableColumn
                {
                    Id = xlField.Id,
                    Name = XmlEncoder.EncodeString(fieldName, escapeLineFeed: true),
                    HeaderRowCellStyle = GetStyleName(xlField.CellStyles.HeaderRow, workbook),
                    DataCellStyle = GetStyleName(xlField.CellStyles.Data, workbook),
                    TotalsRowCellStyle = GetStyleName(xlField.CellStyles.TotalsRow, workbook)
                };
                var loadedColumn = loadedColumns?[xlField.Id].FirstOrDefault();
                tableColumn.UniqueName = loadedColumn?.UniqueName;
                tableColumn.QueryTableFieldId = loadedColumn?.QueryTableFieldId;

                // OI-29500: the headerRowDxfId attribute shall be absent if the enclosing table element's headerRow
                // attribute value is greater than or equal to 1. The header dxf stores the format while the table
                // doesn't have a header, but user might want to add it back.
                if (xlField.HeaderFormatValue is { } headerDfx)
                    tableColumn.HeaderRowDifferentialFormattingId = context.GetDxfId(headerDfx);

                if (xlField.DataFormatValue is { } dataDfx)
                    tableColumn.DataFormatId = context.GetDxfId(dataDfx);

                if (xlField.TotalFormatValue is { } totalsDfx)
                    tableColumn.TotalsRowDifferentialFormattingId = context.GetDxfId(totalsDfx);

                // TODO Styles: Deal with this behavior, either remove or make it work.
                /*
                // https://github.com/ClosedXML/ClosedXML/issues/513
                if (xlField.IsConsistentStyle())
                {
                    var firstDataCell = (XLCell)xlField.Column.Cells()
                        .Skip(xlTable.ShowHeaderRow ? 1 : 0)
                        .First();
                    var format = firstDataCell.FormatValue;
                    if (format is not null && context.TryGetDxfId(format, out var dxfId))
                        tableColumn.DataFormatId = dxfId;
                }
                else
                    tableColumn.DataFormatId = null;
                */

                if (xlField.GetCalculatedColumnFormula() is { } columnFormula)
                {
                    var formula = FormulaTransformation.GetFileText(TableNameVisitor.AddTableName(columnFormula.Text, xlTable.Worksheet, xlTable.Area.FirstPoint), xlTable.Worksheet.Workbook, xlTable.Worksheet);

                    while (formula.StartsWith("=") && formula.Length > 1)
                        formula = formula.Substring(1);

                    if (!String.IsNullOrWhiteSpace(formula))
                    {
                        tableColumn.CalculatedColumnFormula = new CalculatedColumnFormula
                        {
                            Text = XmlEncoder.EncodeString(formula),
                            Array = columnFormula.IsArray ? true : null
                        };
                    }
                }

                if (xlTable.ShowTotalsRow)
                {
                    if (xlField.TotalsRowFunction != XLTotalsRowFunction.None)
                    {
                        tableColumn.TotalsRowFunction = xlField.TotalsRowFunction.ToOpenXml();

                        if (xlField.TotalsRowFunction == XLTotalsRowFunction.Custom)
                        {
                            var totalsCell = (XLCell)xlField.TotalsCell!;
                            var formula = FormulaTransformation.GetFileText(TableNameVisitor.AddTableName(totalsCell.FormulaA1, xlTable.Worksheet, totalsCell.Point), xlTable.Worksheet.Workbook, xlTable.Worksheet);
                            tableColumn.TotalsRowFormula = new TotalsRowFormula
                            {
                                Text = XmlEncoder.EncodeString(formula),
                                Array = IsArrayFormula(totalsCell)
                            };
                        }
                    }

                    if (xlField.GetLabelOfTotalsCell() is { } totalsRowLabel)
                        tableColumn.TotalsRowLabel = XmlEncoder.EncodeString(totalsRowLabel, escapeLineFeed: true);
                }

                if (loadedColumn?.XmlColumnProperties is { } xmlColumnProperties)
                    tableColumn.XmlColumnProperties = (XmlColumnProperties)xmlColumnProperties.CloneNode(true);

                if (loadedColumn?.GetFirstChild<ExtensionList>() is { } columnExtensions)
                    tableColumn.AppendChild(columnExtensions.CloneNode(true));

                tableColumns.AppendChild(tableColumn);
            }

            var tableStyleInfo1 = new TableStyleInfo
            {
                ShowFirstColumn = xlTable.EmphasizeFirstColumn,
                ShowLastColumn = xlTable.EmphasizeLastColumn,
                ShowRowStripes = xlTable.ShowRowStripes,
                ShowColumnStripes = xlTable.ShowColumnStripes
            };

            if (xlTable.Theme != XLTableTheme.None)
                tableStyleInfo1.Name = xlTable.Theme.Name;

            if (xlTable.ShowAutoFilter)
            {
                var autoFilter1 = new AutoFilter();
                WorksheetPartWriter.PopulateAutoFilter(xlTable.AutoFilter, autoFilter1, context);

                table.AppendChild(autoFilter1);
            }

            if (xlTable.AutoFilter.SortState is { IsInTable: true } sortState)
                table.AppendChild(sortState.ToElement(context));

            table.AppendChild(tableColumns);
            table.AppendChild(tableStyleInfo1);

            if (xlTable.Extensions is { } extensions)
                table.AppendChild(extensions.CloneNode(true));

            foreach (var queryTablePart in tableDefinitionPart.QueryTableParts)
                RemoveQueryTableFields(queryTablePart, table);

            tableDefinitionPart.Table = table;
        }

        /// <summary>
        /// Remove the fields of a query table that refer to a deleted column. The query must not add the column again, so
        /// the query table gets the name of the deleted field.
        /// </summary>
        private static void RemoveQueryTableFields(QueryTablePart queryTablePart, Table table)
        {
            if (queryTablePart.QueryTable?.QueryTableRefresh is not { QueryTableFields: { } fields } refresh)
                return;

            var columnIds = table.TableColumns!.Elements<TableColumn>().Select(column => column.Id?.Value).ToHashSet();
            var removedFields = fields.Elements<QueryTableField>()
                .Where(field => field.TableColumnId?.Value is { } id && id != 0 && !columnIds.Contains(id))
                .ToList();
            if (removedFields.Count == 0)
                return;

            foreach (var field in removedFields)
            {
                field.Remove();
                if (field.Name?.Value is not { } name)
                    continue;

                refresh.QueryTableDeletedFields ??= new QueryTableDeletedFields();
                refresh.QueryTableDeletedFields.AppendChild(new DeletedField { Name = name });
            }

            fields.Count = (UInt32)fields.Elements<QueryTableField>().Count();
            if (refresh.QueryTableDeletedFields is { } deletedFields)
                deletedFields.Count = (UInt32)deletedFields.Elements<DeletedField>().Count();
        }

        /// <summary>
        /// Get the name of a cell style for the file. A table refers to a cell style by its name, so the workbook must have
        /// a style with this name.
        /// </summary>
        private static StringValue? GetStyleName(string? name, XLWorkbook workbook)
        {
            if (name is null || !workbook.Styles.CellStyles.Values.Any(style => style.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                return null;

            return XmlEncoder.EncodeString(name);
        }

        private static UInt32Value? GetDxfId(XLDxfValue? format, SaveContext context)
        {
            return format is not null ? context.GetDxfId(format) : null;
        }

        private static BooleanValue? IsArrayFormula(XLCell cell)
        {
            return cell.HasDynamicFormula || cell.HasArrayFormula ? true : null;
        }

        private static string GetTableName(XLTable xlTable, SaveContext context)
        {
            var originalTableName = xlTable.Name;
            // The name rules of the setter make each new name valid. A name from a file stays as it is,
            // because the formulas and the pivot sources of the file use that name. The save changes
            // the name only if an earlier saved table has the same name without case.
            var name = originalTableName;
            var i = 0;
            while (context.TableNames.Contains(name) || (i > 0 && IsUsedInWorkbook(name, xlTable.Worksheet.Workbook, context)))
            {
                i++;
                name = TableNameGenerator.AddNumber(originalTableName, i);
            }

            context.TableNames.Add(name);
            return name;
        }

        /// <summary>
        /// Gets a value that tells if a table or a defined name of the workbook uses the name. A new
        /// name must not be the name of a table that the save writes later.
        /// </summary>
        private static bool IsUsedInWorkbook(string name, XLWorkbook workbook, SaveContext context)
        {
            context.WorkbookTableNames ??= new HashSet<string>(
                workbook.Worksheets.SelectMany(ws => ws.Tables).Select(t => t.Name),
                XLHelper.NameComparer);
            return context.WorkbookTableNames.Contains(name) || workbook.HasDefinedName(name);
        }
    }
}
