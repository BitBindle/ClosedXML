using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel
{
    internal class TableNameGenerator
    {
        /// <summary>
        /// Generate a non conflicting table name for the workbook
        /// </summary>
        /// <param name="workbook">Workbook to generate name for</param>
        /// <param name="baseTableName">"Base Table Name</param>
        /// <returns>Name for the table</returns>
        internal static string GetNewTableName(XLWorkbook workbook, string baseTableName = "Table")
        {
            var existingTableNames = new HashSet<String>(
                workbook.Worksheets
                    .SelectMany(ws => ws.Tables)
                    .Select(t => t.Name),
                StringComparer.OrdinalIgnoreCase);

            var i = 1;
            string tableName;
            do
            {
                tableName = baseTableName + i;
                i++;
            } while (existingTableNames.Contains(tableName) || workbook.HasDefinedName(tableName));

            return tableName;
        }

        /// <summary>
        /// Get a name for the copy of a table. The copy keeps the name, unless the workbook already uses it.
        /// </summary>
        /// <param name="workbook">The workbook of the copy.</param>
        /// <param name="tableName">The name of the copied table.</param>
        internal static string GetCopyName(XLWorkbook workbook, string tableName)
        {
            var usedNames = new HashSet<string>(
                workbook.WorksheetsInternal.SelectMany<XLWorksheet, XLTable>(ws => ws.Tables).Select(table => table.Name),
                XLHelper.NameComparer);

            var name = tableName;
            for (var i = 1; usedNames.Contains(name) || workbook.HasDefinedName(name); ++i)
                name = AddNumber(tableName, i);

            return name;
        }

        /// <summary>
        /// Add a number to the name of a table.
        /// </summary>
        internal static string AddNumber(string tableName, int number)
        {
            var name = tableName + number.ToInvariantString();

            // A number after some names makes a cell reference, for example AB1. Excel rejects
            // such a name, so the name gets an underscore before the number.
            if (XLHelper.IsValidA1Address(name) || XLHelper.IsValidRCAddress(name))
                name = tableName + "_" + number.ToInvariantString();

            return name;
        }
    }
}
