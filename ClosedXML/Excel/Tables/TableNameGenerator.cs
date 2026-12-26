using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel
{
    internal class TableNameGenerator
    {
        /// <summary>
        /// The maximum number of characters in the name of a table.
        /// </summary>
        private const int MaxNameLength = 255;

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
        /// Get the names of all tables of the workbook.
        /// </summary>
        internal static HashSet<string> GetTableNames(XLWorkbook workbook)
        {
            return new HashSet<string>(
                workbook.WorksheetsInternal.SelectMany<XLWorksheet, XLTable>(ws => ws.Tables).Select(table => table.Name),
                XLHelper.NameComparer);
        }

        /// <summary>
        /// Get a name for the copy of a table. The copy keeps the name, unless the workbook already uses it.
        /// </summary>
        /// <param name="workbook">The workbook of the copy.</param>
        /// <param name="tableName">The name of the copied table.</param>
        /// <param name="usedNames">
        /// The names of the tables of the workbook, and other names that the copy can't use. The method adds the new name.
        /// </param>
        internal static string GetCopyName(XLWorkbook workbook, string tableName, HashSet<string> usedNames)
        {
            var name = tableName;
            for (var i = 1; usedNames.Contains(name) || workbook.HasDefinedName(name); ++i)
                name = AddNumber(tableName, i);

            usedNames.Add(name);
            return name;
        }

        /// <summary>
        /// Add a number to the name of a table. The method shortens a name that is too long for the number.
        /// </summary>
        internal static string AddNumber(string tableName, int number)
        {
            var suffix = number.ToInvariantString();
            var name = Shorten(tableName, MaxNameLength - suffix.Length) + suffix;

            // A number after some names makes a cell reference, for example AB1. Excel rejects
            // such a name, so the name gets an underscore before the number.
            if (XLHelper.IsValidA1Address(name) || XLHelper.IsValidRCAddress(name))
                name = tableName + "_" + suffix;

            return name;
        }

        /// <summary>
        /// Remove the characters after the maximum length, for example to add a number to the name.
        /// </summary>
        internal static string Shorten(string name, int maxLength)
        {
            if (name.Length <= maxLength)
                return name;

            // Some letters have two UTF-16 code units. Do not keep only the first one.
            var length = char.IsHighSurrogate(name[maxLength - 1]) ? maxLength - 1 : maxLength;
            return name[..length];
        }
    }
}
