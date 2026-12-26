using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.CodeAnalysis;

namespace ClosedXML.Excel
{
    public interface IXLWorksheets : IEnumerable<IXLWorksheet>
    {
        int Count { get; }

        IXLWorksheet Add();

        IXLWorksheet Add(Int32 position);

        /// <summary>
        /// Add a worksheet after the last sheet.
        /// </summary>
        /// <param name="sheetName">The name of the new worksheet.</param>
        /// <exception cref="ArgumentException">
        /// The name is not valid, or a sheet of the workbook has the name. The sheet can also be a chart sheet.
        /// </exception>
        IXLWorksheet Add(String sheetName);

        /// <summary>
        /// Add a worksheet at a position.
        /// </summary>
        /// <param name="sheetName">The name of the new worksheet.</param>
        /// <param name="position">The position of the new worksheet. The first position is 1.</param>
        /// <exception cref="ArgumentException">
        /// The name is not valid, or a sheet of the workbook has the name. The sheet can also be a chart sheet.
        /// </exception>
        IXLWorksheet Add(String sheetName, Int32 position);

        IXLWorksheet Add(DataTable dataTable);

        IXLWorksheet Add(DataTable dataTable, String sheetName);

        /// <summary>
        /// Add a worksheet with a table at the cell <c>A1</c>.
        /// </summary>
        /// <param name="dataTable">The data of the table.</param>
        /// <param name="sheetName">The name of the new worksheet.</param>
        /// <param name="tableName">The name of the table. It is unique in the workbook.</param>
        /// <exception cref="ArgumentException">
        /// The name of the sheet or of the table is not valid, or the workbook already uses it. If a table of the workbook has the
        /// name, the method does not add the worksheet.
        /// </exception>
        IXLWorksheet Add(DataTable dataTable, String sheetName, String tableName);

        void Add(DataSet dataSet);

        Boolean Contains(String sheetName);

        void Delete(String sheetName);

        void Delete(Int32 position);

        /// <summary>
        /// Try to get a sheet of a workbook with the specified name. Sheet names are case-insensitive.
        /// </summary>
        /// <param name="sheetName">Name of sought sheet.</param>
        /// <param name="worksheet">Found sheet or null if sheet is not found.</param>
        /// <returns><c>true</c> when sheet was found or <c>false</c> when it wasn't.</returns>
        bool TryGetWorksheet(string sheetName, [NotNullWhen(true)] out IXLWorksheet? worksheet);

        /// <summary>
        /// Get a sheet of a workbook with specified name. Sheet names are case-insensitive.
        /// </summary>
        /// <param name="sheetName">Name of sought sheet.</param>
        /// <returns>Sheet with the specified name.</returns>
        /// <exception cref="KeyNotFoundException">When sheet with <paramref name="sheetName"/> isn't among the sheets.</exception>
        IXLWorksheet Worksheet(string sheetName);

        IXLWorksheet Worksheet(Int32 position);
    }
}
