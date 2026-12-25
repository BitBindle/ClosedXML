using System.Linq;

namespace ClosedXML.Excel
{
    /// <summary>
    /// Calculates the formulas in the header rows of all tables of a workbook, so that the tables have the names of the new
    /// results. A read of the names and a calculation can each change the cells that the other one uses.
    /// </summary>
    internal static class HeaderRowCalculation
    {
        /// <summary>
        /// The formula of a total has the name of its field. A header formula can read such a total, so a new name makes a second
        /// calculation necessary. The limit stops formulas that change after each calculation. They keep the last result.
        /// </summary>
        private const int MaxCalculations = 10;

        /// <summary>
        /// Write the names to the empty header cells, calculate the header cells and read the names of the results. After the
        /// method, only a formula that fails or that changes after each calculation needs a calculation. Without such a formula, a
        /// second call changes nothing.
        /// </summary>
        /// <param name="workbook">The workbook with the tables. The header formulas of a table can read a different table.</param>
        /// <param name="table">A table that can be missing in the tables of its sheet, for example from <see cref="IXLRange.AsTable()"/>.</param>
        internal static void Calculate(XLWorkbook workbook, XLTable? table = null)
        {
            var engine = workbook.CalcEngine;
            var tables = workbook.WorksheetsInternal
                .SelectMany<XLWorksheet, XLTable>(sheet => sheet.Tables)
                .Where(sheetTable => !ReferenceEquals(sheetTable, table))
                .ToList();
            if (table is not null)
                tables.Add(table);

            // A name in an empty header cell blocks a spill range that fills the cell.
            engine.CalculateSpills(workbook);
            long? calculatedVersion = null;
            for (var calculations = 0; ; ++calculations)
            {
                foreach (var tableToRead in tables)
                    tableToRead.ReadUniqueFieldNames();

                // The read changed no cell, so a new calculation has the same results.
                var version = engine.ContentVersion;
                if (version == calculatedVersion || calculations == MaxCalculations)
                    return;

                // A formula of a different cell can fill a cell that a header formula reads.
                engine.CalculateSpills(workbook);
                if (tables.Any(tableToCalculate => tableToCalculate.HasHeaderCellToCalculate()))
                    engine.CalculateFormulas(workbook);

                calculatedVersion = engine.ContentVersion;
                if (calculatedVersion == version)
                    return;
            }
        }
    }
}
