// Keep this file CodeMaid organised and cleaned
using System;
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    public enum XLAllowedValues { AnyValue, WholeNumber, Decimal, Date, Time, TextLength, List, Custom }

    public enum XLErrorStyle { Stop, Warning, Information }

    public enum XLOperator { EqualTo, NotEqualTo, GreaterThan, LessThan, EqualOrGreaterThan, EqualOrLessThan, Between, NotBetween }

    /// <summary>
    /// A data validation rule for the cells of one or more ranges.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The relative references in the formulas are relative to the first cell of the first range. If that cell goes
    /// away, for example because of a delete, the formulas move to the first cell that stays.
    /// </para>
    /// <para>
    /// An insert or a delete of cells and a rename of a sheet change the references in the formulas, on all sheets.
    /// The load makes one rule for each rule in the file, also when it has many ranges. The save joins rules that do
    /// the same check in each cell.
    /// </para>
    /// </remarks>
    public interface IXLDataValidation
    {
        XLAllowedValues AllowedValues { get; set; }

        XLDateCriteria Date { get; }

        XLDecimalCriteria Decimal { get; }

        String ErrorMessage { get; set; }

        XLErrorStyle ErrorStyle { get; set; }

        String ErrorTitle { get; set; }

        Boolean IgnoreBlanks { get; set; }

        Boolean InCellDropdown { get; set; }

        String InputMessage { get; set; }

        String InputTitle { get; set; }

        String MaxValue { get; set; }

        String MinValue { get; set; }

        XLOperator Operator { get; set; }

        /// <summary>
        /// A collection of ranges the data validation rule applies too.
        /// </summary>
        IEnumerable<IXLRange> Ranges { get; }

        Boolean ShowErrorMessage { get; set; }

        //void Delete();
        //void CopyFrom(IXLDataValidation dataValidation);
        Boolean ShowInputMessage { get; set; }

        XLTextLengthCriteria TextLength { get; }

        XLTimeCriteria Time { get; }

        String Value { get; set; }

        XLWholeNumberCriteria WholeNumber { get; }

        /// <summary>
        /// Add a range to the collection of ranges this rule applies to.
        /// If the specified range does not belong to the worksheet of the data validation
        /// rule it is transferred to the target worksheet.
        /// </summary>
        /// <param name="range">A range to add.</param>
        void AddRange(IXLRange range);

        /// <summary>
        /// Add a collection of ranges to the collection of ranges this rule applies to.
        /// Ranges that do not belong to the worksheet of the data validation
        /// rule are transferred to the target worksheet.
        /// </summary>
        /// <param name="ranges">Ranges to add.</param>
        void AddRanges(IEnumerable<IXLRange> ranges);

        void Clear();

        /// <summary>
        /// Detach data validation rule of all ranges it applies to.
        /// </summary>
        void ClearRanges();

        void Custom(String customValidation);

        Boolean IsDirty();

        void List(String list);

        void List(String list, Boolean inCellDropdown);

        void List(IXLRange range);

        void List(IXLRange range, Boolean inCellDropdown);

        /// <summary>
        /// Remove the specified range from the collection of range this rule applies to.
        /// </summary>
        /// <param name="range">A range to remove.</param>
        bool RemoveRange(IXLRange range);
    }
}
