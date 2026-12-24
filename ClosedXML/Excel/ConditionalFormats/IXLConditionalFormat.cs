using System;
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    public enum XLTimePeriod
    {
        Yesterday,
        Today,
        Tomorrow,
        InTheLast7Days,
        LastWeek,
        ThisWeek,
        NextWeek,
        LastMonth,
        ThisMonth,
        NextMonth
    }

    public enum XLIconSetStyle
    {
        ThreeArrows,
        ThreeArrowsGray,
        ThreeFlags,
        ThreeTrafficLights1,
        ThreeTrafficLights2,
        ThreeSigns,
        ThreeSymbols,
        ThreeSymbols2,
        FourArrows,
        FourArrowsGray,
        FourRedToBlack,
        FourRating,
        FourTrafficLights,
        FiveArrows,
        FiveArrowsGray,
        FiveRating,
        FiveQuarters
    }

    public enum XLConditionalFormatType
    {
        Expression,
        CellIs,
        ColorScale,
        DataBar,
        IconSet,
        Top10,
        IsUnique,
        IsDuplicate,
        ContainsText,
        NotContainsText,
        StartsWith,
        EndsWith,
        IsBlank,
        NotBlank,
        IsError,
        NotError,
        TimePeriod,
        AboveAverage
    }

    public enum XLCFOperator { Equal, NotEqual, GreaterThan, LessThan, EqualOrGreaterThan, EqualOrLessThan, Between, NotBetween, Contains, NotContains, StartsWith, EndsWith }

    public interface IXLConditionalFormat
    {
        IXLStyle Style { get; set; }

        IXLStyle WhenIsBlank();

        IXLStyle WhenNotBlank();

        IXLStyle WhenIsError();

        IXLStyle WhenNotError();

        IXLStyle WhenDateIs(XLTimePeriod timePeriod);

        /// <summary>
        /// Format a cell when its text contains <paramref name="value"/>.
        /// </summary>
        /// <param name="value">The literal text to find. The method does not trim the text. A leading <c>=</c> is a part of the text, not the start of a formula.</param>
        IXLStyle WhenContains(String value);

        /// <summary>
        /// Format a cell when its text does not contain <paramref name="value"/>.
        /// </summary>
        /// <param name="value">The literal text to find. The method does not trim the text. A leading <c>=</c> is a part of the text, not the start of a formula.</param>
        IXLStyle WhenNotContains(String value);

        /// <summary>
        /// Format a cell when its text starts with <paramref name="value"/>.
        /// </summary>
        /// <param name="value">The literal text to find. The method does not trim the text. A leading <c>=</c> is a part of the text, not the start of a formula.</param>
        IXLStyle WhenStartsWith(String value);

        /// <summary>
        /// Format a cell when its text ends with <paramref name="value"/>.
        /// </summary>
        /// <param name="value">The literal text to find. The method does not trim the text. A leading <c>=</c> is a part of the text, not the start of a formula.</param>
        IXLStyle WhenEndsWith(String value);

        IXLStyle WhenEquals(String value);

        IXLStyle WhenNotEquals(String value);

        IXLStyle WhenGreaterThan(String value);

        IXLStyle WhenLessThan(String value);

        IXLStyle WhenEqualOrGreaterThan(String value);

        IXLStyle WhenEqualOrLessThan(String value);

        IXLStyle WhenBetween(String minValue, String maxValue);

        IXLStyle WhenNotBetween(String minValue, String maxValue);

        IXLStyle WhenEquals(Double value);

        IXLStyle WhenNotEquals(Double value);

        IXLStyle WhenGreaterThan(Double value);

        IXLStyle WhenLessThan(Double value);

        IXLStyle WhenEqualOrGreaterThan(Double value);

        IXLStyle WhenEqualOrLessThan(Double value);

        IXLStyle WhenBetween(Double minValue, Double maxValue);

        IXLStyle WhenNotBetween(Double minValue, Double maxValue);

        IXLStyle WhenIsDuplicate();

        IXLStyle WhenIsUnique();

        IXLStyle WhenIsTrue(String formula);

        IXLStyle WhenIsTop(Int32 value, XLTopBottomType topBottomType = XLTopBottomType.Items);

        IXLStyle WhenIsBottom(Int32 value, XLTopBottomType topBottomType);

        IXLCFColorScaleMin ColorScale();

        IXLCFDataBarMin DataBar(XLColor color, Boolean showBarOnly = false);

        IXLCFDataBarMin DataBar(XLColor positiveColor, XLColor negativeColor, Boolean showBarOnly = false);

        IXLCFIconSet IconSet(XLIconSetStyle iconSetStyle, Boolean reverseIconOrder = false, Boolean showIconOnly = false);

        XLConditionalFormatType ConditionalFormatType { get; }

        XLIconSetStyle IconSetStyle { get; }

        XLTimePeriod TimePeriod { get; }

        Boolean ReverseIconOrder { get; }

        Boolean ShowIconOnly { get; }

        Boolean ShowBarOnly { get; }

        /// <summary>
        /// The data bar has a gradient fill. If the value is <c>false</c>, the data bar has a solid fill.
        /// Only a data bar uses this value. The default value is <c>true</c>.
        /// </summary>
        Boolean Gradient { get; set; }

        Boolean StopIfTrue { get; }

        /// <summary>
        /// The first of the <see cref="Ranges"/>.
        /// </summary>
        IXLRange Range { get; set; }

        /// <summary>
        /// Get or set all ranges the conditional format applies to.
        /// </summary>
        /// <remarks>
        /// The relative references in the formulas are relative to the first cell of the first range. If a delete or a
        /// clear removes that cell, the formulas move to the first cell that stays.
        /// </remarks>
        /// <exception cref="ArgumentException">If sequence contains no elements or the range is from different worksheet.</exception>
        IEnumerable<IXLRange> Ranges { get; set; }

        XLDictionary<XLFormula?> Values { get; }

        XLDictionary<XLColor> Colors { get; }

        XLDictionary<XLCFContentType> ContentTypes { get; }

        XLDictionary<XLCFIconSetOperator> IconSetOperators { get; }

        XLCFOperator Operator { get; }

        Boolean Bottom { get; }

        Boolean Percent { get; }

        IXLConditionalFormat SetStopIfTrue();

        IXLConditionalFormat SetStopIfTrue(Boolean value);

        IXLConditionalFormat CopyTo(IXLWorksheet targetSheet);
    }
}
