using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Xml;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.Formatting;
using ClosedXML.Extensions;
using ClosedXML.IO;
using ClosedXML.Parser;
using DocumentFormat.OpenXml.Spreadsheet;
using StringItem = ClosedXML.Excel.CalcEngine.OneOf<string, ClosedXML.Excel.XLImmutableRichText>;

namespace ClosedXML.Excel.IO;

/// <summary>
/// A state based reader for <c>CT_SheetData</c>.
/// </summary>
internal partial class SheetDataReader
{
    private static readonly string[] DateCellFormats =
    {
        "yyyy'-'MM'-'dd'T'HH':'mm':'ss.FFFFFFF", // Format of OpenXML SDK and Excel in strict mode. The fraction is optional.
        "yyyy-MM-ddTHH:mm", "yyyy-MM-dd" // Formats accepted by Excel.
    };

    /// <summary>
    /// The formats of a time without a date, see "Dates and Times" in ECMA-376 Part 1.
    /// </summary>
    private static readonly string[] TimeCellFormats = { "HH':'mm':'ss.FFFFFFF", "HH':'mm" };

    /// <summary>
    /// The first day of the date system that has all ISO 8601 dates. Its serial number is 0.
    /// </summary>
    private static readonly DateTime FirstDay = new(1899, 12, 30);

    /// <summary>
    /// The compatible date system has this day, but the Gregorian calendar does not.
    /// </summary>
    private const string LeapDay1900 = "1900-02-29";

    private readonly string _ns = OpenXmlConst.Main2006SsNs;
    private readonly XmlTreeReader _reader;
    private readonly XLWorksheet _ws;
    private readonly XLWorkbookStyles _styles;
    private readonly RstReader _rstReader;
    private readonly List<StringItem> _sst;
    private readonly Dictionary<uint, string> _sharedFormulasR1C1 = new();

    private int _row;
    private int _column;
    private string? _formulaText;
    private string? _formulaType;
    private bool _formulaAca;
    private Area? _formulaArea;
    private bool _formulaDt2D;
    private bool _formulaDtr;
    private bool _formulaDel1;
    private bool _formulaDel2;
    private Point? _formulaR1;
    private Point? _formulaR2;
    private bool _formulaCa;
    private uint? _formulaSi;

    /// <summary>
    /// The buffer for the content of a <c>v</c> element. The reader uses it again for each cell.
    /// </summary>
    private char[] _cellValueBuffer = new char[64];

    private readonly LoadContext _context;

    /// <summary>
    /// The dynamic array formulas with their spill ranges.
    /// </summary>
    private readonly List<(Point Cell, XLCellFormula Formula, Area SpillRange)> _dynamicFormulas = new();

    internal SheetDataReader(XmlTreeReader reader, XLWorksheet ws, XLWorkbookStyles styles, List<StringItem> sst, LoadContext context)
    {
        _context = context;
        _reader = reader;
        _ws = ws;
        _styles = styles;
        _rstReader = new RstReader(reader, styles);
        _sst = sst;
    }

    [MemberNotNullWhen(true, [nameof(_formulaText), nameof(_formulaType)])]
    private bool HasFormula { get; set; }

    internal Xpr ParseCtSheetData(string elementName, string ns)
    {
        _row = 0;
        _column = 0;
        ResetFormula();
        return ParseSheetData(elementName, ns);
    }

    /// <summary>
    /// Read the content of a <c>v</c> element. The method does not make a new string. The result
    /// is a slice of a buffer, and the next cell value replaces it.
    /// </summary>
    private Xpr<ReadOnlyMemory<char>> ParseCellValue(string elementName, string ns)
    {
        if (!_reader.TryOpen(elementName, ns))
        {
            return Xpr.Fail<ReadOnlyMemory<char>>();
        }

        var length = _reader.GetContent(ref _cellValueBuffer);
        _reader.Close(elementName, ns);
        return Xpr.From(new ReadOnlyMemory<char>(_cellValueBuffer, 0, length));
    }

    private Xpr ParseExtensionList(string elementName, string ns)
    {
        if (!_reader.TryOpen(elementName, ns))
        {
            return Xpr.Fail();
        }

        _reader.Skip(elementName);
        return Xpr.Success();
    }

    partial void OnRowParsing(uint? r, uint s, bool customFormat, double? ht, bool hidden, bool customHeight, byte outlineLevel, bool collapsed, bool thickTop, bool thickBot, bool ph, double? dyDescent)
    {
        // Row number is an optional attribute. If not specified, it should be a next row from the last read row.
        _row = r is null ? _row + 1 : checked((int)r.Value);
        _column = 1;
        _ = s;
        _ = customFormat;
        _ = ht;
        _ = hidden;
        _ = customHeight;
        _ = outlineLevel;
        _ = collapsed;
        _ = thickTop;
        _ = thickBot;
        _ = ph;
        _ = dyDescent;
    }

    partial void OnRowParsed(uint? r, uint s, bool customFormat, double? ht, bool hidden, bool customHeight, byte outlineLevel, bool collapsed, bool thickTop, bool thickBot, bool ph, double? dyDescent)
    {
        var rowIndex = r is null ? _row : checked((int)r.Value);
        var xlRow = _ws.Row(rowIndex, false);

        if (ht is not null)
        {
            xlRow.Height = ht.Value;
        }
        else
        {
            xlRow.Loading = true;
            xlRow.Height = _ws.RowHeight;
            xlRow.Loading = false;
        }

        if (dyDescent is not null)
            xlRow.DyDescent = dyDescent.Value;

        if (hidden)
            xlRow.Hide();

        if (collapsed)
            xlRow.Collapsed = true;

        if (outlineLevel > 0)
            xlRow.OutlineLevel = Math.Min((int)outlineLevel, XLHelper.MaxOutlineLevel);

        if (ph)
            xlRow.ShowPhonetic = true;

        if (customFormat)
            xlRow.FormatValue = _styles.CellFormats[checked((int)s)];
    }

    partial void OnCellFormulaParsed(string formula, string t, bool aca, Area? @ref, bool dt2D, bool dtr, bool del1, bool del2, Point? r1, Point? r2, bool ca, uint? si, bool bx)
    {
        HasFormula = true;

        // The formula text is an ST_Xstring. It can contain escaped characters (_xHHHH_).
        _formulaText = XStringConvert.Decode(formula);
        _formulaType = t;
        _formulaAca = aca;
        _formulaArea = @ref;
        _formulaDt2D = dt2D;
        _formulaDtr = dtr;
        _formulaDel1 = del1;
        _formulaDel2 = del2;
        _formulaR1 = r1;
        _formulaR2 = r2;
        _formulaCa = ca;
        _formulaSi = si;
        _ = bx; // bx attribute of cell formula is not ever used, per MS-OI29500 2.1.620
    }

    partial void OnCellParsed(ReadOnlyMemory<char>? v, StringItem? @is, Point? r, uint s, string t, uint cm, uint vm, bool ph)
    {
        var cellAddress = r ?? new Point(_row, _column);

        var dataType = t switch
        {
            "b" => CellValues.Boolean,
            "n" => CellValues.Number,
            "e" => CellValues.Error,
            "s" => CellValues.SharedString,
            "str" => CellValues.String,
            "inlineStr" => CellValues.InlineString,
            "d" => CellValues.Date,
            _ => throw new FormatException("Unknown cell type.")
        };

        var xlCell = _ws.Cell(cellAddress.Row, cellAddress.Column);

        var xfId = checked((int)s);
        var cellFormat = _ws.Workbook.Styles.CellFormats[xfId];
        xlCell.FormatValue = cellFormat;

        var showPhonetic = ph;
        if (showPhonetic)
            xlCell.ShowPhonetic = true;

        // The formula keeps the property of a dynamic array formula. The writer sets the index of the property.
        var isDynamic = _context.DynamicArrayMetaIndexes.Contains(cm);
        var cellMetaIndex = cm != 0 && !isDynamic ? cm : (uint?)null;
        if (cellMetaIndex is not null)
            xlCell.CellMetaIndex = cellMetaIndex.Value;

        var valueMetaIndex = vm != 0 ? vm : (uint?)null;
        if (valueMetaIndex is not null)
            xlCell.ValueMetaIndex = valueMetaIndex.Value;

        var cellHasFormula = HasFormula;
        XLCellFormula? formula = null;
        if (cellHasFormula)
            formula = SetCellFormula(cellAddress, isDynamic);

        // Unified code to load value. Value can be empty and only type specified (e.g. when formula doesn't save values)
        // String type is only for formulas, while shared string/inline string/date is only for pure cell values.
        if (v is { } cellValue)
        {
            var cellValueSpan = cellValue.Span;

            // A value with an escaped character (_xHHHH_) needs a decoded copy.
            if (cellValueSpan.Contains('_'))
                cellValueSpan = XStringConvert.Decode(cellValueSpan.ToString()).AsSpan();

            SetCellValue(dataType, cellValueSpan, xlCell, cellFormat);
        }
        else
        {
            // A string cell must contain at least empty string.
            if (dataType.Equals(CellValues.SharedString) || dataType.Equals(CellValues.String))
                xlCell.SetOnlyValue(string.Empty);
        }

        // If the cell doesn't contain value, we should invalidate it, otherwise rely on the stored value.
        // The value is likely more reliable. It should be set when cellFormula.CalculateCell is set or
        // when value is missing. Formula can be null in some cases, e.g. slave cells of array formula.
        if (formula is not null && !v.HasValue)
        {
            formula.IsDirty = true;
        }

        // The file has the text #VALUE! for #SPILL! and #CALC!, so only a calculation finds the correct error.
        if (formula is { IsDynamic: true } && xlCell.CachedValue is { IsError: true } value && value.GetError() == XLError.IncompatibleValue)
            formula.IsDirty = true;

        // Inline text is dealt separately, because it is in a separate element.
        //var cellHasInlineString = @is is not null;
        if (@is is not null)
        {
            if (dataType == CellValues.InlineString)
            {
                xlCell.ShareString = false;
                if (@is.Value.TryPickT0(out var text, out var richText))
                    xlCell.SetOnlyValue(text);
                else
                    SetCellText(xlCell, richText);
            }
        }

        _column = cellAddress.Column + 1;
        ResetFormula();
    }

    private XLCellFormula? SetCellFormula(Point cellAddress, bool isDynamic)
    {
        if (!HasFormula)
            return null;

        var formulaSlice = _ws.Internals.CellsCollection.FormulaSlice;
        var valueSlice = _ws.Internals.CellsCollection.ValueSlice;

        var formulaType = _formulaType switch
        {
            "" or "normal" => CellFormulaValues.Normal,
            "array" => CellFormulaValues.Array,
            "dataTable" => CellFormulaValues.DataTable,
            "shared" => CellFormulaValues.Shared,
            _ => throw new NotSupportedException("Unknown formula type.")
        };

        // Always set shareString flag to `false`, because the text result of
        // formula is stored directly in the sheet, not shared string table.
        XLCellFormula? formula = null;
        var formulaText = FormulaTransformation.RestoreSpillOperator(_formulaText);
        if (formulaType == CellFormulaValues.Normal)
        {
            // Excel writes <f ca="1"/> for the other cells of an array with a volatile function. The formula is in the first cell.
            if (formulaText.Length == 0 || IsInArray())
                return null;

            formula = XLCellFormula.NormalA1(formulaText);
            formulaSlice.Set(cellAddress, formula);
            valueSlice.SetShareString(cellAddress, false);
        }
        else if (formulaType == CellFormulaValues.Array && isDynamic && _formulaArea is { } spillRange)
        {
            // The file has no formula in the other cells of the spill range, but they are read later.
            formula = XLCellFormula.DynamicA1(formulaText);
            formulaSlice.Set(cellAddress, formula);
            valueSlice.SetShareString(cellAddress, false);
            _dynamicFormulas.Add((cellAddress, formula, spillRange));
        }
        else if (formulaType == CellFormulaValues.Array && _formulaArea is { } arrayArea) // Child cells of an array may have array type, but not ref, that is reserved for master cell
        {
            var aca = _formulaAca;

            // Because cells are read from top-to-bottom, from left-to-right, none of child cells have
            // a formula yet. Also, Excel doesn't allow change of array data, only through parent formula.
            formula = XLCellFormula.Array(formulaText, arrayArea, aca);
            formulaSlice.SetArray(arrayArea, formula);

            for (var col = arrayArea.FirstPoint.Column; col <= arrayArea.LastPoint.Column; ++col)
            {
                for (var row = arrayArea.FirstPoint.Row; row <= arrayArea.LastPoint.Row; ++row)
                {
                    valueSlice.SetShareString(new Point(row, col), false);
                }
            }
        }
        else if (formulaType == CellFormulaValues.Shared && _formulaSi is { } sharedIndex)
        {
            // Shared formulas are rather limited in use and parsing, even by Excel
            // https://stackoverflow.com/questions/54654993. Therefore we accept them,
            // but don't output them. Shared formula is created, when user in Excel
            // takes a supported formula and drags it to more cells.
            if (!_sharedFormulasR1C1.TryGetValue(sharedIndex, out var sharedR1C1Formula))
            {
                // Spec: The first formula in a group of shared formulas is saved
                // in the f element. This is considered the 'master' formula cell.
                // The other cells of the group need the text, also if this cell can't have the formula.
                // The key reason why Excel hates shared formulas is likely relative addressing and the messy situation it creates
                var formulaR1C1 = FormulaConverter.ToR1C1(formulaText, cellAddress.Row, cellAddress.Column);
                _sharedFormulasR1C1.Add(sharedIndex, formulaR1C1);
                if (IsInArray())
                    return null;

                formula = XLCellFormula.NormalA1(formulaText);
                formulaSlice.Set(cellAddress, formula);
            }
            else
            {
                // Spec: The formula expression for a cell that is specified to be part of a shared formula
                // (and is not the master) shall be ignored, and the master formula shall override.
                if (IsInArray())
                    return null;

                var sharedFormulaA1 = FormulaConverter.ToA1(sharedR1C1Formula, cellAddress.Row, cellAddress.Column);
                formula = XLCellFormula.NormalA1(sharedFormulaA1);
                formulaSlice.Set(cellAddress, formula);
            }

            valueSlice.SetShareString(cellAddress, false);
        }
        else if (formulaType == CellFormulaValues.DataTable && _formulaArea is { } dataTableArea)
        {
            var is2D = _formulaDt2D;
            var input1Deleted = _formulaDel1;
            var input1 = _formulaR1 ?? throw PartStructureException.MissingAttribute("r1");
            if (is2D)
            {
                // Input 2 is only used for 2D tables
                var input2Deleted = _formulaDel2;
                var input2 = _formulaR2 ?? throw PartStructureException.MissingAttribute("r2");
                formula = XLCellFormula.DataTable2D(dataTableArea, input1, input1Deleted, input2, input2Deleted);
                formulaSlice.Set(cellAddress, formula);
            }
            else
            {
                var isRowDataTable = _formulaDtr;
                formula = XLCellFormula.DataTable1D(dataTableArea, input1, input1Deleted, isRowDataTable);
                formulaSlice.Set(cellAddress, formula);
            }

            valueSlice.SetShareString(cellAddress, false);
        }

        return formula;

        // A formula with a text in a cell of an array is an error of the file. The repair of Excel removes the formula. The value of
        // the cell can be the result of the removed formula, so the array needs a calculation.
        bool IsInArray()
        {
            if (formulaSlice.Get(cellAddress) is not { Type: FormulaType.Array } array)
                return false;

            _ws.Workbook.CalcEngine.OnResultSetInLoad(_ws, array.Range.FirstPoint, array);
            return true;
        }
    }

    /// <summary>
    /// Set the spill ranges of the dynamic array formulas. Call it when all cells are read.
    /// </summary>
    internal void SetSpillRanges()
    {
        var spills = _ws.Internals.CellsCollection.FormulaSlice.Spills;
        foreach (var (cell, formula, spillRange) in _dynamicFormulas)
            spills.SetLoadedRange(cell, formula, spillRange);
    }

    private void SetCellValue(CellValues dataType, ReadOnlySpan<char> cellValue, XLCell xlCell, XLCellFormatValue format)
    {
        if (dataType == CellValues.Number)
        {
            // XLCell is by default blank, so no need to set it.
            if (TryParseNumber(cellValue, out var number))
            {
                var numberDataType = format.NumberFormat.GetNumberDataType();
                var cellNumber = numberDataType switch
                {
                    XLDataType.DateTime => GetSerialDateValue(number),
                    XLDataType.TimeSpan => XLCellValue.FromSerialTimeSpan(number),
                    _ => number // Normal number
                };
                xlCell.SetOnlyValue(cellNumber);
            }
        }
        else if (dataType == CellValues.SharedString)
        {
            if (int.TryParse(cellValue, XLHelper.NumberStyle, XLHelper.ParseCulture, out var sharedStringId)
                && sharedStringId >= 0 && sharedStringId < _sst.Count)
            {
                var sharedString = _sst[sharedStringId];
                SetCellText(xlCell, sharedString);
            }
            else
                xlCell.SetOnlyValue(string.Empty);
        }
        else if (dataType == CellValues.String) // A plain string that is a result of a formula calculation
        {
            xlCell.SetOnlyValue(cellValue.ToString());
        }
        else if (dataType == CellValues.Boolean)
        {
            var isTrue = cellValue.Equals("1", StringComparison.Ordinal) ||
                         cellValue.Equals("TRUE", StringComparison.OrdinalIgnoreCase);
            xlCell.SetOnlyValue(isTrue);
        }
        else if (dataType == CellValues.Error)
        {
            if (XLErrorParser.TryParseError(cellValue.ToString(), out var error))
                xlCell.SetOnlyValue(error);
        }
        else if (dataType == CellValues.Date)
        {
            xlCell.SetOnlyValue(GetDateCellValue(cellValue, format));
        }
    }

    private XLCellValue GetDateCellValue(ReadOnlySpan<char> cellValue, XLCellFormatValue format)
    {
        // Technically, cell can contain date as ISO8601 string, but not rarely used due
        // to inconsistencies between ISO and serial date time representation.
        var text = RemoveTimeZone(cellValue.Trim());
        if (TryParseDate(text, out var date))
            return GetIsoDateValue(date, cellValue, format);

        if (!_ws.Workbook.Use1904DateSystem && !_context.HasFullDateRange && text.StartsWith(LeapDay1900) &&
            TryParseDate(string.Concat("1900-02-28", text[LeapDay1900.Length..]), out var dayBefore))
        {
            var serialNumber = dayBefore.ToSerialDateTime() + 1;
            return format.NumberFormat.HasTimeWithoutDate()
                ? XLCellValue.FromSerialTimeSpan(serialNumber)
                : XLCellValue.FromSerialDateTime(serialNumber);
        }

        if (TimeOnly.TryParseExact(text, TimeCellFormats, XLHelper.ParseCulture, DateTimeStyles.None, out var time))
            return time.ToTimeSpan();

        if (TryParseDuration(text, out var duration))
            return duration;

        // Some producers write a serial date number into a date cell.
        if (TryParseNumber(cellValue, out var serialDate) && IsSerialDate(serialDate))
            return GetSerialDateValue(serialDate);

        // One cell must not prevent the load of a strict file, where Excel writes each date as a text.
        if (_context.IsStrict)
            return cellValue.ToString();

        throw new FormatException($"The value '{cellValue.ToString()}' of a date cell is not an ISO 8601 date or a serial date.");
    }

    private static bool TryParseDate(ReadOnlySpan<char> text, out DateTime date)
    {
        return DateTime.TryParseExact(text, DateCellFormats, XLHelper.ParseCulture, DateTimeStyles.None, out date);
    }

    /// <summary>
    /// Remove the <c>Z</c> or the offset, for example <c>+02:00</c>. A workbook has no time zone, so the cell keeps the
    /// date and the time of the text.
    /// </summary>
    private static ReadOnlySpan<char> RemoveTimeZone(ReadOnlySpan<char> text)
    {
        return text switch
        {
            [.. var local, 'Z'] => local,
            [.. var local, '+' or '-', >= '0' and <= '9', >= '0' and <= '9', ':', >= '0' and <= '9', >= '0' and <= '9'] => local,
            _ => text
        };
    }

    /// <summary>
    /// Is the number in the range of <see cref="DateTime"/>? A transitional file with the 1900 date system can have a different
    /// number in a date cell, as it can have it in a number cell.
    /// </summary>
    private bool IsSerialDate(double number)
    {
        if (!_context.IsStrict && !_ws.Workbook.Use1904DateSystem)
            return double.IsFinite(number);

        return number > -657435 && number < 2958466 - (_ws.Workbook.Use1904DateSystem ? XLHelper.Calendar1904Offset : 0);
    }

    /// <summary>
    /// ECMA-376 does not define a duration for a cell. According to the source code of openpyxl, Excel writes it to a
    /// strict file.
    /// </summary>
    private static bool TryParseDuration(ReadOnlySpan<char> text, out TimeSpan duration)
    {
        duration = default;
        if (!text.StartsWith("P") && !text.StartsWith("-P"))
            return false;

        try
        {
            duration = XmlConvert.ToTimeSpan(text.ToString());
            return true;
        }
        catch (Exception ex) when (ex is FormatException or OverflowException)
        {
            return false;
        }
    }

    /// <summary>
    /// Get the value of an ISO 8601 date. The workbook keeps the day of a date, although a different date system can have
    /// a different serial number for it. A time span has no day, so it keeps the serial number.
    /// </summary>
    private XLCellValue GetIsoDateValue(DateTime date, ReadOnlySpan<char> cellValue, XLCellFormatValue format)
    {
        // Another program can use this day for a time in each date system.
        if (date.Date == FirstDay)
            return date.TimeOfDay;

        var time = date - FirstDay;
        var is1904 = _ws.Workbook.Use1904DateSystem;
        if (time < TimeSpan.FromDays(is1904 ? XLHelper.Calendar1904Offset : 0))
        {
            // The date system of the workbook does not have the date. Excel also makes a text from such a date that a
            // user types.
            return cellValue.Trim().ToString();
        }

        if (!format.NumberFormat.HasTimeWithoutDate())
            return date;

        if (is1904)
            return time - TimeSpan.FromDays(XLHelper.Calendar1904Offset);

        return _context.HasFullDateRange ? time : XLCellValue.FromSerialTimeSpan(date.ToSerialDateTime());
    }

    private XLCellValue GetSerialDateValue(double serialDate)
    {
        // Internally ClosedXML stores cells as standard 1900-based style
        // so if a workbook is in 1904-format, we do that adjustment here and when saving.
        // The 1904 date system has no day 1900-02-29, so its serial date needs no correction.
        // An ISO 8601 date is the same in both date systems, so it needs no adjustment.
        return _ws.Workbook.Use1904DateSystem
            ? DateTime.FromOADate(serialDate).AddDays(XLHelper.Calendar1904Offset)
            : XLCellValue.FromSerialDateTime(serialDate);
    }

    private static bool TryParseNumber(ReadOnlySpan<char> text, out double number)
    {
        return double.TryParse(text, XLHelper.NumberStyle, XLHelper.ParseCulture, out number);
    }

    private void SetCellText(XLCell xlCell, StringItem sharedString)
    {
        var valueSlice = _ws.Internals.CellsCollection.ValueSlice;
        if (sharedString.TryPickT0(out var plainText, out var richText))
        {
            valueSlice.SetCellValue(xlCell.Point, plainText);
        }
        else
        {
            var cellFormat = _ws.GetStyleValue(xlCell.Point);
            var adjustedRichText = richText.WithBaseFont(cellFormat.Font);
            valueSlice.SetRichText(xlCell.Point, adjustedRichText);
        }
    }

    private void ResetFormula()
    {
        HasFormula = false;
        _formulaText = null;
        _formulaType = null;
        _formulaAca = false;
        _formulaArea = null;
        _formulaDt2D = false;
        _formulaDtr = false;
        _formulaDel1 = false;
        _formulaDel2 = false;
        _formulaR1 = null;
        _formulaR2 = null;
        _formulaCa = false;
        _formulaSi = null;
    }
}
