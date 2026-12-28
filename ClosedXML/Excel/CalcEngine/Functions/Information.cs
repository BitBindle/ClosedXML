using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ClosedXML.Excel.Formatting;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    internal static class Information
    {
        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("CELL", 1, 2, Cell, FunctionFlags.Range | FunctionFlags.Volatile, AllowRange.Only, 1);
            ce.RegisterFunction("ERROR.TYPE", 1, 1, ErrorType, FunctionFlags.Scalar);
            ce.RegisterFunction("INFO", 1, 1, Adapt(Info), FunctionFlags.Scalar | FunctionFlags.Volatile);
            ce.RegisterFunction("ISBLANK", 1, 1, AdaptPredicate(IsBlank), FunctionFlags.Scalar);
            ce.RegisterFunction("ISERR", 1, 1, AdaptPredicate(IsErr), FunctionFlags.Scalar);
            ce.RegisterFunction("ISERROR", 1, 1, AdaptPredicate(IsError), FunctionFlags.Scalar);
            ce.RegisterFunction("ISEVEN", 1, 1, Adapt(IsEven), FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("ISFORMULA", 1, 1, IsFormula, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All);
            ce.RegisterFunction("ISLOGICAL", 1, 1, AdaptPredicate(IsLogical), FunctionFlags.Scalar);
            ce.RegisterFunction("ISNA", 1, 1, AdaptPredicate(IsNa), FunctionFlags.Scalar);
            ce.RegisterFunction("ISNONTEXT", 1, 1, AdaptPredicate(IsNonText, lambdaResult: true), FunctionFlags.Scalar);
            ce.RegisterFunction("ISNUMBER", 1, 1, AdaptPredicate(IsNumber), FunctionFlags.Scalar);
            ce.RegisterFunction("ISODD", 1, 1, Adapt(IsOdd), FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("ISREF", 1, 1, Adapt(IsRef), FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("ISTEXT", 1, 1, AdaptPredicate(IsText), FunctionFlags.Scalar);
            ce.RegisterFunction("N", 1, 1, Adapt(N), FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("NA", 0, 0, NA, FunctionFlags.Scalar);
            ce.RegisterFunction("SHEET", 0, 1, Sheet, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All);
            ce.RegisterFunction("SHEETS", 0, 1, Sheets, FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.All);
            ce.RegisterFunction("TYPE", 1, 1, Adapt(Type), FunctionFlags.Range, AllowRange.All);
            ce.KeepFirstResult("ISFORMULA");

            ce.RefuseSheetRanges(XLError.IncompatibleValue, "N");
        }

        /// <summary>
        /// Create a function that has the same result for each lambda. A lambda is not an error, a text or a number.
        /// </summary>
        private static CalcEngineFunction AdaptPredicate(Func<ScalarValue, bool> predicate, bool lambdaResult = false)
        {
            var function = Adapt((CalcContext _, ScalarValue value) => (AnyValue)predicate(value));
            return (ctx, args) => args[0].IsLambda ? lambdaResult : function(ctx, args);
        }

        private static AnyValue Cell(CalcContext ctx, Span<AnyValue> args)
        {
            if (!ToText(args[0], ctx).TryPickT0(out var infoType, out var infoTypeError))
                return infoTypeError;

            // Without a reference, Excel uses the cell that the user selects in the window.
            if (args.Length == 1 || args[1].IsBlank)
                return XLError.NoValueAvailable;

            if (!args[1].TryPickArea(out var area, out var error))
                return args[1].IsReference ? XLError.IncompatibleValue : error;

            var sheet = area.Worksheet;
            if (sheet is { Workbook.IsExternalBook: true })
                return XLError.NoValueAvailable;

            var point = Area.FromRangeAddress(area).FirstPoint;
            switch (infoType.ToLowerInvariant())
            {
                case "address":
                    var address = $"${XLHelper.GetColumnLetterFromNumber(point.Column)}${point.Row}";
                    return sheet is null || (ctx.HasWorksheet && sheet == ctx.Worksheet) ? address : $"{sheet.Name.EscapeSheetName()}!{address}";
                case "col":
                    return point.Column;
                case "color":
                    return ParseFormat(GetFormat().NumberFormat.Format).HasNegativeColor ? 1 : 0;
                case "contents":
                    return GetValue().ToAnyValue();
                case "coord":
                    return $"$A:${XLHelper.GetColumnLetterFromNumber(point.Column)}${point.Row}";
                case "filename":
                    return GetFileName(sheet ?? ctx.Worksheet);
                case "format":
                    return ParseFormat(GetLocalFormat(GetFormat().NumberFormat, ctx.Culture)).GetCode();
                case "parentheses":
                    return ParseFormat(GetFormat().NumberFormat.Format).HasParentheses ? 1 : 0;
                case "prefix":
                    return GetValue().IsText ? GetPrefix(GetFormat().Alignment.Horizontal) : string.Empty;
                case "protect":
                    return GetFormat().Protection.Locked ? 1 : 0;
                case "row":
                    return point.Row;
                case "sheet":
                    return 1;
                case "type":
                    var value = GetValue();
                    return value.IsBlank ? "b" : value.IsText ? "l" : "v";
                case "width":
                    return GetWidth(ctx, sheet ?? ctx.Worksheet, point.Column);
                default:
                    return XLError.IncompatibleValue;
            }

            ScalarValue GetValue() => ctx.GetCellValue(sheet, point.Row, point.Column);

            XLCellFormatValue GetFormat() => (sheet ?? ctx.Worksheet).GetStyleValue(point);

            CellFormatCode ParseFormat(string format) => CellFormatCode.Parse(format, ctx.Culture.NumberFormat.CurrencySymbol);
        }

        /// <summary>
        /// Get the number format with the short date of the culture. Excel uses the short date of Windows for the number formats 14 and 22.
        /// The number format 22 has the time after the date.
        /// </summary>
        /// <remarks>
        /// The recorded result of Excel for the number format 14 is <c>G</c> for <c>en-ZA</c>. It is <c>D1</c> for <c>en-CH</c>, <c>de-CH</c>,
        /// <c>de-DE</c>, <c>fr-FR</c> and <c>tr-TR</c>. A format <c>m/d/yyyy</c> of the user stays <c>D4</c>.
        /// </remarks>
        private static string GetLocalFormat(XLNumberFormat format, CultureInfo culture)
        {
            var time = XLPredefinedFormat.NumberFormatIds.GetValueOrDefault(format) switch
            {
                (int)XLPredefinedFormat.DateTime.DayMonthYear4WithSlashes => string.Empty,
                (int)XLPredefinedFormat.DateTime.MonthDayYear4WithDashesHour24Minutes => " h:mm",
                _ => null,
            };
            if (time is null)
                return format.Format;

            // A pattern of .NET can have a text in apostrophes, e.g. in Bulgarian.
            CalculationRecorder.Current?.Locale();
            return culture.DateTimeFormat.ShortDatePattern.Replace('\'', '"') + time;
        }

        /// <summary>
        /// Get the path, the name of the file in brackets and the name of the sheet. It is empty if the workbook has no file.
        /// </summary>
        private static string GetFileName(XLWorksheet sheet)
        {
            if (sheet.Workbook.FilePath is not { } file)
                return string.Empty;

            var path = Path.GetFullPath(file);
            var name = Path.GetFileName(path);
            return $"{path[..^name.Length]}[{name}]{sheet.Name}";
        }

        private static string GetPrefix(XLAlignmentHorizontalValues alignment)
        {
            return alignment switch
            {
                XLAlignmentHorizontalValues.General or XLAlignmentHorizontalValues.Left => "'",
                XLAlignmentHorizontalValues.Right => "\"",
                XLAlignmentHorizontalValues.Center => "^",
                XLAlignmentHorizontalValues.Fill => "\\",
                _ => string.Empty,
            };
        }

        /// <summary>
        /// Get an array with the width of a column in characters, and a logical value if it is the default width.
        /// </summary>
        private static ConstArray GetWidth(CalcContext ctx, XLWorksheet sheet, int columnNumber)
        {
            var width = sheet.ColumnWidth;
            var isDefault = true;
            if (sheet.Internals.ColumnsCollection.TryGetValue(columnNumber, out var column))
            {
                // A hidden column has no width.
                width = column.IsHidden ? 0 : column.Width;
                isDefault = width == sheet.ColumnWidth;
            }

            var result = ctx.AllocateArray<ScalarValue>(1, 2);
            result[0, 0] = Math.Round(width, MidpointRounding.AwayFromZero);
            result[0, 1] = isDefault;
            return new ConstArray(result);
        }

        private static AnyValue ErrorType(CalcContext ctx, Span<AnyValue> args)
        {
            if (args[0].IsLambda)
                return XLError.NoValueAvailable;

            if (!ToScalarValue(args[0], ctx).TryPickT0(out var value, out var conversionError))
                return conversionError;

            if (!value.TryPickError(out var error))
                return XLError.NoValueAvailable;

            return (int)error + 1;
        }

        private static ScalarValue Info(CalcContext ctx, string infoType)
        {
            switch (infoType.ToLowerInvariant())
            {
                case "numfile":
                    // The calculation knows no other open workbook.
                    return ctx.Workbook.WorksheetsInternal.Count + ctx.Workbook.UnsupportedSheets.Count;
                case "recalc":
                    return ctx.Workbook.CalculateMode == XLCalculateMode.Manual ? "Manual" : "Automatic";
                case "mode":
                    // [MS-OI29500] 2.1.975
                    return 1;
                case "osreturncode":
                    return 0;
                case "memavail" or "memused" or "totmem":
                    // Excel does not support these values any more.
                    return XLError.NoValueAvailable;
                case "release":
                    // Each version of Excel since 2016 has this number.
                    return "16.0";
                case "directory" or "origin" or "osversion" or "setlang" or "system":
                    // These values describe the application, its window or its computer.
                    return XLError.NoValueAvailable;
                default:
                    return XLError.IncompatibleValue;
            }
        }

        private static bool IsBlank(ScalarValue value)
        {
            return value.IsBlank;
        }

        private static bool IsErr(ScalarValue value)
        {
            return value.TryPickError(out var error) && error != XLError.NoValueAvailable;
        }

        private static bool IsError(ScalarValue value)
        {
            return value.TryPickError(out _);
        }

        private static AnyValue IsEven(CalcContext ctx, AnyValue value)
        {
            return GetParity(ctx, value, static (scalar, ctx) =>
            {
                if (scalar.IsLogical)
                    return XLError.IncompatibleValue;

                if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                    return error;

                return !IsOddNumber(number);
            });
        }

        private static AnyValue IsFormula(CalcContext ctx, Span<AnyValue> args)
        {
            if (args[0].TryPickReference(out var reference, out _) && reference.IsThreeDimensional)
                return XLError.IncompatibleValue;

            // The parameter is a single value, but the function needs the reference and not the value of the cell.
            var value = ctx.IsArrayCalculation ? args[0] : args[0].ImplicitIntersection(ctx);
            return MapFormulas(ctx, value, false, static (_, _, _) => true);
        }

        internal static AnyValue FormulaText(CalcContext ctx, Span<AnyValue> args)
        {
            // A normal formula gets the text for the first cell of a reference.
            if (!ctx.IsArrayCalculation && args[0].TryPickArea(out var area, out _))
            {
                var first = Area.FromRangeAddress(area).FirstPoint;
                return MapFormulas(ctx, new Reference(XLRangeAddress.FromSheetRange(area.Worksheet, new Area(first))), XLError.NoValueAvailable, GetText);
            }

            return MapFormulas(ctx, args[0], XLError.NoValueAvailable, GetText);

            ScalarValue GetText(XLWorksheet sheet, Point point, XLCellFormula formula)
            {
                // A protected sheet does not show the formula of a cell with the protection "Hidden".
                if (sheet.Protection.IsProtected && sheet.GetStyleValue(point).Protection.Hidden)
                    return XLError.NoValueAvailable;

                // Excel has no longer formulas.
                const int maxLength = 8192;
                CalculationRecorder.Current?.Locale();
                var text = LocalFormulaText.FromFileText(formula.GetDisplayText(sheet, point), ctx.Culture);
                return text.Length <= maxLength ? text : XLError.NoValueAvailable;
            }
        }

        /// <summary>
        /// Get a value for each cell of a reference from its formula.
        /// </summary>
        /// <param name="ctx">The context of the formula.</param>
        /// <param name="value">The reference. Another value is an error.</param>
        /// <param name="noFormula">The value for a cell without a formula.</param>
        /// <param name="getValue">Get the value for a cell with a formula.</param>
        private static AnyValue MapFormulas(CalcContext ctx, AnyValue value, ScalarValue noFormula, Func<XLWorksheet, Point, XLCellFormula, ScalarValue> getValue)
        {
            if (!value.TryPickArea(out var area, out var error))
                return value.IsReference ? XLError.IncompatibleValue : error;

            // The file has only the values of a different workbook.
            var sheet = area.Worksheet ?? ctx.Worksheet;
            if (sheet.Workbook.IsExternalBook)
                noFormula = XLError.NoValueAvailable;

            var formulas = sheet.Internals.CellsCollection.FormulaSlice;
            var first = Area.FromRangeAddress(area).FirstPoint;
            if (area.RowSpan == 1 && area.ColumnSpan == 1)
                return GetValue(first).ToAnyValue();

            // The cells after the last formula all have the same value.
            var (maxRow, maxColumn) = formulas.GetLastDataTableCell();
            (maxRow, maxColumn) = (Math.Max(maxRow, formulas.MaxRow), Math.Max(maxColumn, formulas.MaxColumn));

            var rows = Math.Clamp(maxRow - first.Row + 1, 1, area.RowSpan);
            var columns = Math.Clamp(maxColumn - first.Column + 1, 1, area.ColumnSpan);
            var result = ctx.AllocateArray<ScalarValue>(rows, columns);
            for (var row = 0; row < rows; ++row)
            {
                for (var column = 0; column < columns; ++column)
                {
                    ctx.ThrowIfCancelled();
                    result[row, column] = GetValue(new Point(first.Row + row, first.Column + column));
                }
            }

            return new ResizedArray(new ConstArray(result), area.RowSpan, area.ColumnSpan, noFormula);

            // Only the first cell of a data table has the formula, but Excel shows it in each cell.
            ScalarValue GetValue(Point point) => (formulas.Get(point) ?? formulas.GetDataTable(point)) is { } formula ? getValue(sheet, point, formula) : noFormula;
        }

        private static bool IsLogical(ScalarValue value)
        {
            return value.IsLogical;
        }

        private static bool IsNa(ScalarValue value)
        {
            return value.TryPickError(out var error) && error == XLError.NoValueAvailable;
        }

        private static bool IsNonText(ScalarValue value)
        {
            return !value.IsText;
        }

        private static bool IsNumber(ScalarValue value)
        {
            return value.IsNumber;
        }

        private static AnyValue IsOdd(CalcContext ctx, AnyValue value)
        {
            return GetParity(ctx, value, static (scalar, ctx) =>
            {
                if (scalar.IsLogical)
                    return XLError.IncompatibleValue;

                if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                    return error;

                return IsOddNumber(number);
            });
        }

        private static bool IsOddNumber(double number)
        {
            // Excel uses the next whole number for a number that is less than 1E-10 below it.
            const double tolerance = 1E-10;
            return Math.Truncate(Math.Abs(number) + tolerance) % 2 != 0;
        }

        private static AnyValue IsRef(CalcContext ctx, AnyValue value)
        {
            // Excel does not accept a range of sheets as a reference here.
            return value.TryPickReference(out var reference, out _) && !reference.IsThreeDimensional;
        }

        private static bool IsText(ScalarValue value)
        {
            return value.IsText;
        }

        private static AnyValue N(CalcContext ctx, AnyValue value)
        {
            if (value.TryPickScalar(out var scalar, out var collection))
                return ToNumber(scalar).ToAnyValue();

            if (collection.TryPickT0(out var array, out var reference))
                return GroupItemResults.Create(ctx, array, array.Apply(static v => ToNumber(v), ctx), ctx.HasGroupItemResultsOfValues);

            var area = reference.Areas.First();
            var referenceValue = ctx.GetCellValue(area.Worksheet, area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber);
            return ToNumber(referenceValue).ToAnyValue();

            static ScalarValue ToNumber(ScalarValue scalar)
            {
                if (scalar.TryPickNumber(out var number))
                    return number;
                if (scalar.TryPickLogical(out var logical))
                    return logical ? 1 : 0;
                if (scalar.TryPickError(out var error))
                    return error;

                return 0; // Blank, text
            }
        }

        private static AnyValue NA(CalcContext ctx, Span<AnyValue> value)
        {
            return XLError.NoValueAvailable;
        }

        private static AnyValue Sheet(CalcContext ctx, Span<AnyValue> args)
        {
            if (args.Length == 0 || args[0].IsBlank)
                return ctx.Worksheet.Position;

            if (args[0].TryPickScalar(out var scalar, out var collection))
                return GetPosition(scalar).ToAnyValue();

            return collection.TryPickT0(out var array, out var reference)
                ? array.Apply(GetPosition, ctx)
                : (reference.Areas[0].Worksheet ?? ctx.Worksheet).Position;

            ScalarValue GetPosition(ScalarValue sheetName)
            {
                if (!sheetName.ToText(ctx.Culture).TryPickT0(out var name, out var error))
                    return error;

                if (ctx.Workbook.WorksheetsInternal.TryGetWorksheet(name, out var sheet))
                    return sheet.Position;

                // A sheet of a different type also has a position, e.g. a chart sheet.
                var otherSheet = ctx.Workbook.UnsupportedSheets.Find(x => XLHelper.SheetComparer.Equals(x.Name, name));
                return otherSheet is not null ? otherSheet.Position : XLError.NoValueAvailable;
            }
        }

        private static AnyValue Sheets(CalcContext ctx, Span<AnyValue> args)
        {
            if (args.Length == 0 || args[0].IsBlank)
                return ctx.Workbook.WorksheetsInternal.Count + ctx.Workbook.UnsupportedSheets.Count;

            if (args[0].TryPickError(out var error))
                return error;

            if (!args[0].TryPickReference(out var reference, out _))
                return XLError.NoValueAvailable;

            // A range of sheets also has the chart sheets between its first and its last sheet.
            if (reference.IsThreeDimensional)
                return reference.Areas.Max(x => x.Worksheet!.Position) - reference.Areas.Min(x => x.Worksheet!.Position) + 1;

            return reference.Areas.Select(x => x.Worksheet ?? ctx.Worksheet).Distinct().Count();
        }

        private static AnyValue Type(CalcContext ctx, AnyValue value)
        {
            // The first value can also be an array. TYPE gives the type of this array.
            if (ctx.UsesFirstValueOfGroup && value.TryPickArray(out var group) && group is GroupResultArray)
                value = group.GetItem(0, 0);

            if (!value.TryPickScalar(out var scalar, out var collection))
            {
                if (collection.TryPickT0(out var array, out var reference))
                    return array is LambdaArray ? 128 : 64;
                if (reference.Areas.Count > 1)
                    return 16;
                if (!reference.TryGetSingleCellValue(out scalar, ctx))
                    return 64;
            }

            if (scalar.IsBlank || scalar.IsNumber)
                return 1;
            if (scalar.IsText)
                return 2;
            if (scalar.IsLogical)
                return 4;
            if (scalar.IsError)
                return 16;

            // There is a "composite type", but no idea what exactly it is. Shouldn't happen.
            throw new InvalidOperationException("Unknown type.");
        }

        private static AnyValue GetParity(CalcContext ctx, AnyValue value, Func<ScalarValue, CalcContext, ScalarValue> f)
        {
            // IsOdd/IsEven has very strange semantic that is different for pretty much every other function
            // Array behaves differently for multi-cell references, in-place blank vs cell blank give different value...
            if (value.TryPickScalar(out var scalar, out var coll))
            {
                if (scalar.IsBlank)
                    return XLError.NoValueAvailable;

                return f(scalar, ctx).ToAnyValue();
            }

            if (coll.TryPickT0(out var array, out var reference))
                return GroupItemResults.Create(ctx, array, array.Apply(x => f(x, ctx), ctx), ctx.HasGroupItemResultsOfToolPak);

            if (!reference.TryGetSingleCellValue(out var cellValue, ctx))
                return XLError.IncompatibleValue;

            return f(cellValue, ctx).ToAnyValue();
        }
    }
}
