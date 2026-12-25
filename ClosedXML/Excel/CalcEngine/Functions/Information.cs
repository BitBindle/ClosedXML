using System;
using System.Linq;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    internal static class Information
    {
        public static void Register(FunctionRegistry ce)
        {
            //ce.RegisterFunction("CELL", 1, 1, Adapt(Cell), FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("ERROR.TYPE", 1, 1, ErrorType, FunctionFlags.Scalar);
            //ce.RegisterFunction("INFO", 1, 1, Adapt(Info), FunctionFlags.Scalar);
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
            ce.RegisterFunction("SHEETS", 0, 1, Sheets, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All);
            ce.RegisterFunction("TYPE", 1, 1, Adapt(Type), FunctionFlags.Range, AllowRange.All);
        }

        /// <summary>
        /// Create a function that has the same result for each lambda. A lambda is not an error, a text or a number.
        /// </summary>
        private static CalcEngineFunction AdaptPredicate(Func<ScalarValue, bool> predicate, bool lambdaResult = false)
        {
            var function = Adapt((CalcContext _, ScalarValue value) => (AnyValue)predicate(value));
            return (ctx, args) => args[0].IsLambda ? lambdaResult : function(ctx, args);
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

                if (!scalar.ToNumber(ctx.Culture, ctx.TimeProvider).TryPickT0(out var number, out var error))
                    return error;

                return Math.Truncate(number) % 2 == 0;
            });
        }

        private static AnyValue IsFormula(CalcContext ctx, Span<AnyValue> args)
        {
            // The parameter is a single value, but the function needs the reference and not the value of the cell.
            var value = ctx.IsArrayCalculation ? args[0] : args[0].ImplicitIntersection(ctx);
            if (!value.TryPickArea(out var area, out var error))
                return value.IsReference ? XLError.IncompatibleValue : error;

            var formulas = (area.Worksheet ?? ctx.Worksheet).Internals.CellsCollection.FormulaSlice;
            var first = Area.FromRangeAddress(area).FirstPoint;
            if (area.RowSpan == 1 && area.ColumnSpan == 1)
                return formulas.Get(first) is not null;

            var result = ctx.AllocateArray<ScalarValue>(area.RowSpan, area.ColumnSpan);
            for (var row = 0; row < area.RowSpan; ++row)
            {
                ctx.ThrowIfCancelled();
                for (var column = 0; column < area.ColumnSpan; ++column)
                    result[row, column] = formulas.Get(new Point(first.Row + row, first.Column + column)) is not null;
            }

            return new ConstArray(result);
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

                if (!scalar.ToNumber(ctx.Culture, ctx.TimeProvider).TryPickT0(out var number, out var error))
                    return error;

                return Math.Truncate(number) % 2 != 0;
            });
        }

        private static AnyValue IsRef(CalcContext ctx, AnyValue value)
        {
            return value.IsReference;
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
                return array.Apply(static v => ToNumber(v), ctx);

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

            return args[0].TryPickReference(out var reference, out _)
                ? reference.Areas.Select(x => x.Worksheet ?? ctx.Worksheet).Distinct().Count()
                : XLError.CellReference;
        }

        private static AnyValue Type(CalcContext ctx, AnyValue value)
        {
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
                return array.Apply(x => f(x, ctx), ctx);

            if (!reference.TryGetSingleCellValue(out var cellValue, ctx))
                return XLError.IncompatibleValue;

            return f(cellValue, ctx).ToAnyValue();
        }
    }
}
