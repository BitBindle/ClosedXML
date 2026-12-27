using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    /// <summary>
    /// The database functions. Each function has the same arguments:
    /// <list type="bullet">
    ///   <item>The database. The first row has the labels of the columns, each other row is a record.</item>
    ///   <item>The field, either as a label or as a number of a column. The first column is 1.</item>
    ///   <item>
    ///     The criteria. The first row has labels of the database. A record matches a row of the criteria when it
    ///     satisfies each criterion of the row. A record is selected when it matches at least one row.
    ///   </item>
    /// </list>
    /// </summary>
    internal static class Database
    {
        public static void Register(FunctionRegistry ce)
        {
            RegisterDatabaseFunction("DAVERAGE", Adapt(Statistical.AverageWithoutCorrection)); // Returns the average of selected database entries
            RegisterDatabaseFunction("DCOUNT", (ctx, args) => Count(ctx, args, static value => value.IsNumber)); // Counts the cells that contain numbers in a database
            RegisterDatabaseFunction("DCOUNTA", (ctx, args) => Count(ctx, args, static value => !value.IsBlank)); // Counts nonblank cells in a database
            RegisterDatabaseFunction("DGET", DGet); // Extracts from a database a single record that matches the specified criteria
            RegisterDatabaseFunction("DMAX", Adapt(Statistical.Max)); // Returns the maximum value from selected database entries
            RegisterDatabaseFunction("DMIN", Adapt(Statistical.Min)); // Returns the minimum value from selected database entries
            RegisterDatabaseFunction("DPRODUCT", Adapt(MathTrig.Product)); // Multiplies the values in a particular field of records that match the criteria in a database
            RegisterDatabaseFunction("DSTDEV", AdaptSample(Statistical.StDev)); // Estimates the standard deviation based on a sample of selected database entries
            RegisterDatabaseFunction("DSTDEVP", Adapt(Statistical.StDevP)); // Calculates the standard deviation based on the entire population of selected database entries
            RegisterDatabaseFunction("DSUM", Adapt(MathTrig.SumWithoutCorrection)); // Adds the numbers in the field column of records in the database that match the criteria
            RegisterDatabaseFunction("DVAR", AdaptSample(Statistical.Var)); // Estimates variance based on a sample from selected database entries
            RegisterDatabaseFunction("DVARP", Adapt(Statistical.VarP)); // Calculates variance based on the entire population of selected database entries

            void RegisterDatabaseFunction(string name, CalcEngineFunction function)
            {
                ce.RegisterCellFunction(name, 3, 3, function, FunctionFlags.Range | FunctionFlags.KeepsSingleValue, 1, AllowRange.Except, 1);
                ce.RefuseExternalReferences(name);
            }
        }

        private delegate AnyValue Aggregate(CalcContext ctx, Span<AnyValue> args, ITally tally);

        /// <summary>
        /// Create a database function from a function that aggregates numbers.
        /// </summary>
        private static CalcEngineFunction Adapt(Aggregate aggregate)
        {
            return (ctx, args) =>
            {
                if (args[1].IsBlank)
                    return XLError.IncompatibleValue;

                if (!GetFieldValues(ctx, args).TryPickT0(out var values, out var error))
                    return error;

                return aggregate(ctx, args, new TallyValues(values));
            };
        }

        /// <summary>
        /// Create a database function for a sample. One number is not a sample, so the result is <c>#DIV/0!</c>, also if the
        /// square of the number is too large. <c>VAR</c> and <c>STDEV</c> return <c>#NUM!</c> for such a number. An error in a
        /// record stays the result.
        /// </summary>
        private static CalcEngineFunction AdaptSample(Aggregate aggregate)
        {
            return Adapt((ctx, args, tally) =>
            {
                var result = aggregate(ctx, args, tally);
                return result.TryPickError(out var error) && error == XLError.NumberInvalid && tally is TallyValues { HasOneNumber: true }
                    ? XLError.DivisionByZero
                    : result;
            });
        }

        private static AnyValue Count(CalcContext ctx, Span<AnyValue> args, Func<ScalarValue, bool> isCounted)
        {
            if (!GetFieldValues(ctx, args).TryPickT0(out var values, out var error))
                return error;

            // Without a field, the function counts the selected records.
            if (args[1].IsBlank)
                return values.Count;

            var count = 0;
            foreach (var value in values)
            {
                if (isCounted(value))
                    count++;
            }

            return count;
        }

        private static AnyValue DGet(CalcContext ctx, Span<AnyValue> args)
        {
            if (args[1].IsBlank)
                return XLError.IncompatibleValue;

            if (!GetFieldValues(ctx, args).TryPickT0(out var values, out var error))
                return error;

            return values.Count switch
            {
                0 => XLError.IncompatibleValue,
                1 => values[0].ToAnyValue(),
                _ => XLError.NumberInvalid,
            };
        }

        /// <summary>
        /// Get the field value of each selected record. If there is no field, the values are blank.
        /// </summary>
        private static OneOf<List<ScalarValue>, XLError> GetFieldValues(CalcContext ctx, Span<AnyValue> args)
        {
            // An error value is the result. An error in a cell is one value, and one value is not a table with labels.
            if (args[0].TryPickError(out var error) || args[2].TryPickError(out error))
                return error;

            if (args[0].TryPickSingleOrMultiValue(out _, out var database, ctx) || args[2].TryPickSingleOrMultiValue(out _, out var criteria, ctx))
                return XLError.IncompatibleValue;

            if (!GetFieldColumn(ctx, args[1], database).TryPickT0(out var fieldColumn, out var fieldError))
                return fieldError;

            if (!GetCriteriaRows(ctx, args[2], criteria, database).TryPickT0(out var criteriaRows, out var rowsError))
                return rowsError;

            var values = new List<ScalarValue>();
            for (var row = 1; row < database.Height; ++row)
            {
                ctx.ThrowIfCancelled();
                if (IsSelected(database, row, criteriaRows))
                    values.Add(fieldColumn is null ? ScalarValue.Blank : database[row, fieldColumn.Value]);
            }

            return values;
        }

        private static OneOf<int?, XLError> GetFieldColumn(CalcContext ctx, AnyValue field, Array database)
        {
            if (field.IsBlank)
                return default(int?);

            if (!field.TryPickSingleOrMultiValue(out var fieldValue, out _, ctx))
                return XLError.IncompatibleValue;

            // An error in a cell is not a label. An error value is the result.
            if (fieldValue.TryPickError(out var error))
                return field.IsReference ? XLError.IncompatibleValue : error;

            if (fieldValue.IsText)
                return FindColumn(ctx, database, fieldValue) is { } labelColumn ? labelColumn : XLError.IncompatibleValue;

            if (!fieldValue.ToNumber(ctx).TryPickT0(out var number, out var numberError))
                return numberError;

            // Compare as double, because the number can be too large for an integer.
            number = XLMath.ToWholeNumber(number);
            if (number < 1 || number > database.Width)
                return XLError.IncompatibleValue;

            return (int)number - 1;
        }

        /// <summary>
        /// Get the criteria of each row of the criteria range. A blank cell has no criterion. The list does not have a row that
        /// can't match a record.
        /// </summary>
        private static OneOf<List<List<(int Column, Criteria Criteria)>>, XLError> GetCriteriaRows(CalcContext ctx, AnyValue criteriaArgument, Array criteria, Array database)
        {
            // There must be a row below the labels.
            if (criteria.Height < 2)
                return XLError.IncompatibleValue;

            var databaseColumns = new int?[criteria.Width];
            for (var column = 0; column < criteria.Width; ++column)
            {
                // An empty text is not the label of a column, also if a column has an empty label.
                var label = criteria[0, column];
                if (!label.IsText || label.GetText().Length > 0)
                    databaseColumns[column] = FindColumn(ctx, database, label);
            }

            var rows = new List<List<(int Column, Criteria Criteria)>>(criteria.Height - 1);
            for (var row = 1; row < criteria.Height; ++row)
            {
                ctx.ThrowIfCancelled();
                var rowCriteria = new List<(int Column, Criteria Criteria)>();
                var canMatch = true;
                for (var column = 0; column < criteria.Width; ++column)
                {
                    var criterion = criteria[row, column];
                    if (criterion.IsBlank)
                        continue;

                    if (databaseColumns[column] is not { } databaseColumn)
                    {
                        // The criterion is a condition, not a value of a column.
                        if (IsConstantCell(ctx, criteriaArgument, row, column))
                        {
                            canMatch &= IsTrueCondition(criterion);
                            continue;
                        }

                        // A criterion without a label of the database is a formula that Excel calculates for each
                        // record. The engine can't do that, so an error is better than a wrong selection.
                        CalculationRecorder.Current?.EngineDifference();
                        return XLError.IncompatibleValue;
                    }

                    rowCriteria.Add((databaseColumn, Criteria.CreateForDatabase(criterion, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem)));
                }

                if (canMatch)
                    rows.Add(rowCriteria);
            }

            return rows;
        }

        /// <summary>
        /// Is the constant a true condition? The text <c>TRUE</c> also is, but no other text.
        /// </summary>
        private static bool IsTrueCondition(ScalarValue constant)
        {
            if (constant.IsText)
            {
                // Excel reads a logical value only in the language of the application.
                CalculationRecorder.Current?.Locale();
                return string.Equals(constant.GetText(), "TRUE", StringComparison.OrdinalIgnoreCase);
            }

            return constant.IsLogical ? constant.GetLogical() : constant.IsNumber && constant.GetNumber() != 0;
        }

        /// <summary>
        /// Is the item of the argument a cell without a formula?
        /// </summary>
        private static bool IsConstantCell(CalcContext ctx, AnyValue argument, int row, int column)
        {
            if (!argument.TryPickArea(out var area, out _))
                return false;

            var sheet = area.Worksheet ?? ctx.Worksheet;
            var first = area.FirstAddress;
            var point = new Point(first.RowNumber + row, first.ColumnNumber + column);

            // The values of a dynamic array formula and of a data table are in cells without a formula.
            var formulas = sheet.Internals.CellsCollection.FormulaSlice;
            return formulas.Get(point) is null && formulas.GetOwner(point) is null && ctx.WhatIf?.GetSpillOwner(sheet, point) is null;
        }

        private static bool IsSelected(Array database, int row, List<List<(int Column, Criteria Criteria)>> criteriaRows)
        {
            foreach (var criteriaRow in criteriaRows)
            {
                var matches = true;
                foreach (var (column, criteria) in criteriaRow)
                {
                    if (!criteria.Match(database[row, column]))
                    {
                        matches = false;
                        break;
                    }
                }

                if (matches)
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Find the first column of the database with the label. The case of the label doesn't matter.
        /// </summary>
        private static int? FindColumn(CalcContext ctx, Array database, ScalarValue label)
        {
            if (label.IsBlank || !label.ToText(ctx.Culture).TryPickT0(out var labelText, out _))
                return null;

            for (var column = 0; column < database.Width; ++column)
            {
                if (!database[0, column].ToText(ctx.Culture).TryPickT0(out var text, out _))
                    continue;

                CalculationRecorder.Current?.LocaleOfEquality(text, labelText);
                if (XLTextComparer.Equals(text, labelText, ctx.Culture))
                    return column;
            }

            return null;
        }

        /// <summary>
        /// Tally the numbers of a list. The first error of the list is the result, other values are skipped.
        /// </summary>
        private sealed class TallyValues : ITally
        {
            private readonly List<ScalarValue> _values;

            internal TallyValues(List<ScalarValue> values)
            {
                _values = values;
            }

            internal bool HasOneNumber => _values.Count(static value => value.IsNumber) == 1 && !_values.Exists(static value => value.IsError);

            public OneOf<T, XLError> Tally<T>(CalcContext ctx, Span<AnyValue> args, T initialState)
                where T : ITallyState<T>
            {
                var state = initialState;
                foreach (var value in _values)
                {
                    ctx.ThrowIfCancelled();
                    if (value.TryPickNumber(out var number))
                        state = state.Tally(number);
                    else if (value.TryPickError(out var error))
                        return error;
                }

                return state;
            }
        }
    }
}
