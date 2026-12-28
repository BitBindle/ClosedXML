using System;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq;
using ClosedXML.Extensions;
using CollectionValue = ClosedXML.Excel.CalcEngine.OneOf<ClosedXML.Excel.CalcEngine.Array, ClosedXML.Excel.CalcEngine.Reference>;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// A discriminated union representing any value that can be passed around in the formula evaluation.
    /// </summary>
    internal readonly struct AnyValue
    {
        private const int BlankValue = 0;
        private const int LogicalValue = 1;
        private const int NumberValue = 2;
        private const int TextValue = 3;
        private const int ErrorValue = 4;
        private const int ArrayValue = 5;
        private const int ReferenceValue = 6;

        private readonly byte _index;
        private readonly bool _logical;
        private readonly double _number;
        private readonly string? _text;
        private readonly XLError _error;
        private readonly Array? _array;
        private readonly Reference? _reference;

        private AnyValue(byte index, bool logical, double number, string? text, XLError error, Array? array, Reference? reference)
        {
            _index = index;
            _logical = logical;
            _number = number;
            _text = text;
            _error = error;
            _array = array;
            _reference = reference;
        }

        // The index selects the field that the constructor sets. These properties only guard that rule.
        private string TextOrThrow => _text ?? throw new InvalidOperationException("The value is not a text.");

        private Array ArrayOrThrow => _array ?? throw new InvalidOperationException("The value is not an array.");

        private Reference ReferenceOrThrow => _reference ?? throw new InvalidOperationException("The value is not a reference.");

        /// <summary>
        /// A value of a blank cell or missing argument. Conversion methods mostly treat blank like 0 or an empty string.
        /// </summary>
        public static readonly AnyValue Blank = new(BlankValue, default, default, default, default, default, default);

        public static AnyValue From(bool logical) => new(LogicalValue, logical, default, default, default, default, default);

        public static AnyValue From(double number) => new(NumberValue, default, number, default, default, default, default);

        public static AnyValue From(string text)
        {
            if (text is null)
                throw new ArgumentNullException();

            return new AnyValue(TextValue, default, default, text, default, default, default);
        }

        public static AnyValue From(XLError error) => new(ErrorValue, default, default, default, error, default, default);

        public static AnyValue From(Array array)
        {
            if (array is null)
                throw new ArgumentNullException();

            return new(ArrayValue, default, default, default, default, array, default);
        }

        public static AnyValue From(Reference reference)
        {
            if (reference is null)
                throw new ArgumentNullException();

            return new(ReferenceValue, default, default, default, default, default, reference);
        }

        public static implicit operator AnyValue(bool logical) => From(logical);

        public static implicit operator AnyValue(double number) => From(number);

        public static implicit operator AnyValue(string text) => From(text);

        public static implicit operator AnyValue(XLError error) => From(error);

        public static implicit operator AnyValue(Array array) => From(array);

        public static implicit operator AnyValue(Reference reference) => From(reference);

        public bool IsBlank => _index == BlankValue;

        public bool IsLogical => _index == LogicalValue;

        public bool IsNumber => _index == NumberValue;

        public bool IsText => _index == TextValue;

        public bool IsError => _index == ErrorValue;

        public bool IsArray => _index == ArrayValue;

        public bool IsReference => _index == ReferenceValue;

        /// <summary>
        /// Is the value a reference to more than one area of a sheet, e.g. <c>(A1,B1)</c>?
        /// </summary>
        public bool IsUnion => _index == ReferenceValue && ReferenceOrThrow.IsUnion;

        /// <summary>
        /// Is the value a scalar (blank, logical, number, text or error).
        /// </summary>
        public bool IsScalarType => IsBlank || IsLogical || IsNumber || IsText || IsError;

        public bool TryPickScalar(out ScalarValue scalar, out CollectionValue collection)
        {
            scalar = _index switch
            {
                BlankValue => ScalarValue.Blank,
                LogicalValue => _logical,
                NumberValue => _number,
                TextValue => TextOrThrow,
                ErrorValue => _error,
                _ => default
            };
            collection = _index switch
            {
                ArrayValue => ArrayOrThrow,
                ReferenceValue => ReferenceOrThrow,
                _ => default
            };
            return _index <= ErrorValue;
        }

        public bool TryPickError(out XLError error)
        {
            if (_index == ErrorValue)
            {
                error = _error;
                return true;
            }

            error = default;
            return false;
        }

        public bool TryPickArray([NotNullWhen(true)] out Array? array)
        {
            if (_index == ArrayValue)
            {
                array = ArrayOrThrow;
                return true;
            }

            array = default;
            return false;
        }

        /// <summary>
        /// Is the value a lambda that the formula did not call?
        /// </summary>
        public bool IsLambda => TryPickArray(out var array) && array is LambdaArray;

        public bool TryPickReference([NotNullWhen(true)] out Reference? reference, out XLError error)
        {
            if (_index == ReferenceValue)
            {
                reference = ReferenceOrThrow;
                error = default;
                return true;
            }

            reference = default;
            error = _index == ErrorValue ? _error : XLError.IncompatibleValue;
            return false;
        }

        /// <summary>
        /// Try to get a reference that is a one area from the value.
        /// </summary>
        /// <param name="area">The found area.</param>
        /// <param name="error">Original error, if the value is error, <c>#VALUE!</c> if type is not a reference or #REF! if more than one area in the reference. A range of sheets is <c>#VALUE!</c>.</param>
        /// <returns>True if area could be determined, false otherwise.</returns>
        public bool TryPickArea(out XLRangeAddress area, out XLError error)
        {
            if (_index != ReferenceValue)
            {
                area = default;
                error = _index == ErrorValue ? _error : XLError.IncompatibleValue;
                return false;
            }

            if (ReferenceOrThrow.Areas.Count > 1)
            {
                area = default;
                error = ReferenceOrThrow.IsThreeDimensional ? XLError.IncompatibleValue : XLError.CellReference;
                return false;
            }

            area = ReferenceOrThrow.Areas[0];
            error = default;
            return true;
        }

        /// <summary>
        /// Get the area of an argument for a function with a criterion, e.g. <c>SUMIF</c>. The error for more than one area is
        /// <c>#VALUE!</c>.
        /// </summary>
        public bool TryPickSearchedArea(out XLRangeAddress area, out XLError error)
        {
            if (TryPickArea(out area, out error))
                return true;

            if (IsReference)
                error = XLError.IncompatibleValue;

            return false;
        }

        /// <summary>
        /// Return array from a single area reference or array. If value is scalar, return false.
        /// </summary>
        public bool TryPickCollectionArray([NotNullWhen(true)] out Array? array, CalcContext ctx)
        {
            if (TryPickArea(out var areaAddress, out _))
            {
                array = new ReferenceArray(areaAddress, ctx);
                return true;
            }

            if (TryPickArray(out array))
                return true;

            array = null;
            return false;
        }

        /// <summary>
        /// <para>
        /// Try to get a value more in line with an array formula semantic. The output is always
        /// either single value or an array.
        /// </para>
        /// <para>
        /// Single cell references are turned into a scalar, multi-area references are turned
        /// into <see cref="Reference.AreasError"/> and single-area references are turned
        /// into arrays.
        /// </para>
        /// </summary>
        /// <remarks>
        /// Note the difference in nomenclature: <em>single/multi value</em> vs <em>scalar/collection type</em>.
        /// </remarks>
        internal bool TryPickSingleOrMultiValue(out ScalarValue scalar, [NotNullWhen(false)] out Array? array, CalcContext ctx)
        {
            if (TryPickScalar(out scalar, out var collection))
            {
                array = default;
                return true;
            }

            // For some weird reason, 1x1 array doesn't count as a scalar, unlike single cell reference
            // proof {=TYPE(A1+1)} is 1 (scalar), but {=TYPE({1}+1)} is 64 (array).
            if (collection.TryPickT0(out array, out var reference))
            {
                scalar = default;
                return false;
            }

            if (reference.TryGetSingleCellValue(out scalar, ctx))
            {
                return true;
            }

            if (reference.Areas.Count > 1)
            {
                scalar = reference.AreasError;
                return true;
            }

            array = new ReferenceArray(reference.Areas[0], ctx);
            return false;
        }

        /// <summary>
        /// Get the error, if the value is an error or a cell with an error. An array and a reference to more than one cell can
        /// have items with an error, but they are not an error.
        /// </summary>
        public bool TryPickSingleError(CalcContext ctx, out XLError error)
        {
            error = default;
            var isSingle = TryPickReference(out var reference, out _)
                ? reference.TryGetSingleCellValue(out var single, ctx)
                : TryPickScalar(out single, out _);
            return isSingle && single.TryPickError(out error);
        }

        public TResult Match<TResult>(Func<TResult> transformBlank, Func<bool, TResult> transformLogical, Func<double, TResult> transformNumber, Func<string, TResult> transformText, Func<XLError, TResult> transformError, Func<Array, TResult> transformArray, Func<Reference, TResult> transformReference)
        {
            return _index switch
            {
                BlankValue => transformBlank(),
                LogicalValue => transformLogical(_logical),
                NumberValue => transformNumber(_number),
                TextValue => transformText(TextOrThrow),
                ErrorValue => transformError(_error),
                ArrayValue => transformArray(ArrayOrThrow),
                ReferenceValue => transformReference(ReferenceOrThrow),
                _ => throw new InvalidOperationException()
            };
        }

        #region Reference operators

        /// <summary>
        /// Implicit intersection for arguments of functions that don't accept range as a parameter (Excel 2016).
        /// </summary>
        /// <returns>
        /// Unchanged value for anything other than reference, <see cref="GroupResultArray"/> and <see cref="RangeItemsArray"/>. Reference is
        /// changed into a single cell/#VALUE!, and <see cref="RangeItemsArray"/> into the result for ranges with this change.
        /// </returns>
        public AnyValue ImplicitIntersection(CalcContext context)
        {
            if (TryPickArray(out var items) && items is RangeItemsArray rangeItems)
                return rangeItems.GetIntersected();

            return Match(
                () => Blank,
                logical => logical,
                number => number,
                text => text,
                logical => logical,
                array => context.IntersectsArrayOfGroup ? GroupResultArray.ToFirstValue(array) : array, // Array is unaffected by implicit intersection for operands - e.g. MMULT(COS({0,0});COS({0;0})) = 2
                reference =>
                {
                    if (reference.IsSingleCell())
                        return reference;

                    return reference
                        .ImplicitIntersection(context.FormulaAddress).Match<AnyValue>(
                            singleCellReference => singleCellReference,
                            error => error);
                });
        }

        /// <summary>
        /// The <c>@</c> operator of Excel 2019+. Reference is changed into a single cell/#VALUE!, array into its top-left value.
        /// </summary>
        public AnyValue ImplicitIntersectionOperator(CalcContext context)
        {
            if (!TryPickArray(out var array) || array is LambdaArray)
                return ImplicitIntersection(context);

            if (array is RangeItemsArray rangeItems)
                return rangeItems.GetIntersected().ImplicitIntersectionOperator(context);

            return array.HasReferences ? NestedArray.GetFirstValue(array.GetItem(0, 0)).ImplicitIntersection(context) : array[0, 0].ToAnyValue();
        }

        /// <summary>
        /// An operand of an operator in a cell formula that isn't an array formula is implicitly intersected (Excel 2016).
        /// </summary>
        private static AnyValue IntersectOperand(in AnyValue operand, CalcContext context)
        {
            var value = ReferencesArray.ToFirstInNormalFormula(operand, context);
            if (context.UsesFirstValueOfGroup || (value.TryPickArray(out var group) && group is GroupResultArray { ShowsFirstValue: true }))
                value = GroupResultArray.ToFirstValue(value);

            if (!context.IsArrayFormula && value.TryPickArray(out var array) && NestedArray.ContainsArray(array, context))
                return NestedArray.ReadFirstValues(array, context);

            return context.UseImplicitIntersection && !context.IsArrayCalculation && context.HasFormulaAddress
                ? value.ImplicitIntersection(context)
                : value;
        }

        /// <summary>
        /// Create a new reference that has one area that contains both operands or #VALUE! if not possible.
        /// </summary>
        public static AnyValue ReferenceRange(in AnyValue left, in AnyValue right, CalcContext ctx)
        {
            var leftConversionResult = ConvertToReference(left);
            if (!leftConversionResult.TryPickT0(out var leftReference, out var leftError))
                return leftError;

            var rightConversionResult = ConvertToReference(right);
            if (!rightConversionResult.TryPickT0(out var rightReference, out var rightError))
                return rightError;

            return Reference.RangeOp(leftReference, rightReference, ctx.Worksheet).Match<AnyValue>(
                reference => reference,
                error => error);
        }

        /// <summary>
        /// Create a new reference that has the cells that are in both operands. An error operand gives the
        /// same error. An operand that is not a reference gives <c>#VALUE!</c>.
        /// </summary>
        public static AnyValue ReferenceIntersection(in AnyValue left, in AnyValue right, CalcContext ctx)
        {
            var leftConversionResult = ConvertToReference(left);
            if (!leftConversionResult.TryPickT0(out var leftReference, out var leftError))
                return leftError;

            var rightConversionResult = ConvertToReference(right);
            if (!rightConversionResult.TryPickT0(out var rightReference, out var rightError))
                return rightError;

            return Reference.Intersect(leftReference, rightReference, ctx).Match<AnyValue>(
                reference => reference,
                error => error);
        }

        /// <summary>
        /// Create a new reference by combining areas of both arguments. Areas of the new reference can overlap = some overlapping
        /// cells might be counted multiple times (<c>SUM((A1;A1)) = 2</c> if <c>A1</c> is <c>1</c>).
        /// </summary>
        public static AnyValue ReferenceUnion(in AnyValue left, in AnyValue right, CalcContext ctx)
        {
            var leftConversionResult = ConvertToReference(left);
            if (!leftConversionResult.TryPickT0(out var leftReference, out var leftError))
                return leftError;

            var rightConversionResult = ConvertToReference(right);
            if (!rightConversionResult.TryPickT0(out var rightReference, out var rightError))
                return rightError;

            return Reference.UnionOp(leftReference, rightReference, ctx.HasWorksheet ? ctx.Worksheet : null).Match<AnyValue>(
                reference => reference,
                error => error);
        }

        private static OneOf<Reference, XLError> ConvertToReference(in AnyValue value)
        {
            return value._index switch
            {
                ReferenceValue => value.ReferenceOrThrow,
                ErrorValue => value._error,
                _ => XLError.IncompatibleValue
            };
        }

        #endregion

        #region Arithmetic unary operations

        /// <summary>
        /// Unary plus doesn't convert to a number, so the type and the value stay. A reference to more than one cell is an
        /// operand as in other operators. The result is one cell or an array of the values. In an array of references, only a reference
        /// to one cell has a value.
        /// </summary>
        public AnyValue UnaryPlus(CalcContext context)
        {
            var value = IntersectOperand(this, context);
            if (value.TryPickArray(out var array) && array.HasReferences)
                return ReferencesArray.Read(array, ReferenceItems.OneCell, context);

            if (!value.TryPickReference(out var reference, out _) || reference.IsSingleCell())
                return value;

            return reference.ToArray(context).Match<AnyValue>(values => values, error => error);
        }

        public AnyValue UnaryMinus(CalcContext context)
            => UnaryOperation(this, x => -x, context);

        public AnyValue UnaryPercent(CalcContext context)
            => UnaryOperation(this, static x => Functions.XLMath.ToZeroIfSubnormal(x / 100.0), context);

        private static AnyValue UnaryOperation(in AnyValue operand, Func<double, double> operatorFn, CalcContext context)
        {
            var value = IntersectOperand(operand, context);
            if (value.TryPickSingleOrMultiValue(out var single, out var array, context))
                return UnaryArithmeticOp(single, operatorFn, context).ToAnyValue();

            return GroupItemResults.Create(context, array, null, array.Apply(arrayConst => UnaryArithmeticOp(arrayConst, operatorFn, context), context));
        }

        private static ScalarValue UnaryArithmeticOp(ScalarValue value, Func<double, double> op, CalcContext ctx)
        {
            var conversionResult = value.ToNumber(ctx);
            if (!conversionResult.TryPickT0(out var number, out var error))
                return error;

            return op(number);
        }

        #endregion

        #region Arithmetic binary operators

        /// <summary>
        /// Add two values.
        /// </summary>
        /// <param name="left">The left operand.</param>
        /// <param name="right">The right operand.</param>
        /// <param name="context">The context of the calculation.</param>
        /// <param name="isLastOperation">Does the operation give the result of the formula? Then a result that is almost zero is zero.</param>
        public static AnyValue BinaryPlus(in AnyValue left, in AnyValue right, CalcContext context, bool isLastOperation = false)
        {
            if (isLastOperation)
            {
                return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
                {
                    return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => Functions.XLMath.ToZeroIfAlmostZero(Functions.RegisterMath.Add(lhs, rhs), lhs), ctx);
                }, context);
            }

            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => Functions.RegisterMath.Add(lhs, rhs), ctx);
            }, context);
        }

        /// <summary>
        /// Subtract the right value from the left value.
        /// </summary>
        /// <inheritdoc cref="BinaryPlus"/>
        public static AnyValue BinaryMinus(in AnyValue left, in AnyValue right, CalcContext context, bool isLastOperation = false)
        {
            if (isLastOperation)
            {
                return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
                {
                    return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => Functions.XLMath.ToZeroIfAlmostZero(Functions.RegisterMath.Subtract(lhs, rhs), lhs), ctx);
                }, context);
            }

            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => Functions.RegisterMath.Subtract(lhs, rhs), ctx);
            }, context);
        }

        public static AnyValue BinaryMult(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => Functions.XLMath.ToZeroIfSubnormal(Functions.RegisterMath.Multiply(lhs, rhs)), ctx);
            }, context);
        }

        public static AnyValue BinaryDiv(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => Functions.XLMath.Divide(lhs, rhs), ctx);
            }, context);
        }

        public static AnyValue BinaryExp(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, Functions.XLMath.Power, ctx);
            }, context);
        }

        #endregion

        #region Comparison operators

        public static AnyValue IsEqual(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return CompareValues(leftItem, rightItem, ctx.Culture, order: false).Match<ScalarValue>(
                    static cmp => cmp == 0,
                    static error => error);
            }, context);
        }

        public static AnyValue IsNotEqual(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return CompareValues(leftItem, rightItem, ctx.Culture, order: false).Match<ScalarValue>(
                    static cmp => cmp != 0,
                    static error => error);
            }, context);
        }

        public static AnyValue IsGreaterThan(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return CompareValues(leftItem, rightItem, ctx.Culture, order: true).Match<ScalarValue>(
                    static cmp => cmp > 0,
                    static error => error);
            }, context);
        }

        public static AnyValue IsGreaterThanOrEqual(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return CompareValues(leftItem, rightItem, ctx.Culture, order: true).Match<ScalarValue>(
                    static cmp => cmp >= 0,
                    static error => error);
            }, context);
        }

        public static AnyValue IsLessThan(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return CompareValues(leftItem, rightItem, ctx.Culture, order: true).Match<ScalarValue>(
                    static cmp => cmp < 0,
                    static error => error);
            }, context);
        }

        public static AnyValue IsLessThanOrEqual(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                return CompareValues(leftItem, rightItem, ctx.Culture, order: true).Match<ScalarValue>(
                    static cmp => cmp <= 0,
                    static error => error);
            }, context);
        }

        #endregion

        public static AnyValue Concat(in AnyValue left, in AnyValue right, CalcContext context)
        {
            return BinaryOperation(in left, in right, static (in ScalarValue leftItem, in ScalarValue rightItem, CalcContext ctx) =>
            {
                var leftTextResult = leftItem.ToText(ctx.Culture);
                if (!leftTextResult.TryPickT0(out var leftText, out var leftError))
                    return leftError;

                var rightTextResult = rightItem.ToText(ctx.Culture);
                if (!rightTextResult.TryPickT0(out var rightText, out var rightError))
                    return rightError;

                return Text.JoinToLimit(leftText, rightText);
            }, context);
        }

        private static AnyValue BinaryOperation(in AnyValue leftOperand, in AnyValue rightOperand, BinaryFunc func, CalcContext context)
        {
            var left = IntersectOperand(leftOperand, context);
            var right = IntersectOperand(rightOperand, context);
            // A single value has no array.
            left.TryPickSingleOrMultiValue(out var leftSingle, out var leftArray, context);
            right.TryPickSingleOrMultiValue(out var rightSingle, out var rightArray, context);
            if (leftArray is null && rightArray is null)
                return func(in leftSingle, in rightSingle, context).ToAnyValue();

            return GroupItemResults.Create(context, leftArray, rightArray, ApplyToArrays(in leftSingle, leftArray, in rightSingle, rightArray, func, context));
        }

        private static AnyValue ApplyToArrays(in ScalarValue leftSingle, Array? leftArray, in ScalarValue rightSingle, Array? rightArray, BinaryFunc func, CalcContext context)
        {
            if (leftArray is null)
            {
                var broadcastedLeftArray = new ScalarArray(leftSingle, rightArray!.Width, rightArray.Height);
                return broadcastedLeftArray.Apply(rightArray, func, context);
            }

            if (rightArray is null)
            {
                var broadcastedRightArray = new ScalarArray(rightSingle, leftArray.Width, leftArray.Height);
                return leftArray.Apply(broadcastedRightArray, func, context);
            }

            var unifiedRows = Math.Max(leftArray.Height, rightArray.Height);
            var unifiedColumns = Math.Max(leftArray.Width, rightArray.Width);

            var leftBroadcastedArray = leftArray.Broadcast(unifiedRows, unifiedColumns);
            var rightBroadcastedArray = rightArray.Broadcast(unifiedRows, unifiedColumns);

            return leftBroadcastedArray.Apply(rightBroadcastedArray, func, context);
        }

        private static ScalarValue BinaryArithmeticOp(in ScalarValue left, in ScalarValue right, BinaryNumberFunc func, CalcContext ctx)
        {
            var leftConversionResult = left.ToNumber(ctx);
            if (!leftConversionResult.TryPickT0(out var leftNumber, out var leftError))
            {
                return leftError;
            }

            var rightConversionResult = right.ToNumber(ctx);
            if (!rightConversionResult.TryPickT0(out var rightNumber, out var rightError))
            {
                return rightError;
            }

            // Excel has no NaN or infinity, e.g. (-1)^0.5 or 1E308*10 is #NUM!.
            return func(leftNumber, rightNumber).Match<ScalarValue>(
                number => double.IsNaN(number) || double.IsInfinity(number) ? XLError.NumberInvalid : number,
                error => error);
        }

        /// <summary>
        /// Compare two scalar values using Excel semantic. Rules for comparison are following:
        /// <list type="bullet">
        ///     <item>Logical is always greater than any text (thus transitively greater than any number)</item>
        ///     <item>Text is always greater than any number, even if empty string</item>
        ///     <item>Logical are compared by value</item>
        ///     <item>Numbers are compared at 15 significant digits</item>
        ///     <item>Text is compared without case in the order of <see cref="XLTextComparer"/> for the workbook culture.</item>
        ///     <item>
        ///         If any argument is error, return error (general rule for all operators).
        ///         If all args are errors, pick leftmost error (technically it is left to
        ///         implementation, but excel sems to be using left one)
        ///     </item>
        /// </list>
        /// </summary>
        /// <param name="left">Left hand operand of the comparison.</param>
        /// <param name="right">Right hand operand of the comparison.</param>
        /// <param name="culture">Culture to use for comparison.</param>
        /// <param name="order">Is the comparison an order comparison (e.g. <c>&lt;</c>), not an equality?</param>
        /// <returns>
        ///     Return -1 (negative)  if left less than right
        ///     Return 1 (positive) if left greater than left
        ///     Return 0 if both operands are considered equal.
        /// </returns>
        private static OneOf<int, XLError> CompareValues(ScalarValue left, ScalarValue right, CultureInfo culture, bool order)
        {
            // The order of two texts depends on the language. The equality of two texts depends on the language only for
            // some letters, e.g. i in Turkish and æ in Danish.
            if (left.IsText && right.IsText)
            {
                if (order)
                {
                    CalculationRecorder.Current?.Locale();
                }
                else
                {
                    CalculationRecorder.Current?.LocaleOfEquality(left.GetText(), right.GetText());

                    // An equality is faster than an order.
                    return XLTextComparer.Equals(left.GetText(), right.GetText(), culture) ? 0 : 1;
                }
            }

            return left.Match(culture,
                _ => right.Match<OneOf<int, XLError>, CultureInfo>(culture,
                        _ => 0,
                        (rightLogical, _) => false.CompareTo(rightLogical),
                        (rightNumber, _) => 0.0.CompareTo(rightNumber),
                        (rightText, culture) => XLTextComparer.Compare(string.Empty, rightText, culture),
                        (rightError, _) => rightError),
                (leftLogical, _) => right.Match<OneOf<int, XLError>, bool>(leftLogical,
                        leftLogical => leftLogical.CompareTo(false),
                        (rightLogical, leftLogical) => leftLogical.CompareTo(rightLogical),
                        (rightNumber, _) => 1,
                        (rightText, _) => 1,
                        (rightError, _) => rightError),
                (leftNumber, _) => right.Match<OneOf<int, XLError>, double>(leftNumber,
                        leftNumber => leftNumber.CompareTo(0.0),
                        (rightLogical, _) => -1,
                        (rightNumber, leftNumber) => Functions.XLMath.CompareAt15Digits(leftNumber, rightNumber),
                        (rightText, _) => -1,
                        (rightError, _) => rightError),
                (leftText, culture) => right.Match<OneOf<int, XLError>, string, CultureInfo>(leftText, culture,
                        (leftText, culture) => XLTextComparer.Compare(leftText, string.Empty, culture),
                        (rightLogical, _, _) => -1,
                        (rightNumber, _, _) => 1,
                        (rightText, leftText, culture) => XLTextComparer.Compare(leftText, rightText, culture),
                        (rightError, _, _) => rightError),
                (leftError, _) => leftError);
        }

        public override string ToString()
        {
            return _index switch
            {
                BlankValue => "Blank",
                LogicalValue => $"Logical: {_logical.ToString().ToUpper()}",
                NumberValue => $"Number: {_number}",
                TextValue => $"Text: {TextOrThrow}",
                ErrorValue => $"Error: {_error.ToDisplayString()}",
                ArrayValue => $"Array{ArrayOrThrow.Height}x{ArrayOrThrow.Width}",
                ReferenceValue => $"Reference: {string.Join(",", ReferenceOrThrow.Areas.Select(a => $"{a.FirstAddress}:{a.LastAddress}"))}",
                _ => throw new InvalidOperationException()
            };
        }

        /// <summary>
        /// Get 2d size of the value. For scalars, it's 1x1, for multi-area references,
        /// it's also 1x1,because it is converted to <c>#VALUE!</c> error.
        /// </summary>
        public (int Rows, int Columns) GetArraySize()
        {
            if (IsScalarType)
                return (1, 1);

            if (TryPickArray(out var array))
                return (array.Height, array.Width);

            if (TryPickArea(out var area, out _))
                return (area.RowSpan, area.ColumnSpan);

            // Multi area is just error = scalar
            return (1, 1);
        }

        /// <summary>
        /// Return the array value.
        /// </summary>
        /// <exception cref="InvalidCastException" />
        public Array GetArray() => _index == ArrayValue ? ArrayOrThrow : throw new InvalidCastException();

        private delegate OneOf<double, XLError> BinaryNumberFunc(double lhs, double rhs);
    }

    internal delegate ScalarValue BinaryFunc(in ScalarValue lhs, in ScalarValue rhs, CalcContext ctx);
}
