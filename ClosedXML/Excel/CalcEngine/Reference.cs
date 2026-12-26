using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// Reference is a collection of cells in the workbook. It's used in formula evaluation.
    /// Every reference has at least one cell.
    /// </summary>
    internal class Reference
    {
        public Reference(XLRangeAddress area)
        {
            if (!area.IsNormalized)
                throw new ArgumentException();

            Areas = new List<XLRangeAddress>(1) { area };
        }

        /// <summary>
        /// Ctor that reuses parameter to keep allocations low - don't modify the collection after it is passed to ctor.
        /// </summary>
        public Reference(IReadOnlyList<XLRangeAddress> areas)
        {
            if (areas.Count < 1)
                throw new ArgumentException();

            Areas = areas;
        }

        public Reference(IXLRanges ranges)
        {
            if (ranges.Count < 1)
                throw new ArgumentException();

            var areas = new List<XLRangeAddress>(ranges.Count);
            foreach (var range in ranges)
                areas.Add((XLRangeAddress)range.RangeAddress);

            Areas = areas;
        }

        /// <summary>
        /// List of areas of the range (at least one). All areas are valid and normalized. Some areas have worksheet and some don't.
        /// </summary>
        internal IReadOnlyList<XLRangeAddress> Areas { get; }

        /// <summary>
        /// Is it a reference to the same area in a range of sheets, for example <c>'Jan:Mar'!A1:B2</c>? A union can have the
        /// same areas, but it is not such a reference.
        /// </summary>
        internal bool IsThreeDimensional { get; init; }

        /// <summary>
        /// Is the reference the result of a function, for example of <c>IF(TRUE,A1:B2)</c>?
        /// </summary>
        internal bool IsFunctionResult { get; init; }

        /// <summary>
        /// Get the reference as the result of a function.
        /// </summary>
        internal Reference ToFunctionResult() => new(Areas) { IsThreeDimensional = IsThreeDimensional, IsFunctionResult = true };

        /// <summary>
        /// Does the reference have more than one area, and the areas are not a range of sheets?
        /// </summary>
        internal bool IsUnion => Areas.Count > 1 && !IsThreeDimensional;

        /// <summary>
        /// The error for a reference to more than one area, where the calculation needs a value or an array.
        /// </summary>
        internal XLError AreasError => IsThreeDimensional && !IsFunctionResult ? XLError.CellReference : XLError.IncompatibleValue;

        /// <summary>
        /// Are the cells in a different workbook?
        /// </summary>
        internal bool IsExternal => Areas[0].Worksheet is { Workbook.IsExternalBook: true };

        /// <summary>
        /// Get total number of cells coverted by all areas (double counts overlapping areas).
        /// </summary>
        internal long NumberOfCells
        {
            get
            {
                // The number of cells of a sheet doesn't fit into an int.
                var size = 0L;
                for (var i = 0; i < Areas.Count; ++i)
                    size += (long)Areas[i].ColumnSpan * Areas[i].RowSpan;

                return size;
            }
        }

        public static OneOf<Reference, XLError> RangeOp(Reference lhs, Reference rhs, XLWorksheet contextWorksheet)
        {
            var lhsWorksheets = lhs.Areas.Count == 1
                ? lhs.Areas.Select(a => a.Worksheet).Where(ws => ws is not null).ToList()!
                : lhs.Areas.Select(a => a.Worksheet ?? contextWorksheet).Where(ws => ws is not null).Distinct().ToList();
            if (lhsWorksheets.Count() > 1)
                return XLError.IncompatibleValue;

            var lhsWorksheet = lhsWorksheets.SingleOrDefault();

            var rhsWorksheets = rhs.Areas.Count == 1
                ? rhs.Areas.Select(a => a.Worksheet).Where(ws => ws is not null).ToList()!
                : rhs.Areas.Select(a => a.Worksheet ?? contextWorksheet).Where(ws => ws is not null).Distinct().ToList();
            if (rhsWorksheets.Count() > 1)
                return XLError.IncompatibleValue;

            var rhsWorksheet = rhsWorksheets.SingleOrDefault();

            if (rhsWorksheet is not null)
            {
                if ((lhsWorksheet ?? contextWorksheet) != rhsWorksheet)
                    return XLError.IncompatibleValue;
            }

            var minCol = XLHelper.MaxColumnNumber;
            var maxCol = 1;
            var minRow = XLHelper.MaxRowNumber;
            var maxRow = 1;
            foreach (var area in lhs.Areas.Concat(rhs.Areas))
            {
                // Areas are normalized, so I don't have to check opposite corners
                minRow = Math.Min(minRow, area.FirstAddress.RowNumber);
                maxRow = Math.Max(maxRow, area.LastAddress.RowNumber);
                minCol = Math.Min(minCol, area.FirstAddress.ColumnNumber);
                maxCol = Math.Max(maxCol, area.LastAddress.ColumnNumber);
            }

            var sheet = lhsWorksheet ?? rhsWorksheet;
            return new Reference(new XLRangeAddress(
                new XLAddress(sheet, minRow, minCol, false, false),
                new XLAddress(sheet, maxRow, maxCol, false, false)));
        }

        public static OneOf<Reference, XLError> UnionOp(Reference lhs, Reference rhs, XLWorksheet? contextWorksheet)
        {
            // Excel accepts only areas of one sheet.
            var areas = lhs.Areas.Concat(rhs.Areas).ToList();
            var worksheet = areas[0].Worksheet ?? contextWorksheet;
            if (lhs.IsThreeDimensional || rhs.IsThreeDimensional || areas.Exists(area => (area.Worksheet ?? contextWorksheet) != worksheet))
                return XLError.IncompatibleValue;

            return new Reference(areas);
        }

        /// <summary>
        /// The range intersection operator. Excel intersects each area of the left operand with each
        /// area of the right operand. The result has each intersection that contains cells.
        /// </summary>
        /// <returns>The intersections, <see cref="XLError.NullValue"/> if no cells are in both
        /// operands, or <see cref="XLError.IncompatibleValue"/> if the areas are on more than one sheet.</returns>
        public static OneOf<Reference, XLError> Intersect(Reference lhs, Reference rhs, CalcContext ctx)
        {
            var sheet = lhs.Areas[0].Worksheet ?? ctx.Worksheet;
            if (!AreAllAreasOnSheet(lhs, sheet, ctx) || !AreAllAreasOnSheet(rhs, sheet, ctx))
                return XLError.IncompatibleValue;

            List<XLRangeAddress>? intersections = null;
            for (var i = 0; i < lhs.Areas.Count; ++i)
            {
                var leftArea = lhs.Areas[i].WithWorksheet(sheet);
                for (var j = 0; j < rhs.Areas.Count; ++j)
                {
                    var intersection = leftArea.Intersection(rhs.Areas[j].WithWorksheet(sheet));
                    if (intersection.IsValid)
                        (intersections ??= new List<XLRangeAddress>()).Add(intersection);
                }
            }

            return intersections is not null ? new Reference(intersections) : XLError.NullValue;
        }

        private static bool AreAllAreasOnSheet(Reference reference, XLWorksheet sheet, CalcContext ctx)
        {
            // An area without a sheet is on the sheet of the formula.
            for (var i = 0; i < reference.Areas.Count; ++i)
            {
                if ((reference.Areas[i].Worksheet ?? ctx.Worksheet) != sheet)
                    return false;
            }

            return true;
        }

        /// <summary>
        /// Do an implicit intersection of an address.
        /// </summary>
        /// <param name="formulaAddress"></param>
        /// <returns>
        /// An address of the intersection or error if intersection failed. A range of sheets has no intersection, also if
        /// it is the result of a function, e.g. <c>@IF(TRUE,Jan:Mar!A1)</c> is <c>#REF!</c>.
        /// </returns>
        public OneOf<Reference, XLError> ImplicitIntersection(IXLAddress formulaAddress)
        {
            if (IsThreeDimensional)
                return XLError.CellReference;

            if (Areas.Count != 1)
                return AreasError;

            var area = Areas.Single();
            if (area.RowSpan == 1 && area.ColumnSpan == 1)
                return this;

            var column = formulaAddress.ColumnNumber;
            var row = formulaAddress.RowNumber;

            if (area.ColumnSpan == 1 && area.FirstAddress.RowNumber <= row && row <= area.LastAddress.RowNumber)
            {
                var intersection = new XLAddress(area.Worksheet, row, area.FirstAddress.ColumnNumber, false, false);
                return new Reference(new XLRangeAddress(intersection, intersection));
            }

            if (area.RowSpan == 1 && area.FirstAddress.ColumnNumber <= column && column <= area.LastAddress.ColumnNumber)
            {
                var intersection = new XLAddress(area.Worksheet, area.FirstAddress.RowNumber, column, false, false);
                return new Reference(new XLRangeAddress(intersection, intersection));
            }

            return XLError.IncompatibleValue;
        }

        internal bool IsSingleCell()
        {
            return Areas.Count == 1 && Areas[0].IsSingleCell();
        }

        internal bool TryGetSingleCellValue(out ScalarValue value, CalcContext ctx)
        {
            if (!IsSingleCell())
            {
                value = default;
                return false;
            }

            var area = Areas.Single();
            value = ctx.GetCellValue(area.Worksheet, area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber);
            return true;
        }

        internal OneOf<Array, XLError> ToArray(CalcContext context)
        {
            if (Areas.Count != 1)
                return AreasError;

            var area = Areas.Single();

            return new ReferenceArray(area, context);
        }

        public OneOf<Array, XLError> Apply(Func<ScalarValue, ScalarValue> op, CalcContext context)
        {
            if (Areas.Count != 1)
                return AreasError;

            var area = Areas.Single();
            var width = area.ColumnSpan;
            var height = area.RowSpan;
            var startColumn = area.FirstAddress.ColumnNumber;
            var startRow = area.FirstAddress.RowNumber;
            var data = context.AllocateArray<ScalarValue>(height, width);
            for (int y = 0; y < height; ++y)
            {
                for (int x = 0; x < width; ++x)
                {
                    var row = startRow + y;
                    var column = startColumn + x;
                    var cellValue = context.GetCellValue(area.Worksheet, row, column);
                    data[y, x] = op(cellValue);
                }
            }

            return new ConstArray(data);
        }
    }
}
