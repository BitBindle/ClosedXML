using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Formatting;
using ClosedXML.Utils;

namespace ClosedXML.Excel;

/// <summary>
/// API object to modify properties of a cell format of a <see cref="IXLFormatContainer"/>.
/// The methods and properties create a modified formats and the formats are registered
/// in the <see cref="XLWorkbookStyles"/>.
/// </summary>
internal partial class XLCellFormat
{
    private readonly XLWorkbook _workbook;
    private readonly Hierarchy _formatValue;

    private XLCellFormat(XLWorkbook workbook, Hierarchy formatValue)
    {
        _workbook = workbook;
        _formatValue = formatValue;
    }

    internal XLNumberCellFormat NumberFormat => new(this);

    internal XLFontCellFormat Font => new(this);

    internal XLFillCellFormat Fill => new(this);

    internal XLBorderCellFormat Border => new(this);

    internal XLAlignmentCellFormat Alignment => new(this);

    internal XLProtectionCellFormat Protection => new(this);

    internal bool IncludeQuotePrefix
    {
        get => Resolve(static format => format.IncludeQuotePrefix);
        set => ModifyFormat((format, includeQuotePrefix) => format with { IncludeQuotePrefix = includeQuotePrefix }, value);
    }

    /// <summary>
    /// Cell areas in a workbook that should be updated when format is changed, e.g. when we have
    /// a format API object for a row container, the area are all cells of the row. It must be
    /// an area, so we can satisfy the <see cref="IXLBorder.OutsideBorder"/> and
    /// <see cref="IXLBorder.InsideBorder"/> property setters.
    /// </summary>
    private IReadOnlyList<SheetArea> Areas { get; init; } = Array.Empty<SheetArea>();

    /// <summary>
    /// Formatting is updated for these columns and their cells. An empty cell gets its own format only
    /// if its row has a format. The values are unique columns, sorted by column number in ascending order.
    /// </summary>
    private XLColumnArea[] Columns { get; init; } = Array.Empty<XLColumnArea>();

    /// <summary>
    /// Formatting is updated for these rows and their cells. An empty cell gets its own format only if its
    /// row and column have different formats. The values are unique rows, sorted by row number in ascending order.
    /// </summary>
    private XLRowArea[] Rows { get; init; } = Array.Empty<XLRowArea>();

    /// <summary>
    /// Formatting is updated for these worksheets. This doesn't update cells within the sheets, only
    /// the sheets and materialized rows and columns of the sheets.
    /// </summary>
    private IReadOnlyList<string> Worksheets { get; init; } = Array.Empty<string>();

    /// <summary>
    /// Should the formatting be updated for the default format of a workbook (plus cascade to all
    /// formats below, containers and areas).
    /// </summary>
    private bool DefaultFormat { get; init; }

    /// <summary>
    /// A flag indicating API object is for XLCells. Unlike other range API objects, the XLCells
    /// has a non-standard outside/inside borders behavior.
    /// </summary>
    private bool IsCells { get; init; }

    public override bool Equals(object? obj)
    {
        return obj is IXLStyle other && (this as IEquatable<IXLStyle>).Equals(other);
    }

    public override int GetHashCode()
    {
        return 0;
    }

    internal static XLCellFormat ForCell(XLCell cell)
    {
        var workbook = cell.Worksheet.Workbook;
        var sheetName = cell.Worksheet.Name;
        var cellPoint = cell.Point;
        var formatValue = new Hierarchy(workbook, sheetName, cellPoint.Column, cellPoint.Row, cellPoint);
        return new XLCellFormat(workbook, formatValue)
        {
            Areas = new[] { new SheetArea(sheetName, new Area(cellPoint)) }
        };
    }

    internal static XLCellFormat ForColumn(XLColumn column)
    {
        var workbook = column.Worksheet.Workbook;
        var columnArea = column.Area;
        var formatValue = new Hierarchy(workbook, columnArea.Name, columnArea.ColumNumber, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Columns = new[] { columnArea }
        };
    }

    internal static XLCellFormat ForColumns(XLWorkbook workbook, XLWorksheet? formatValueSheet, IEnumerable<XLColumn> columns)
    {
        var columnAreas = columns.Select(x => x.Area).Distinct().OrderBy(x => x.ColumNumber).ToArray();
        var formatValue = new Hierarchy(workbook, formatValueSheet?.Name, null, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Columns = columnAreas
        };
    }

    internal static XLCellFormat ForRow(XLRow row)
    {
        var workbook = row.Worksheet.Workbook;
        var rowArea = row.Area;
        var formatValue = new Hierarchy(workbook, rowArea.Name, null, rowArea.RowNumber, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Rows = new[] { rowArea }
        };
    }

    internal static XLCellFormat ForRows(XLWorkbook workbook, XLWorksheet? formatValueSheet, IEnumerable<XLRow> rows)
    {
        var rowAreas = rows.Select(x => x.Area).Distinct().OrderBy(x => x.RowNumber).ToArray();
        var formatValue = new Hierarchy(workbook, formatValueSheet?.Name, null, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Rows = rowAreas
        };
    }

    internal static XLCellFormat ForWorksheet(XLWorksheet worksheet)
    {
        var workbook = worksheet.Workbook;
        var formatValue = new Hierarchy(workbook, worksheet.Name, null, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Worksheets = new[] { worksheet.Name }
        };
    }

    internal static XLCellFormat ForWorkbook(XLWorkbook workbook)
    {
        var formatValue = new Hierarchy(workbook, null, null, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            DefaultFormat = true
        };
    }

    internal static XLCellFormat ForAreas(XLWorkbook workbook, IReadOnlyList<SheetArea> areas, XLWorksheet? sheet)
    {
        var formatValue = new Hierarchy(workbook, sheet?.Name, null, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Areas = areas
        };
    }

    internal static XLCellFormat ForCells(XLWorkbook workbook, IReadOnlyList<SheetArea> areas, XLWorksheet? sheet)
    {
        var formatValue = new Hierarchy(workbook, sheet?.Name, null, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Areas = areas,
            IsCells = true
        };
    }

    internal static XLCellFormat ForRange(XLWorksheet sheet, XLRangeAddress rangeAddress)
    {
        var workbook = sheet.Workbook;
        var formatValue = new Hierarchy(workbook, sheet.Name, null, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Areas = new[] { SheetArea.From(rangeAddress) }
        };
    }

    internal static XLCellFormat ForTableRows(XLWorksheet sheet, SheetArea[] rowAreas)
    {
        var workbook = sheet.Workbook;
        var formatValue = new Hierarchy(workbook, sheet.Name, null, null, null);
        return new XLCellFormat(workbook, formatValue)
        {
            Areas = rowAreas
        };
    }

    internal T Resolve<T>(Func<XLCellFormatValue, T> selector)
    {
        var format = _formatValue.Resolve();
        return selector(format);
    }

    internal void ModifyFormat<TProperty>(Func<XLCellFormatValue, TProperty, XLCellFormatValue> modifyFormat, TProperty value)
    {
        var styles = _workbook.Styles;
        Modify(format => styles.GetRegisteredCellFormat(format, cellFormat => modifyFormat(cellFormat, value)));
    }

    // TODO Styles: Move modification methods of each component to the XLCellCollection. Modification
    // of component should always update CustomFormat and to make sure that is done, it should be done
    // in a one place.
    internal void ModifyNumberFormat(XLNumberFormat numberFormat)
    {
        var styles = _workbook.Styles;
        Modify(format =>
        {
            var modifiedNumberFormat = styles.RegisterNumberFormat(numberFormat);
            var modifiedFormat = styles.GetRegisteredCellFormat(format, cellFormat => cellFormat with
            {
                NumberFormat = modifiedNumberFormat,
                CustomFormat = format.CustomFormat | CellFormatComponents.NumberFormat
            });
            return modifiedFormat;
        });
    }

    internal void ModifyFont<TProperty>(Func<XLFontFormatValue, TProperty, XLFontFormatValue> modifyFont, TProperty value)
    {
        var styles = _workbook.Styles;
        Modify(format =>
        {
            var modifiedFont = styles.GetRegisteredFontFormat(format.Font, font => modifyFont(font, value));
            var modifiedFormat = styles.GetRegisteredCellFormat(format, cellFormat => cellFormat with
            {
                Font = modifiedFont,
                CustomFormat = format.CustomFormat | CellFormatComponents.Font
            });
            return modifiedFormat;
        });
    }

    internal void ModifyFill<TProperty>(Func<XLFillFormatValue, TProperty, XLFillFormatValue> modifyFill, TProperty value)
    {
        var styles = _workbook.Styles;
        Modify(format =>
        {
            var modifiedFill = styles.GetRegisteredFillFormat(format.Fill, fill => modifyFill(fill, value));
            var modifiedFormat = styles.GetRegisteredCellFormat(format, cellFormat => cellFormat with
            {
                Fill = modifiedFill,
                CustomFormat = format.CustomFormat | CellFormatComponents.Fill
            });
            return modifiedFormat;
        });
    }

    internal void ModifyBorder<TProperty>(Func<XLBorderFormatValue, TProperty, XLBorderFormatValue> modifyBorder, TProperty value)
    {
        var styles = _workbook.Styles;
        Modify(GetModifyBorderFunc(border => modifyBorder(border, value), styles));
    }

    internal void ModifyAlignment<TProperty>(Func<XLAlignmentFormatValue, TProperty, XLAlignmentFormatValue> modifyAlignment, TProperty value)
    {
        var styles = _workbook.Styles;
        Modify(format =>
        {
            var modifiedAlignment = styles.RegisterAlignmentFormat(modifyAlignment(format.Alignment, value));
            var modifiedFormat = styles.GetRegisteredCellFormat(format, cellFormat => cellFormat with
            {
                Alignment = modifiedAlignment,
                CustomFormat = format.CustomFormat | CellFormatComponents.Alignment
            });
            return modifiedFormat;
        });
    }

    internal void ModifyProtection<TProperty>(Func<XLProtectionFormatValue, TProperty, XLProtectionFormatValue> modifyProtection, TProperty value)
    {
        var styles = _workbook.Styles;
        Modify(format =>
        {
            var modifiedProtection = styles.RegisterProtectionFormat(modifyProtection(format.Protection, value));
            var modifiedFormat = styles.GetRegisteredCellFormat(format, cellFormat => cellFormat with
            {
                Protection = modifiedProtection,
                CustomFormat = format.CustomFormat | CellFormatComponents.Protection
            });
            return modifiedFormat;
        });
    }

    internal void ModifyOuterBorder<TProperty>(Func<XLBorderLine, TProperty, XLBorderLine> modify, TProperty value)
    {
        var styles = _workbook.Styles;
        if (IsCells)
        {
            var setAll = GetModifyBorderFunc(border => border with
            {
                Left = modify(border.Left, value),
                Top = modify(border.Top, value),
                Right = modify(border.Right, value),
                Bottom = modify(border.Bottom, value),
            }, styles);
            foreach (var (sheetName, area) in Areas)
            {
                if (!_workbook.TryGetWorksheet(sheetName, out XLWorksheet? worksheet))
                    continue;

                ApplyToAll(area, setAll, worksheet);
            }

            return;
        }

        // Change only top and bottom border of a row. The style is used by non-materialized cells
        // in a row and will be used by non-materialized cells in a row. Same applies to columns.
        var setTopAndBottom = GetModifyBorderFunc(border => border with
        {
            Top = modify(border.Top, value),
            Bottom = modify(border.Bottom, value),
        }, styles);
        ModifyRows(Rows, setTopAndBottom);

        var setLeftAndRight = GetModifyBorderFunc(border => border with
        {
            Left = modify(border.Left, value),
            Right = modify(border.Right, value),
        }, styles);
        ModifyColumns(Columns, setLeftAndRight);

        // A normal path for range API object (except XLCells). Set outer border to areas.
        // Worksheet doesn't have an outer border.
        var setLeft = GetModifyBorderFunc(border => border with { Left = modify(border.Left, value) }, styles);
        var setTop = GetModifyBorderFunc(border => border with { Top = modify(border.Top, value) }, styles);
        var setRight = GetModifyBorderFunc(border => border with { Right = modify(border.Right, value) }, styles);
        var setBottom = GetModifyBorderFunc(border => border with { Bottom = modify(border.Bottom, value) }, styles);
        foreach (var area in Areas)
        {
            if (!_workbook.TryGetWorksheet(area.Name, out XLWorksheet? worksheet))
                continue;

            var formatResolver = new FormatResolver(worksheet);
            var cellsCollection = worksheet.Internals.CellsCollection;

            // Left side
            var left = area.Area.SliceFromLeft(1);
            cellsCollection.ApplyFormatOnAll(left, setLeft, formatResolver.Resolve);

            // Top side
            var top = area.Area.SliceFromTop(1);
            cellsCollection.ApplyFormatOnAll(top, setTop, formatResolver.Resolve);

            // Right side
            var right = area.Area.SliceFromRight(1);
            cellsCollection.ApplyFormatOnAll(right, setRight, formatResolver.Resolve);

            // Bottom side
            var bottom = area.Area.SliceFromBottom(1);
            cellsCollection.ApplyFormatOnAll(bottom, setBottom, formatResolver.Resolve);
        }
    }

    internal void ModifyInnerBorder<TProperty>(Func<XLBorderLine, TProperty, XLBorderLine> modify, TProperty value)
    {
        // Shortcut for XLCells - it has no inner borders
        if (IsCells)
            return;

        var styles = _workbook.Styles;
        ModifyInsideBordersOfRows(styles, modify, value);
        ModifyInsideBordersOfColumns(styles, modify, value);

        var setLeft = GetModifyBorderFunc(border => border with { Left = modify(border.Left, value) }, styles);
        var setTop = GetModifyBorderFunc(border => border with { Top = modify(border.Top, value) }, styles);
        var setRight = GetModifyBorderFunc(border => border with { Right = modify(border.Right, value) }, styles);
        var setBottom = GetModifyBorderFunc(border => border with { Bottom = modify(border.Bottom, value) }, styles);
        foreach (var (sheetName, area) in Areas)
        {
            if (!_workbook.TryGetWorksheet(sheetName, out XLWorksheet? worksheet))
                continue;

            var formatResolver = new FormatResolver(worksheet);
            var cellsCollection = worksheet.Internals.CellsCollection;

            // Setting line from both sides is not super useful, but keeps internal state consistent.
            if (area.Width > 1)
            {
                cellsCollection.ApplyFormatOnAll(area.SliceFromLeft(area.Width - 1), setRight, formatResolver.Resolve);
                cellsCollection.ApplyFormatOnAll(area.SliceFromRight(area.Width - 1), setLeft, formatResolver.Resolve);
            }

            if (area.Height > 1)
            {
                cellsCollection.ApplyFormatOnAll(area.SliceFromTop(area.Height - 1), setBottom, formatResolver.Resolve);
                cellsCollection.ApplyFormatOnAll(area.SliceFromBottom(area.Height - 1), setTop, formatResolver.Resolve);
            }
        }
    }

    private static Func<XLCellFormatValue, XLCellFormatValue> GetModifyBorderFunc(Func<XLBorderFormatValue, XLBorderFormatValue> modifyBorder, XLWorkbookStyles styles)
    {
        return format =>
        {
            var modifiedBorder = styles.GetRegisteredBorderFormat(format.Border, border =>
            {
                var modified = modifyBorder(border);

                // Per original behavior, the non-visible border can't hold color state, e.g. when
                // a border is set to from Thin to None and later changed back to Thick, it
                // shouldn't remember the original color.
                // That is not how Excel behaves and it makes everything harder (e.g. user can't
                // set the border color first and then border style), but it is what it is.
                if (!modified.Left.IsVisible)
                    modified = modified with { Left = XLBorderLine.None };

                if (!modified.Top.IsVisible)
                    modified = modified with { Top = XLBorderLine.None };

                if (!modified.Right.IsVisible)
                    modified = modified with { Right = XLBorderLine.None };

                if (!modified.Bottom.IsVisible)
                    modified = modified with { Bottom = XLBorderLine.None };

                if (!modified.Diagonal.IsVisible)
                    modified = modified with { Diagonal = XLBorderLine.None };

                return modified;
            });
            var modifiedFormat = styles.GetRegisteredCellFormat(format, cellFormat => cellFormat with
            {
                Border = modifiedBorder,
                CustomFormat = format.CustomFormat | CellFormatComponents.Border
            });
            return modifiedFormat;
        };
    }

    private void ModifyInsideBordersOfRows<TProperty>(XLWorkbookStyles styles, Func<XLBorderLine, TProperty, XLBorderLine> modify, TProperty value)
    {
        // For a single row, only the left are right border are counted as "inside". The top and bottom border touch the outside.
        var setLeftAndRight = GetModifyBorderFunc(border => border with
        {
            Left = modify(border.Left, value),
            Right = modify(border.Right, value),
        }, styles);

        // For multi-row rowspan, there are three different patterns:
        // Multi-row rowspan - top row
        var setLeftRightBottom = GetModifyBorderFunc(border => border with
        {
            Left = modify(border.Left, value),
            Right = modify(border.Right, value),
            Bottom = modify(border.Bottom, value),
        }, styles);

        // Multi-row rowspan - center rows. There isn't a center row in 2-row rowspan
        var setAll = GetModifyBorderFunc(border => border with
        {
            Left = modify(border.Left, value),
            Top = modify(border.Top, value),
            Right = modify(border.Right, value),
            Bottom = modify(border.Bottom, value),
        }, styles);

        // Multi-row rowspan - bottom row
        var setLeftTopRight = GetModifyBorderFunc(border => border with
        {
            Left = modify(border.Left, value),
            Top = modify(border.Top, value),
            Right = modify(border.Right, value),
        }, styles);

        // Set border for each rowspan
        for (var i = 0; i < Rows.Length; ++i)
        {
            // Find rowspan as a sequence of consecutive rows 
            var startIndex = i;
            var endIndex = i;
            while (endIndex + 1 < Rows.Length && Rows[endIndex + 1].RowNumber == Rows[endIndex].RowNumber + 1)
            {
                endIndex += 1;
            }

            i = endIndex;
            var rowSpanHeight = endIndex - startIndex + 1;
            if (rowSpanHeight > 1)
            {
                ModifyRows(Rows.AsSpan(startIndex, 1), setLeftRightBottom);
                ModifyRows(Rows.AsSpan(startIndex + 1, rowSpanHeight - 2), setAll);
                ModifyRows(Rows.AsSpan(endIndex, 1), setLeftTopRight);
            }
            else
            {
                ModifyRows(Rows.AsSpan(startIndex, 1), setLeftAndRight);
            }
        }
    }

    /// <summary>
    /// Modify the format of the rows and of their cells.
    /// </summary>
    private void ModifyRows(ReadOnlySpan<XLRowArea> rows, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat)
    {
        XLWorksheet? crossSheet = null;
        XLCellFormatValue? newRowFormat = null;
        var crossFormats = new List<KeyValuePair<int, XLCellFormatValue>>();
        foreach (var rowArea in rows)
        {
            if (!_workbook.TryGetWorksheet(rowArea.Name, out XLWorksheet? worksheet))
                continue;

            // A used cell without a format has the format of its row or column, so modify the cells before the row.
            var row = worksheet.Row(rowArea.RowNumber);
            ApplyToUsed(rowArea.Area.Area, modifyFormat, worksheet);

            // The new format of the row would hide the format of the columns. The empty cells of a row that has a format
            // already have the format of the row.
            if (row.FormatValue is not null)
            {
                ApplyColRowFormat(row, modifyFormat, worksheet);
                continue;
            }

            if (newRowFormat is null || crossSheet != worksheet)
            {
                crossSheet = worksheet;
                (newRowFormat, crossFormats) = GetColumnCrossFormats(worksheet, modifyFormat);
            }

            var formatSlice = worksheet.Internals.CellsCollection.FormatSlice;
            foreach (var (columnNumber, format) in crossFormats)
                SetEmptyCellFormat(formatSlice, new Point(rowArea.RowNumber, columnNumber), format);

            row.FormatValue = newRowFormat;
        }
    }

    /// <summary>
    /// Get the new format of a modified row that had no format, and the modified formats of its empty cells in the columns
    /// with a different format.
    /// </summary>
    /// <remarks>
    /// The last columns of the sheet without an <see cref="XLColumn"/> can have a different format than the sheet. The row
    /// then gets the format of the sheet or the format of the last columns. The method selects the format that needs fewer
    /// cells. If both need too many cells, the row gets the format of the sheet and hides the format of the last columns.
    /// The number also includes the columns in which a row already has a cell, because it applies to all modified rows.
    /// </remarks>
    private static (XLCellFormatValue RowFormat, List<KeyValuePair<int, XLCellFormatValue>> CrossFormats) GetColumnCrossFormats(XLWorksheet worksheet, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat)
    {
        var columns = worksheet.Internals.ColumnsCollection;
        var sheetFormat = modifyFormat(worksheet.GetFormat());
        var tailFormat = columns.Tail?.FormatValue is { } originalTailFormat ? modifyFormat(originalTailFormat) : sheetFormat;
        var modifiedFormats = new Dictionary<XLCellFormatValue, ModifiedColumnFormat>(ReferenceEqualityComparer<XLCellFormatValue>.Instance);
        var crossFormats = new List<KeyValuePair<int, XLCellFormatValue>>();
        var useTailFormat = false;
        if (columns.Tail is { } tail && !XLCellFormatValue.HaveSameLook(tailFormat, sheetFormat))
        {
            // Count the cells first, because the list can have up to 16 384 cells for a format that the row does not get.
            var columnsBeforeTail = tail.FirstColumn - 1;
            var columnsOfTail = XLHelper.MaxColumnNumber - columnsBeforeTail;
            var objectsUnlikeSheet = 0;
            var objectsUnlikeTail = 0;
            foreach (var (columnNumber, column) in columns)
            {
                if (tail.Contains(columnNumber))
                    --columnsOfTail;
                else
                    --columnsBeforeTail;

                var format = GetModifiedColumnFormat(column);
                if (!format.IsLikeSheet)
                    ++objectsUnlikeSheet;

                if (!format.IsLikeTail)
                    ++objectsUnlikeTail;
            }

            var cellsForSheetFormat = objectsUnlikeSheet + columnsOfTail;
            var cellsForTailFormat = objectsUnlikeTail + columnsBeforeTail;

            // The columns with an object get their cells without a limit, also when the row hides the format of the last columns.
            if (Math.Min(cellsForSheetFormat, cellsForTailFormat) <= Math.Max(MaxCellsForLastColumns, objectsUnlikeSheet))
            {
                useTailFormat = cellsForTailFormat < cellsForSheetFormat;
                if (useTailFormat)
                    AddColumnsWithoutObject(XLHelper.MinColumnNumber, tail.FirstColumn - 1, sheetFormat);
                else
                    AddColumnsWithoutObject(tail.FirstColumn, XLHelper.MaxColumnNumber, tailFormat);
            }
        }

        foreach (var (columnNumber, column) in columns)
        {
            var format = GetModifiedColumnFormat(column);
            if (!(useTailFormat ? format.IsLikeTail : format.IsLikeSheet))
                crossFormats.Add(new(columnNumber, format.Format));
        }

        return (useTailFormat ? tailFormat : sheetFormat, crossFormats);

        // Many columns can have the same format, so modify and compare it only one time.
        ModifiedColumnFormat GetModifiedColumnFormat(XLColumn column)
        {
            var originalFormat = column.FormatValue ?? worksheet.GetFormat();
            if (!modifiedFormats.TryGetValue(originalFormat, out var modifiedFormat))
            {
                var format = modifyFormat(originalFormat);
                modifiedFormat = new ModifiedColumnFormat(format, XLCellFormatValue.HaveSameLook(format, sheetFormat), XLCellFormatValue.HaveSameLook(format, tailFormat));
                modifiedFormats.Add(originalFormat, modifiedFormat);
            }

            return modifiedFormat;
        }

        void AddColumnsWithoutObject(int firstColumn, int lastColumn, XLCellFormatValue format)
        {
            for (var columnNumber = firstColumn; columnNumber <= lastColumn; ++columnNumber)
            {
                if (!columns.ContainsKey(columnNumber))
                    crossFormats.Add(new(columnNumber, format));
            }
        }
    }

    /// <summary>
    /// The largest number of cells that a style change makes in a row to keep the format of the last columns of the sheet.
    /// </summary>
    private const int MaxCellsForLastColumns = 256;

    /// <summary>
    /// The modified format of a column.
    /// </summary>
    /// <param name="Format">The modified format.</param>
    /// <param name="IsLikeSheet">Does an empty cell look the same with the modified format of the sheet?</param>
    /// <param name="IsLikeTail">Does an empty cell look the same with the modified format of the last columns?</param>
    private readonly record struct ModifiedColumnFormat(XLCellFormatValue Format, bool IsLikeSheet, bool IsLikeTail);

    /// <summary>
    /// Get the modified format. Many rows or columns can have the same format, so modify it only one time.
    /// </summary>
    private static XLCellFormatValue GetModifiedFormat(XLCellFormatValue format, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat, Dictionary<XLCellFormatValue, XLCellFormatValue> modifiedFormats)
    {
        if (!modifiedFormats.TryGetValue(format, out var modifiedFormat))
        {
            modifiedFormat = modifyFormat(format);
            modifiedFormats.Add(format, modifiedFormat);
        }

        return modifiedFormat;
    }

    private static void SetEmptyCellFormat(FormatSlice formatSlice, Point point, XLCellFormatValue format)
    {
        // A cell with a format already has the modification.
        if (formatSlice.GetFormat(point) is null)
            formatSlice.Set(point, format);
    }

    private void ModifyInsideBordersOfColumns<TProperty>(XLWorkbookStyles styles, Func<XLBorderLine, TProperty, XLBorderLine> modify, TProperty value)
    {
        // For a single column, only the top are bottom border are counted as "inside". The left and right border touch the outside.
        var setTopAndBottom = GetModifyBorderFunc(border => border with
        {
            Top = modify(border.Top, value),
            Bottom = modify(border.Bottom, value)
        }, styles);

        // For multi-column colspan, there are three different patterns:
        // Multi-column colspan - left column
        var setTopRightBottom = GetModifyBorderFunc(border => border with
        {
            Top = modify(border.Top, value),
            Right = modify(border.Right, value),
            Bottom = modify(border.Bottom, value),
        }, styles);

        // Multi-column colspan - center columns. There isn't a center column in 2-column colspan
        var setAll = GetModifyBorderFunc(border => border with
        {
            Left = modify(border.Left, value),
            Top = modify(border.Top, value),
            Right = modify(border.Right, value),
            Bottom = modify(border.Bottom, value),
        }, styles);

        // Multi-column colspan - right column
        var setLeftTopBottom = GetModifyBorderFunc(border => border with
        {
            Left = modify(border.Left, value),
            Top = modify(border.Top, value),
            Bottom = modify(border.Bottom, value),
        }, styles);

        // Set border for each colspan
        for (var i = 0; i < Columns.Length; ++i)
        {
            // Find colspan as a sequence of consecutive columns 
            var startIndex = i;
            var endIndex = i;
            while (endIndex + 1 < Columns.Length && Columns[endIndex + 1].ColumNumber == Columns[endIndex].ColumNumber + 1)
            {
                endIndex += 1;
            }

            i = endIndex;
            var colspanWidth = endIndex - startIndex + 1;
            if (colspanWidth > 1)
            {
                ModifyColumns(Columns.AsSpan(startIndex, 1), setTopRightBottom);
                ModifyColumns(Columns.AsSpan(startIndex + 1, colspanWidth - 2), setAll);
                ModifyColumns(Columns.AsSpan(endIndex, 1), setLeftTopBottom);
            }
            else
            {
                ModifyColumns(Columns.AsSpan(startIndex, 1), setTopAndBottom);
            }
        }
    }

    /// <summary>
    /// Modify the format of the columns and of their cells.
    /// </summary>
    private void ModifyColumns(ReadOnlySpan<XLColumnArea> columns, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat)
    {
        XLWorksheet? crossSheet = null;
        var crossFormats = new List<KeyValuePair<int, XLCellFormatValue>>();
        foreach (var columnArea in columns)
        {
            if (!_workbook.TryGetWorksheet(columnArea.Name, out XLWorksheet? worksheet))
                continue;

            // A used cell without a format has the format of its row or column, so modify the cells before the column.
            var column = worksheet.Column(columnArea.ColumNumber);
            ApplyToUsed(columnArea.Area.Area, modifyFormat, worksheet);

            // The format of a row hides the new format of the column.
            if (crossSheet != worksheet)
            {
                crossSheet = worksheet;
                crossFormats = GetRowCrossFormats(worksheet, modifyFormat);
            }

            var formatSlice = worksheet.Internals.CellsCollection.FormatSlice;
            foreach (var (rowNumber, format) in crossFormats)
                SetEmptyCellFormat(formatSlice, new Point(rowNumber, columnArea.ColumNumber), format);

            ApplyColRowFormat(column, modifyFormat, worksheet);
        }
    }

    /// <summary>
    /// Get the modified formats of the empty cells that a modified column has in the rows with a format.
    /// </summary>
    private static List<KeyValuePair<int, XLCellFormatValue>> GetRowCrossFormats(XLWorksheet worksheet, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat)
    {
        var modifiedFormats = new Dictionary<XLCellFormatValue, XLCellFormatValue>(ReferenceEqualityComparer<XLCellFormatValue>.Instance);
        var crossFormats = new List<KeyValuePair<int, XLCellFormatValue>>();
        foreach (var (rowNumber, row) in worksheet.Internals.RowsCollection)
        {
            if (row.FormatValue is not { } rowFormat)
                continue;

            var format = GetModifiedFormat(rowFormat, modifyFormat, modifiedFormats);
            if (!XLCellFormatValue.AreSame(format, rowFormat))
                crossFormats.Add(new(rowNumber, format));
        }

        return crossFormats;
    }

    private void Modify(Func<XLCellFormatValue, XLCellFormatValue> modifyFormat)
    {
        var styles = _workbook.Styles;
        if (DefaultFormat)
        {
            styles.DefaultCellFormat = modifyFormat(styles.DefaultCellFormat);
            foreach (var worksheet in _workbook.WorksheetsInternal)
            {
                ApplyToWorksheet(worksheet, modifyFormat, styles);
            }
        }

        foreach (var sheetName in Worksheets)
        {
            if (!_workbook.TryGetWorksheet(sheetName, out XLWorksheet? worksheet))
                continue;

            ApplyToWorksheet(worksheet, modifyFormat, styles);
        }

        ModifyColumns(Columns, modifyFormat);
        ModifyRows(Rows, modifyFormat);

        foreach (var (sheetName, area) in Areas)
        {
            if (!_workbook.TryGetWorksheet(sheetName, out XLWorksheet? worksheet))
                continue;

            ApplyToAll(area, modifyFormat, worksheet);
        }
    }

    private static void ApplyToWorksheet(XLWorksheet worksheet, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat, XLWorkbookStyles styles)
    {
        var originalFormat = worksheet.FormatValue ?? styles.DefaultCellFormat;
        var modifiedFormat = modifyFormat(originalFormat);
        worksheet.FormatValue = modifiedFormat;

        var columns = worksheet.Internals.ColumnsCollection.Values;
        foreach (var column in columns)
            ApplyColRowFormat(column, modifyFormat, worksheet);

        if (worksheet.Internals.ColumnsCollection.Tail is { } columnTail)
            ApplyColRowFormat(columnTail, modifyFormat, worksheet);

        var rows = worksheet.Internals.RowsCollection.Values;
        foreach (var row in rows)
        {
            // The empty cells of a row without a format have the format of their column. A format of the row would hide it.
            if (row.FormatValue is not null)
                ApplyColRowFormat(row, modifyFormat, worksheet);
        }

        ApplyToUsed(Area.Full, modifyFormat, worksheet);
    }

    private static void ApplyColRowFormat(IXLFormatContainer rowOrCol, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat, XLWorksheet worksheet)
    {
        if (rowOrCol.FormatValue is not { } originalFormat)
            originalFormat = worksheet.FormatValue ?? worksheet.Workbook.Styles.DefaultCellFormat;

        rowOrCol.FormatValue = modifyFormat(originalFormat);
    }

    private static void ApplyToUsed(Area area, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat, XLWorksheet worksheet)
    {
        var formatResolver = new FormatResolver(worksheet);
        var cellsCollection = worksheet.Internals.CellsCollection;
        cellsCollection.ApplyFormatOnUsed(area, modifyFormat, formatResolver.Resolve);
    }

    private static void ApplyToAll(Area area, Func<XLCellFormatValue, XLCellFormatValue> modifyFormat, XLWorksheet worksheet)
    {
        var formatResolver = new FormatResolver(worksheet);
        var cellsCollection = worksheet.Internals.CellsCollection;
        cellsCollection.ApplyFormatOnAll(area, modifyFormat, formatResolver.Resolve);
    }

    /// <summary>
    /// A format value resolution hierarchy for a range API object. Each range API type needs
    /// to set proper fallbacks through ctor.
    /// </summary>
    private readonly record struct Hierarchy
    {
        private readonly XLWorkbook _workbook;
        private readonly string? _sheetName;
        private readonly int? _columnNumber;
        private readonly int? _rowNumber;
        private readonly Point? _point;

        public Hierarchy(XLWorkbook workbook, string? sheetName, int? columnNumber, int? rowNumber, Point? point)
        {
            _workbook = workbook;
            _sheetName = sheetName;
            _columnNumber = columnNumber;
            _rowNumber = rowNumber;
            _point = point;
        }

        private XLCellFormatValue DefaultFormat => _workbook.Styles.DefaultCellFormat;

        internal XLCellFormatValue Resolve()
        {
            // A hierarchy without a sheet name is for the workbook.
            if (_sheetName is null)
                return DefaultFormat;

            // First, make sure the sheet exists
            if (!_workbook.TryGetWorksheet(_sheetName, out XLWorksheet? sheet))
                return DefaultFormat;

            if (_point is { } point)
            {
                var formatSlice = sheet.Internals.CellsCollection.FormatSlice;
                var cellFormat = formatSlice.GetFormat(point);
                if (cellFormat is not null)
                    return cellFormat;
            }

            if (_rowNumber is { } rowNumber)
            {
                var rowsCollection = sheet.Internals.RowsCollection;
                if (rowsCollection.TryGetValue(rowNumber, out var row) &&
                    row.FormatValue is { } rowFormat)
                {
                    return rowFormat;
                }
            }

            if (_columnNumber is { } columnNumber &&
                sheet.Internals.ColumnsCollection.GetFormat(columnNumber) is { } columnFormat)
            {
                return columnFormat;
            }

            if (sheet.FormatValue is { } sheetFormat)
                return sheetFormat;

            return DefaultFormat;
        }
    }
}
