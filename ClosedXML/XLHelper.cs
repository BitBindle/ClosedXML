using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace ClosedXML.Excel
{
    /// <summary>
    /// 	Common methods
    /// </summary>
    public static partial class XLHelper
    {
        public const int MinRowNumber = 1;
        public const int MinColumnNumber = 1;
        public const int MaxRowNumber = 1048576;
        public const int MaxColumnNumber = 16384;
        public const String MaxColumnLetter = "XFD";
        public const string LastSheetAddress = "XFD1048576";
        public const Double Epsilon = 1e-10;

        internal const string RefError = "#REF!";

        /// <summary>
        /// Maximum number of code units that can be stored in a cell.
        /// </summary>
        internal const int CellTextLimit = 32767;

        /// <summary>
        /// The maximum outline level of a row or a column.
        /// </summary>
        internal const int MaxOutlineLevel = 7;

        /// <summary>
        /// 1900 calendar serial date upper limit (exclusive).
        /// </summary>
        internal const int Calendar1900UpperLimit = 2958466;

        /// <summary>
        /// 1904 calendar serial date upper limit (exclusive).
        /// </summary>
        internal const int Calendar1904UpperLimit = 2957004;

        /// <summary>
        /// The serial date of 1904-01-01 in the 1900 calendar. It is the serial date 0 of the 1904 calendar.
        /// </summary>
        internal const int Calendar1904Offset = 1462;

        /// <summary>
        /// The first day of the 1904 calendar. It has the serial date 0.
        /// </summary>
        internal static readonly DateTime Calendar1904Epoch = new(1904, 1, 1);

        public static Encoding NoBomUTF8 = new UTF8Encoding(false);

        public static String LastCell { get { return $"{MaxColumnLetter}{MaxRowNumber}"; } }

        internal static readonly NumberStyles NumberStyle = NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite | NumberStyles.AllowExponent;
        internal static readonly CultureInfo ParseCulture = CultureInfo.InvariantCulture;

        /// <summary>
        /// Comparer used to compare sheet names.
        /// </summary>
        internal static readonly StringComparer SheetComparer = StringComparer.OrdinalIgnoreCase;

        /// <summary>
        /// Compare a sheet name in a span with a sheet name. It uses the rules of <see cref="SheetComparer"/>.
        /// </summary>
        internal static bool SheetNameEquals(ReadOnlySpan<char> sheetName, string otherSheetName)
        {
            return ((IAlternateEqualityComparer<ReadOnlySpan<char>, string?>)SheetComparer).Equals(sheetName, otherSheetName);
        }

        /// <summary>
        /// Comparer used to compare defined names.
        /// </summary>
        internal static readonly StringComparer NameComparer = StringComparer.OrdinalIgnoreCase;

        /// <summary>
        /// Comparer of function names.
        /// </summary>
        internal static readonly StringComparer FunctionComparer = StringComparer.OrdinalIgnoreCase;

        [GeneratedRegex(@"^(r(((-\d)?\d*)|\[(-\d)?\d*\]))?(c(((-\d)?\d*)|\[(-\d)?\d*\]))?$", RegexOptions.IgnoreCase)]
        internal static partial Regex RCSimpleRegex { get; }

        [GeneratedRegex(
            @"\A"
            + @"(?<Reference>" // Start Group to pick
            + @"(?<Sheet>" // Start Sheet Name, optional
            + @"("
            + @"\'([^\[\]\*/\\\?:\']+|\'\')\'"
            // Sheet name with special characters, surrounding apostrophes are required
            + @"|"
            + @"\'?\w+\'?" // Sheet name with letters and numbers, surrounding apostrophes are optional
            + @")"
            + @"!)?" // End Sheet Name, optional
            + @"(?<Range>" // Start range
            + @"\$?[a-zA-Z]{1,3}\$?\d{1,7}" // A1 Address 1
            + @"(?<RangeEnd>:\$?[a-zA-Z]{1,3}\$?\d{1,7})?" // A1 Address 2, optional
            + @"|"
            + @"(?<ColumnNumbers>\$?\d{1,7}:\$?\d{1,7})" // 1:1
            + @"|"
            + @"(?<ColumnLetters>\$?[a-zA-Z]{1,3}:\$?[a-zA-Z]{1,3})" // A:A
            + @")" // End Range
            + @")" // End Group to pick
            + @"\Z")]
        internal static partial Regex A1SimpleRegex { get; }

        [GeneratedRegex(@"^('?(?<Sheet>[^'!]+)'?!(?<Range>.+))|((?<Table>[^\[]+)\[(?<Column>[^\]]+)\])$",
                        RegexOptions.CultureInvariant | RegexOptions.ExplicitCapture)]
        internal static partial Regex NamedRangeReferenceRegex { get; }

        /// <summary>
        /// The column letters of each column. The method <see cref="GetColumnLetterFromNumber"/>
        /// makes an entry at the first use.
        /// </summary>
        private static readonly string?[] allLetters = new string?[MaxColumnNumber];

        /// <summary>
        /// Gets the column number of a given column letter. The letters are ASCII letters in upper
        /// or lower case.
        /// </summary>
        /// <param name="columnLetter"> The column letter to translate into a column number. </param>
        public static int GetColumnNumberFromLetter(string columnLetter)
        {
            if (string.IsNullOrEmpty(columnLetter)) throw new ArgumentNullException("columnLetter");

            return GetColumnNumberFromLetter(columnLetter.AsSpan());
        }

        /// <summary>
        /// Gets the column number of the column letters. The letters are ASCII letters in upper or
        /// lower case. The text can also be a column number.
        /// </summary>
        internal static int GetColumnNumberFromLetter(ReadOnlySpan<char> columnLetter)
        {
            if (columnLetter.IsEmpty) throw new ArgumentNullException("columnLetter");

            //Extra check because we allow users to pass row col positions in as strings
            if (columnLetter[0] <= '9')
            {
                return Int32.Parse(columnLetter, XLHelper.NumberStyle, XLHelper.ParseCulture);
            }

            if (columnLetter.Length <= 3)
            {
                var columnNumber = 0;
                foreach (var c in columnLetter)
                {
                    // The bit 0x20 changes an ASCII upper case letter to lower case.
                    var lowerCase = c | 0x20;
                    if (lowerCase is < 'a' or > 'z')
                    {
                        columnNumber = 0;
                        break;
                    }

                    columnNumber = columnNumber * 26 + lowerCase - 'a' + 1;
                }

                if (columnNumber is >= MinColumnNumber and <= MaxColumnNumber)
                    return columnNumber;
            }

            throw new ArgumentOutOfRangeException(columnLetter.ToString() + " is not recognized as a column letter");
        }

        /// <summary>
        /// Gets the column letter of a given column number.
        /// </summary>
        /// <param name="columnNumber">The column number to translate into a column letter.</param>
        /// <param name="trimToAllowed">if set to <c>true</c> the column letter will be restricted to the allowed range.</param>
        public static string GetColumnLetterFromNumber(int columnNumber, bool trimToAllowed = false)
        {
            if (trimToAllowed) columnNumber = TrimColumnNumber(columnNumber);

            if (columnNumber <= 0 || columnNumber > allLetters.Length)
                throw new ArgumentOutOfRangeException(nameof(columnNumber));

            // Adjust for start on column 1
            return allLetters[columnNumber - 1] ??= CreateColumnLetter(columnNumber);

            static string CreateColumnLetter(int columnNumber)
            {
                Span<char> letters = stackalloc char[3];
                var start = letters.Length;
                while (columnNumber > 0)
                {
                    columnNumber--;
                    letters[--start] = (char)('A' + columnNumber % 26);
                    columnNumber /= 26;
                }

                return new string(letters[start..]);
            }
        }

        internal static int TrimColumnNumber(int columnNumber)
        {
            return Math.Max(XLHelper.MinColumnNumber, Math.Min(XLHelper.MaxColumnNumber, columnNumber));
        }

        internal static int TrimRowNumber(int rowNumber)
        {
            return Math.Max(XLHelper.MinRowNumber, Math.Min(XLHelper.MaxRowNumber, rowNumber));
        }

        public static bool IsValidColumn(string column)
        {
            if (String.IsNullOrWhiteSpace(column))
                return false;

            return IsValidColumn(column.AsSpan());
        }

        private static bool IsValidColumn(ReadOnlySpan<char> column)
        {
            var length = column.Length;
            if (length is 0 or > 3)
                return false;

            Span<char> theColumn = stackalloc char[3];
            column.ToUpperInvariant(theColumn);

            var isValid = theColumn[0] >= 'A' && theColumn[0] <= 'Z';
            if (length == 1)
                return isValid;

            if (length == 2)
                return isValid && theColumn[1] >= 'A' && theColumn[1] <= 'Z';

            if (theColumn[0] >= 'A' && theColumn[0] < 'X')
                return theColumn[1] >= 'A' && theColumn[1] <= 'Z'
                       && theColumn[2] >= 'A' && theColumn[2] <= 'Z';

            if (theColumn[0] != 'X') return false;

            if (theColumn[1] < 'F')
                return theColumn[2] >= 'A' && theColumn[2] <= 'Z';

            if (theColumn[1] != 'F') return false;

            return theColumn[2] >= 'A' && theColumn[2] <= 'D';
        }

        public static bool IsValidRow(string rowString)
        {
            return IsValidRow(rowString.AsSpan());
        }

        private static bool IsValidRow(ReadOnlySpan<char> rowString)
        {
            if (Int32.TryParse(rowString, NumberStyles.Integer, CultureInfo.CurrentCulture, out int row))
                return row > 0 && row <= MaxRowNumber;
            return false;
        }

        public static bool IsValidA1Address([NotNullWhen(true)] string? address)
        {
            if (String.IsNullOrWhiteSpace(address))
                return false;

            return IsValidA1Address(address.AsSpan());
        }

        /// <summary>
        /// Check that the text is an A1 address, for example <c>B5</c> or <c>$B$5</c>. The method
        /// ignores each <c>$</c> in the text.
        /// </summary>
        internal static bool IsValidA1Address(ReadOnlySpan<char> address)
        {
            if (address.Contains('$'))
            {
                // A valid address is short. The method copies a long text to the heap.
                var buffer = address.Length <= 32 ? stackalloc char[address.Length] : new char[address.Length];
                var length = 0;
                foreach (var c in address)
                {
                    if (c != '$')
                        buffer[length++] = c;
                }

                return IsValidA1AddressWithoutDollars(buffer[..length]);
            }

            return IsValidA1AddressWithoutDollars(address);
        }

        private static bool IsValidA1AddressWithoutDollars(ReadOnlySpan<char> address)
        {
            var rowPos = address.IndexOfAnyInRange('0', '9');
            return
                rowPos >= 0
                && IsValidRow(address[rowPos..])
                && IsValidColumn(address[..rowPos]);
        }

        public static bool IsValidRCAddress([NotNullWhen(true)] string? address)
        {
            if (String.IsNullOrWhiteSpace(address))
                return false;

            return RCSimpleRegex.IsMatch(address);
        }

        public static Boolean IsValidRangeAddress(String rangeAddress)
        {
            if (String.IsNullOrWhiteSpace(rangeAddress))
                return false;

            if (!A1SimpleRegex.IsMatch(rangeAddress))
                return false;

            // The pattern does not check the limits of a sheet. A text after the last column, for example YTD2024, is a name.
            var area = rangeAddress.AsSpan()[(rangeAddress.LastIndexOf('!') + 1)..];
            foreach (var part in area.Split(':'))
            {
                if (!IsInSheet(area[part].TrimStart('$')))
                    return false;
            }

            return true;

            static bool IsInSheet(ReadOnlySpan<char> address)
            {
                if (!address.ContainsAnyInRange('0', '9'))
                    return IsValidColumn(address);

                return char.IsAsciiDigit(address[0]) ? IsValidRow(address) : IsValidA1Address(address);
            }
        }

        public static Boolean IsValidRangeAddress(IXLRangeAddress rangeAddress)
        {
            return rangeAddress.IsValid
                   && rangeAddress.FirstAddress.RowNumber >= 1 && rangeAddress.LastAddress.RowNumber <= MaxRowNumber
                   && rangeAddress.FirstAddress.ColumnNumber >= 1 && rangeAddress.LastAddress.ColumnNumber <= MaxColumnNumber
                   && rangeAddress.FirstAddress.RowNumber <= rangeAddress.LastAddress.RowNumber
                   && rangeAddress.FirstAddress.ColumnNumber <= rangeAddress.LastAddress.ColumnNumber;
        }

        public static int GetColumnNumberFromAddress(string cellAddressString)
        {
            var rowPos = 0;
            while (cellAddressString[rowPos] > '9')
                rowPos++;

            return GetColumnNumberFromLetter(cellAddressString.Substring(0, rowPos));
        }

        internal static string[] SplitRange(string range)
        {
            return range.Contains('-') ? range.Replace('-', ':').Split(':') : range.Split(':');
        }

        /// <param name="insertFunc">The method that inserts the rows.</param>
        /// <param name="tableRange">The data rows of the table.</param>
        /// <param name="oldRow">The range that gets the new rows above it or below it.</param>
        /// <param name="firstNewRow">The first new row.</param>
        /// <param name="numberOfRows">The number of new rows.</param>
        /// <param name="expandTable">Do the new rows below the last row become rows of the table?</param>
        internal static IXLTableRows InsertRowsWithoutEvents(Func<int, bool, IXLRangeRows> insertFunc,
                                                             XLTableRange tableRange, XLRangeAddress oldRow,
                                                             Int32 firstNewRow, Int32 numberOfRows,
                                                             Boolean expandTable)
        {
            var ws = tableRange.Worksheet;
            var table = tableRange.Table;
            var firstAddress = table.RangeAddress.FirstAddress;
            var oldArea = table.RangeAddress.IsValid ? table.Area : (Area?)null;
            var rows = new XLTableRows(ws);
            using var filterChange = ws.BeginFilterChange();

            // The table gets the new rows after the insert, so the check of the insert does not know the new area of the table. The
            // caller can also hold a row that has fewer columns than the table.
            var isInTable = oldRow.IsValid && oldArea is { } oldTable && firstNewRow >= oldTable.TopRow + (table.ShowHeaderRow ? 1 : 0) &&
                            firstNewRow <= oldTable.BottomRow + 1 && oldRow.FirstAddress.ColumnNumber <= oldTable.RightColumn &&
                            oldRow.LastAddress.ColumnNumber >= oldTable.LeftColumn;

            // An insert above the first row of a table without a header row expands the table, also if the table has a totals row.
            var isAboveTable = !table.ShowHeaderRow && oldArea is { } tableArea && firstNewRow == tableArea.TopRow &&
                               oldRow.FirstAddress.ColumnNumber <= tableArea.LeftColumn && oldRow.LastAddress.ColumnNumber >= tableArea.RightColumn;
            if ((expandTable || isAboveTable) && isInTable && numberOfRows > 0 && numberOfRows <= MaxRowNumber - firstNewRow + 1)
                table.ThrowIfNewRowsOverlap(firstNewRow, numberOfRows, oldRow.FirstAddress.ColumnNumber, oldRow.LastAddress.ColumnNumber);

            var inserted = insertFunc(numberOfRows, false);
            inserted.ForEach(r => rows.Add(new XLTableRow(tableRange, (XLRangeRow)r)));

            // The insert can move all rows of the table out of the sheet.
            if (oldArea is not { } area || !table.RangeAddress.IsValid)
                return rows;

            // The caller can hold a row that was in the table before the table moved. The new rows are then not rows of the table.
            var newRow = Area.FromRangeAddress(inserted.First().RangeAddress);
            var firstDataRow = area.TopRow + (table.ShowHeaderRow ? 1 : 0);
            if (newRow.TopRow < firstDataRow || newRow.TopRow > area.BottomRow + 1 || newRow.RightColumn < area.LeftColumn || newRow.LeftColumn > area.RightColumn)
                return rows;

            // An insert above the first row moves a table without a header row. The new rows are also rows of the table.
            if (table.RangeAddress.FirstAddress.RowNumber > firstAddress.RowNumber)
                table.ExpandToFirstCell(firstAddress);

            // An insert between the rows of the table already expands the table.
            var missingRows = area.Height + numberOfRows - table.RowCount();
            if (expandTable && missingRows > 0)
                table.ExpandTableRows(missingRows);

            table.InvalidateFieldColumns();
            return rows;
        }

        [GeneratedRegex(
      @"(?<=\W)(?<one>\$?[a-zA-Z]{1,3}\$?\d{1,7})(?=\W)" // A1
    + @"|(?<=\W)(?<two>\$?\d{1,7}:\$?\d{1,7})(?=\W)" // 1:1
    + @"|(?<=\W)(?<three>\$?[a-zA-Z]{1,3}:\$?[a-zA-Z]{1,3})(?=\W)")] // A:A
        private static partial Regex A1RegexRelative { get; }

        private static string Evaluator(Match match, Int32 row, String column)
        {
            if (match.Groups["one"].Success)
            {
                var split = match.Groups["one"].Value.Split('$');
                if (split.Length == 1) return column + row; // A1
                if (split.Length == 3) return match.Groups["one"].Value; // $A$1
                var a = XLAddress.Create(match.Groups["one"].Value);
                if (split[0].Length == 0) return "$" + a.ColumnLetter + row; // $A1
                return column + "$" + a.RowNumber;
            }

            if (match.Groups["two"].Success)
                return ReplaceGroup(match.Groups["two"].Value, row.ToString());

            return ReplaceGroup(match.Groups["three"].Value, column);
        }

        private static String ReplaceGroup(String value, String item)
        {
            var split = value.Split(':');
            String ret1 = split[0].StartsWith("$") ? split[0] : item;
            String ret2 = split[1].StartsWith("$") ? split[1] : item;
            return ret1 + ":" + ret2;
        }

        internal static String ReplaceRelative(String value, Int32 row, String column)
        {
            var oldValue = ">" + value + "<";
            var newVal = A1RegexRelative.Replace(oldValue, m => Evaluator(m, row, column));
            return newVal.Substring(1, newVal.Length - 2);
        }

        public static Boolean AreEqual(Double d1, Double d2)
        {
            return Math.Abs(d1 - d2) < Epsilon;
        }

        public static DateTime GetDate(Object v)
        {
            // handle dates
            if (v is DateTime)
            {
                return (DateTime)v;
            }

            // handle doubles
            if (v is double && ((double)v).IsValidOADateNumber())
            {
                return DateTime.FromOADate((double)v);
            }

            // handle everything else
            return (DateTime)Convert.ChangeType(v, typeof(DateTime));
        }

        /// <summary>
        /// Can <see cref="DateTime.FromOADate"/> convert the number? The method rounds to milliseconds, so it throws for a number
        /// that is less than half a millisecond before the year 10000.
        /// </summary>
        internal static bool IsValidOADateNumber(this double d)
        {
            const double msPerDay = 24 * 60 * 60 * 1000;
            return d > -657435 && d * msPerDay + 0.5 < 2958466 * msPerDay;
        }

        /// <summary>
        /// Convert a serial date of the 1904 calendar. As <see cref="DateTime.FromOADate"/>, the method rounds to milliseconds.
        /// </summary>
        /// <returns><c>false</c>, if a <see cref="DateTime"/> can't have the date.</returns>
        internal static bool TryGetDate1904(double serialDate, out DateTime date)
        {
            // An OLE Automation date starts at 0100-01-01. The time of a negative serial date goes forward here. But
            // IsValidOADateNumber also accepts the numbers of the first day with a time that goes backward.
            const int firstDay = -657434;
            var serialDate1900 = serialDate + Calendar1904Offset;
            if (serialDate1900 < firstDay || !serialDate1900.IsValidOADateNumber())
            {
                date = default;
                return false;
            }

            // FromOADate also subtracts the time from the day of a negative number, so convert only the part of the day.
            var day = Math.Floor(serialDate);
            date = Calendar1904Epoch.AddDays(day) + (DateTime.FromOADate(serialDate - day) - DateTime.FromOADate(0));
            return true;
        }

        /// <summary>
        /// <para>
        /// An alternative to <see cref="TimeSpan.FromDays(double)"/>. In NetFx, it returned a value
        /// rounded to milliseconds. In .Net Core 3.0 the behavior has changed and conversion doesn't
        /// round at all (=precision down to ticks). To avoid problems with a different behavior on
        /// NetFx and Core (saving value 1:12:30 on NetFx machine could become 1:12:29.999999 on Core
        /// one machine), we use instead this method for both runtimes (behaves as on Core).
        /// </para>
        /// <para>
        /// TimeSpan has a resolution of 0.1 us (1.15e-12 as a serial date). ~12 digits of precision
        /// are needed to accurately represent one day as a serial date time in that resolution. Double
        /// has ~15 digits of precision, so it should be able to represent up to ~100 days in a ticks
        /// precision.
        /// </para>
        /// </summary>
        internal static TimeSpan GetTimeSpan(double totalDays)
        {
            if (!TryGetTimeSpan(totalDays, out var timeSpan))
                throw new OverflowException("The serial date time value is too large to be represented in a TimeSpan.");

            return timeSpan;
        }

        internal static bool TryGetTimeSpan(double totalDays, out TimeSpan timeSpan)
        {
            var ticks = Math.Round(totalDays * TimeSpan.TicksPerDay, MidpointRounding.AwayFromZero);

            // The double value of long.MaxValue is 2^63, and 2^63 is too large for long.
            var isInRange = ticks is >= long.MinValue and < long.MaxValue;
            timeSpan = isInRange ? TimeSpan.FromTicks((long)ticks) : default;
            return isInRange;
        }

        internal static Boolean ValidateName(String objectType, String newName, String oldName, IEnumerable<String> existingNames, out String message)
        {
            if (!ValidateName(objectType, newName, out message))
                return false;

            // Table names are case insensitive
            if (!string.Equals(oldName, newName, StringComparison.OrdinalIgnoreCase)
                && existingNames.Contains(newName, StringComparer.OrdinalIgnoreCase))
            {
                message = $"There is already a {objectType} named '{newName}'";
                return false;
            }

            return true;
        }

        internal static Boolean ValidateName(String objectType, String newName, out String message)
        {
            message = "";
            if (String.IsNullOrWhiteSpace(newName))
            {
                message = $"The {objectType} name '{newName}' is invalid";
                return false;
            }

            var allowedFirstCharacters = new[] { '_', '\\' };
            if (!allowedFirstCharacters.Contains(newName[0]) && !char.IsLetter(newName[0]))
            {
                message = $"The {objectType} name '{newName}' does not begin with a letter, an underscore or a backslash.";
                return false;
            }

            if (newName.Length > 255)
            {
                message = $"The {objectType} name is more than 255 characters";
                return false;
            }

            if (new[] { 'C', 'R' }.Any(c => newName.ToUpperInvariant().Equals(c.ToString())))
            {
                message = $"The {objectType} name '{newName}' is invalid";
                return false;
            }

            return true;
        }

        internal static double PixelsToPoints(double pixels, double dpi) => pixels * 72d / dpi;

        internal static double PointsToPixels(double points, double dpi) => points * dpi / 72d;

        /// <summary>
        /// Convert size in pixels to a size in NoC (number of characters).
        /// </summary>
        /// <param name="px">Size in pixels.</param>
        /// <param name="mdw">Size of maximum digit width in pixels.</param>
        /// <returns>Size in NoC.</returns>
        internal static double PixelToNoC(int px, int mdw)
        {
            // Pixel padding. Each side should have 2px for Calibri at 11pt plus 1 pixel for the grid line.
            var pp = 2 * (int)Math.Ceiling(mdw / 4.0) + 1;

            // NoC scales linearly with MDW, if size is at least 1 char (+padding)
            if (px >= (mdw + pp))
                return (px - pp) / (double)mdw;

            // smaller sizes are scaled to the 1 NoC size
            return px / (double)(mdw + pp);
        }

        /// <summary>
        /// Convert size in NoC to size in pixels.
        /// </summary>
        /// <param name="noc">Size in number of characters.</param>
        /// <param name="mdw">Maximum digit width in pixels.</param>
        /// <returns>Size in pixels (not rounded).</returns>
        internal static double NoCToPixels(double noc, int mdw)
        {
            var pp = 2 * (int)Math.Ceiling(mdw / 4.0) + 1;
            if (noc < 1)
                return noc * (mdw + pp);

            return noc * mdw + pp;
        }

        /// <summary>
        /// Convert size in number of characters to pixels.
        /// </summary>
        /// <param name="noc">Width</param>
        /// <param name="font">Font used to determine mdw.</param>
        /// <param name="workbook">Workbook for dpi and graphic engine.</param>
        /// <returns>Width in pixels.</returns>
        internal static int NoCToPixels(double noc, IXLFont font, XLWorkbook workbook)
        {
            var mdw = workbook.GraphicEngine.GetMaxDigitWidth(font, workbook.DpiX).RoundToInt();
            return NoCToPixels(noc, mdw).RoundToInt();
        }

        /// <summary>
        /// Convert width to pixels.
        /// </summary>
        /// <param name="width">Width from the source file, not NoC that is displayed in Excel as a width.</param>
        /// <param name="mdw"></param>
        /// <returns>Number of pixels.</returns>
        internal static int WidthToPixels(double width, int mdw)
        {
            return (width * mdw).RoundToInt();
        }

        internal static double PixelsToWidth(double width, int mdw)
        {
            return Math.Truncate(width * mdw * 256) / 256d;
        }

        /// <summary>
        /// Convert width (as a multiple of MDWs) into a NoCs (number displayed in Excel).
        /// </summary>
        /// <param name="width">Width in MDWs to convert.</param>
        /// <param name="workbook">Workbook that determines MDW.</param>
        /// <returns>Width as a number of NoC.</returns>
        internal static double ConvertWidthToNoC(double width, XLWorkbook workbook)
        {
            var mdw = workbook.MaxDigitWidth;
            var pixelsWidth = WidthToPixels(width, mdw);
            var columnWidth = PixelToNoC(pixelsWidth, mdw);
            return columnWidth;
        }

        /// <summary>
        /// Convert degrees to radians.
        /// </summary>
        internal static double DegToRad(double angle) => Math.PI * angle / 180.0;

        /// <summary>
        /// Calculate expected column width as a number displayed in the column in Excel from
        /// number of characters that should fit into the width and the MDW of the workbook.
        /// </summary>
        internal static double CalculateColumnWidth(double charWidth, XLWorkbook workbook)
        {
            // Convert width as a number of characters and translate it into a given number of pixels.
            int mdw = workbook.MaxDigitWidth;
            int defaultColWidthPx = NoCToPixels(charWidth, mdw).RoundToInt();

            // Excel then rounds this number up to the nearest multiple of 8 pixels, so that
            // scrolling across columns and rows is faster.
            int roundUpToMultiple = defaultColWidthPx + (8 - defaultColWidthPx % 8);

            // and last convert the width in pixels to width displayed in Excel. Shouldn't round the number, because
            // it causes inconsistency with conversion to other units, but other places in ClosedXML do = keep for now.
            double defaultColumnWidth = PixelToNoC(roundUpToMultiple, mdw).Round(2);
            return defaultColumnWidth;
        }
    }
}
