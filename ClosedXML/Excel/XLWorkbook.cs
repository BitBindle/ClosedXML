using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.IO;
using ClosedXML.Graphics;
using ClosedXML.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading;
using System.Threading.Tasks;
using static ClosedXML.Excel.XLProtectionAlgorithm;

namespace ClosedXML.Excel
{
    public enum XLCalculateMode
    {
        Auto,
        AutoNoTable,
        Manual,
        Default
    };

    public enum XLReferenceStyle
    {
        R1C1,
        A1,
        Default
    };

    public enum XLCellSetValueBehavior
    {
        /// <summary>
        ///   Analyze input string and convert value. For avoid analyzing use escape symbol '
        /// </summary>
        Smart = 0,

        /// <summary>
        ///   Direct set value. If value has unsupported type - value will be stored as string returned by <see
        ///    cref = "object.ToString()" />
        /// </summary>
        Simple = 1,
    }

    public sealed partial class XLWorkbook : IXLWorkbook
    {
        private bool _disposed;

        #region Static

        public static Double DefaultRowHeight { get; private set; }
        public static Double DefaultColumnWidth { get; private set; }

        public static IXLPageSetup DefaultPageOptions
        {
            get
            {
                var defaultPageOptions = new XLPageSetup(null, null)
                {
                    PageOrientation = XLPageOrientation.Default,
                    Scale = 100,
                    PaperSize = XLPaperSize.LetterPaper,
                    Margins = new XLMargins
                    {
                        Top = 0.75,
                        Bottom = 0.5,
                        Left = 0.75,
                        Right = 0.75,
                        Header = 0.5,
                        Footer = 0.75
                    },
                    ScaleHFWithDocument = true,
                    AlignHFWithMargins = true,
                    PrintErrorValue = XLPrintErrorValues.Displayed,
                    ShowComments = XLShowCommentsValues.None
                };
                return defaultPageOptions;
            }
        }

        public static IXLOutline DefaultOutline
        {
            get
            {
                return new XLOutline(null)
                {
                    SummaryHLocation = XLOutlineSummaryHLocation.Right,
                    SummaryVLocation = XLOutlineSummaryVLocation.Bottom
                };
            }
        }

        /// <summary>
        ///   Behavior for <see cref = "IXLCell.set_Value" />
        /// </summary>
        public static XLCellSetValueBehavior CellSetValueBehavior { get; set; }

        /// <summary>
        /// Create a new workbook with the content of a file. The workbook does not have the sheets of the file that are
        /// not worksheets, for example chart sheets. If all worksheets are hidden, the first one becomes visible.
        /// </summary>
        /// <param name="path">The path of the file. A save does not change the file.</param>
        public static XLWorkbook OpenFromTemplate(String path)
        {
            return new XLWorkbook(path, asTemplate: true);
        }

        #endregion Static

        internal readonly List<UnsupportedSheet> UnsupportedSheets = [];

        /// <summary>
        /// The values of different workbooks. The first book has the number 1 in a formula. An item is <c>null</c>, if the link has no
        /// file of a workbook, for example a DDE link.
        /// </summary>
        internal readonly List<XLExternalBook?> ExternalBooks = [];

        /// <summary>
        /// The links to data of a different program. The key is the number of the link in a formula.
        /// </summary>
        internal readonly Dictionary<int, XLProgramLink> ProgramLinks = [];

        /// <summary>
        /// The numbers of the external books that a copy of formulas took from a different workbook.
        /// </summary>
        private readonly ConditionalWeakTable<XLExternalBook, CopiedExternalBook> _copiedExternalBooks = [];

        /// <summary>
        /// Is the workbook a part of a <see cref="XLExternalBook"/>?
        /// </summary>
        internal bool IsExternalBook { get; init; }

        internal XLDrawingReferences DrawingReferences { get; } = new();

        private readonly IXLGraphicEngine? _graphicEngine;

        private double _columnWidth;

        /// <summary>
        /// The engine that measures text and reads pictures.
        /// </summary>
        /// <exception cref="NotSupportedException">The load options give no engine, and the application turned off
        /// the default engine.</exception>
        internal IXLGraphicEngine GraphicEngine => _graphicEngine ?? throw DefaultGraphicEngine.CreateNotSupportedException();

        internal double DpiX { get; }

        internal double DpiY { get; }

        /// <summary>
        /// The width of the widest digit in pixels. The width of a column is a multiple of it. The digit has the font of
        /// the <em>Normal</em> style. The style of the workbook doesn't change this font.
        /// </summary>
        internal int MaxDigitWidth => GraphicEngine.GetMaxDigitWidth(Styles.NormalFont.ToFontBase(), DpiX).RoundToInt();

        /// <inheritdoc cref="LoadOptions.StrictAttributeParsing"/>
        internal bool StrictAttributeParsing { get; }

        /// <inheritdoc cref="LoadOptions.CalculationNameFilter"/>
        internal Func<string?, string, bool>? CalculationNameFilter { get; }

        /// <inheritdoc cref="LoadOptions.WrongArgumentCountAsErrorValue"/>
        internal bool WrongArgumentCountAsErrorValue { get; }

        internal CancellationToken CancellationToken { get; }

        internal long MaxCalculationMemoryBytes { get; }

        /// <summary>
        /// The clock of the formula calculation.
        /// </summary>
        internal TimeProvider TimeProvider { get; }

        /// <summary>
        /// The largest <see cref="XLTable.Id"/> that a table of the workbook has or had.
        /// </summary>
        internal UInt32 MaxTableId { get; set; }

        internal XLPivotCaches PivotCachesInternal
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
            private init;
        }

        internal SharedStringTable SharedStringTable
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
        } = new();

        internal XLWorkbookStyles Styles
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
        }

        #region Nested Type : XLLoadSource

        private enum XLLoadSource
        {
            New,
            File,
            Stream
        };

        #endregion Nested Type : XLLoadSource

        internal XLWorksheets WorksheetsInternal
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
            private init;
        }

        /// <summary>
        ///   Gets an object to manipulate the worksheets.
        /// </summary>
        public IXLWorksheets Worksheets => WorksheetsInternal;

        /// <summary>
        /// Check if the workbook or one of its worksheets has a defined name with the <paramref name="name"/>.
        /// </summary>
        internal Boolean HasDefinedName(String name)
        {
            return DefinedNamesInternal.TryGetScopedValue(name, out _) ||
                   WorksheetsInternal.Any<XLWorksheet>(ws => ws.DefinedNames.TryGetScopedValue(name, out _));
        }

        internal XLDefinedNames DefinedNamesInternal
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
        }

        [Obsolete($"Use {nameof(DefinedNames)} instead.")]
        public IXLDefinedNames NamedRanges => DefinedNamesInternal;

        /// <summary>
        ///   Gets an object to manipulate this workbook's named ranges.
        /// </summary>
        public IXLDefinedNames DefinedNames => DefinedNamesInternal;

        /// <summary>
        ///   Gets an object to manipulate this workbook's theme.
        /// </summary>
        public IXLTheme Theme
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
            private set
            {
                ThrowIfDisposed();
                field = value;
            }
        }

        /// <summary>
        /// All pivot caches in the workbook, whether they have a pivot table or not.
        /// </summary>
        public IXLPivotCaches PivotCaches => PivotCachesInternal;

        /// <inheritdoc/>
        public IXLStyle Style
        {
            get
            {
                ThrowIfDisposed();
                return Format;
            }
            set
            {
                ThrowIfDisposed();
                Format.SetStyle(value);
            }
        }

        /// <summary>
        ///   Gets or sets the default row height for the workbook.
        ///   <para>All new worksheets will use this row height.</para>
        /// </summary>
        public Double RowHeight { get; set; }

        /// <summary>
        ///   Gets or sets the default column width for the workbook.
        ///   <para>All new worksheets will use this column width. The save writes it to the file only if you set it.</para>
        /// </summary>
        public Double ColumnWidth
        {
            get => _columnWidth;
            set
            {
                ColumnWidthChanged = true;
                _columnWidth = value;
            }
        }

        /// <summary>
        /// Did the user set <see cref="ColumnWidth"/>? If not, a file does not need the width for a new sheet.
        /// </summary>
        internal bool ColumnWidthChanged { get; private set; }

        /// <summary>
        ///   Gets or sets the default page options for the workbook.
        ///   <para>All new worksheets will use these page options.</para>
        /// </summary>
        public IXLPageSetup PageOptions
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
            set
            {
                ThrowIfDisposed();
                field = value;
            }
        }

        /// <summary>
        ///   Gets or sets the default outline options for the workbook.
        ///   <para>All new worksheets will use these outline options.</para>
        /// </summary>
        public IXLOutline Outline
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
            set
            {
                ThrowIfDisposed();
                field = value;
            }
        }

        /// <summary>
        ///   Gets or sets the workbook's properties.
        /// </summary>
        public XLWorkbookProperties Properties
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
            set
            {
                ThrowIfDisposed();
                field = value;
            }
        }

        /// <summary>
        ///   Gets or sets the workbook's calculation mode.
        /// </summary>
        public XLCalculateMode CalculateMode
        {
            get;
            set
            {
                // INFO has the same result for the other modes.
                var hasNewResult = (field == XLCalculateMode.Manual) != (value == XLCalculateMode.Manual);
                field = value;
                if (hasNewResult)
                    _calcEngine?.OnCalculationModeChanged(this);
            }
        }

        public Boolean CalculationOnSave { get; set; }
        public Boolean ForceFullCalculation { get; set; }
        public Boolean FullCalculationOnLoad { get; set; }
        public Boolean FullPrecision { get; set; }

        /// <summary>
        ///   Gets or sets the workbook's reference style.
        /// </summary>
        public XLReferenceStyle ReferenceStyle { get; set; }

        public IXLCustomProperties CustomProperties
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
            private init;
        }

        public Boolean ShowFormulas { get; set; }
        public Boolean ShowGridLines { get; set; }
        public Boolean ShowOutlineSymbols { get; set; }
        public Boolean ShowRowColHeaders { get; set; }
        public Boolean ShowRuler { get; set; }
        public Boolean ShowWhiteSpace { get; set; }
        public Boolean ShowZeros { get; set; }
        public Boolean RightToLeft { get; set; }

        public Boolean DefaultShowFormulas
        {
            get { return false; }
        }

        public Boolean DefaultShowGridLines
        {
            get { return true; }
        }

        public Boolean DefaultShowOutlineSymbols
        {
            get { return true; }
        }

        public Boolean DefaultShowRowColHeaders
        {
            get { return true; }
        }

        public Boolean DefaultShowRuler
        {
            get { return true; }
        }

        public Boolean DefaultShowWhiteSpace
        {
            get { return true; }
        }

        public Boolean DefaultShowZeros
        {
            get { return true; }
        }

        public IXLFileSharing FileSharing
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
        } = new XLFileSharing();

        public Boolean DefaultRightToLeft
        {
            get { return false; }
        }

        /// <summary>
        /// The theme of the workbook after the last load or save. The load ignores a color that is not an RGB color, so
        /// this theme shows which colors changed.
        /// </summary>
        private XLTheme SavedTheme { get; set; }

        /// <summary>
        /// The pivot tables of the slicers and the timelines in the source package.
        /// </summary>
        internal SlicerPivotTables SlicerPivotTables { get; set; } = new();

        /// <summary>
        /// The formats of the pivot tables in the source package that are not on a worksheet.
        /// </summary>
        internal PivotTablesWithoutWorksheet PivotTablesWithoutWorksheet { get; set; } = PivotTablesWithoutWorksheet.Empty;

        [MemberNotNull(nameof(Theme), nameof(SavedTheme))]
        private void InitializeTheme()
        {
            SavedTheme = new XLTheme
            {
                Text1 = XLColor.FromHtml("#FF000000"),
                Background1 = XLColor.FromHtml("#FFFFFFFF"),
                Text2 = XLColor.FromHtml("#FF1F497D"),
                Background2 = XLColor.FromHtml("#FFEEECE1"),
                Accent1 = XLColor.FromHtml("#FF4F81BD"),
                Accent2 = XLColor.FromHtml("#FFC0504D"),
                Accent3 = XLColor.FromHtml("#FF9BBB59"),
                Accent4 = XLColor.FromHtml("#FF8064A2"),
                Accent5 = XLColor.FromHtml("#FF4BACC6"),
                Accent6 = XLColor.FromHtml("#FFF79646"),
                Hyperlink = XLColor.FromHtml("#FF0000FF"),
                FollowedHyperlink = XLColor.FromHtml("#FF800080")
            };
            Theme = SavedTheme with { };
        }

        [Obsolete($"Use {nameof(DefinedName)} instead.")]
        public IXLDefinedName? NamedRange(String name) => DefinedName(name);

        /// <inheritdoc/>
        public IXLDefinedName? DefinedName(String name)
        {
            ThrowIfDisposed();
            if (name.Contains("!"))
            {
                var split = name.Split('!');
                var first = split[0];
                var wsName = first.StartsWith("'") ? first.Substring(1, first.Length - 2) : first;
                var sheetlessName = split[1];
                if (TryGetWorksheet(wsName, out XLWorksheet? ws))
                {
                    if (ws.DefinedNames.TryGetScopedValue(sheetlessName, out var sheetDefinedName))
                        return sheetDefinedName;
                }

                name = sheetlessName;
            }

            return DefinedNamesInternal.TryGetScopedValue(name, out var definedName) ? definedName : null;
        }

        public Boolean TryGetWorksheet(String name, [NotNullWhen(true)] out IXLWorksheet? worksheet)
        {
            ThrowIfDisposed();
            if (TryGetWorksheet(name, out XLWorksheet? foundSheet))
            {
                worksheet = foundSheet;
                return true;
            }

            worksheet = default;
            return false;
        }

        internal Boolean TryGetWorksheet(String name, [NotNullWhen(true)] out XLWorksheet? worksheet)
        {
            ThrowIfDisposed();
            return WorksheetsInternal.TryGetWorksheet(name, out worksheet);
        }

        public IXLRange? RangeFromFullAddress(String rangeAddress, out IXLWorksheet? ws)
        {
            ThrowIfDisposed();
            if (!rangeAddress.Contains('!'))
            {
                ws = null;
                return null;
            }

            var split = rangeAddress.Split('!');
            var wsName = split[0].UnescapeSheetName();
            if (TryGetWorksheet(wsName, out XLWorksheet? sheet))
            {
                ws = sheet;
                return sheet.Range(split[1]);
            }

            ws = null;
            return null;
        }

        public IXLCell? CellFromFullAddress(String cellAddress, out IXLWorksheet? ws)
        {
            ThrowIfDisposed();
            if (!cellAddress.Contains('!'))
            {
                ws = null;
                return null;
            }

            var split = cellAddress.Split('!');
            var wsName = split[0].UnescapeSheetName();
            if (TryGetWorksheet(wsName, out XLWorksheet? sheet))
            {
                ws = sheet;
                return sheet.Cell(split[1]);
            }

            ws = null;
            return null;
        }

        /// <summary>
        ///   Saves the current workbook.
        /// </summary>
        public void Save()
        {
            ThrowIfDisposed();
#if DEBUG
            Save(true, false);
#else
            Save(false, false);
#endif
        }

        /// <summary>
        ///   Saves the current workbook and optionally performs validation
        /// </summary>
        public void Save(Boolean validate, Boolean evaluateFormulae = false)
        {
            ThrowIfDisposed();
            Save(new SaveOptions
            {
                ValidatePackage = validate,
                EvaluateFormulasBeforeSaving = evaluateFormulae,
                GenerateCalculationChain = true
            });
        }

        /// <inheritdoc/>
        public void Save(SaveOptions options)
        {
            ThrowIfDisposed();
            checkForWorksheetsPresent();
            if (_saveFile is not null)
            {
                if (_loadSource == XLLoadSource.File && _originalFile == _saveFile)
                    SaveToFile(_saveFile, options);
                else
                    SaveAs(_saveFile, options);
            }
            else if (_saveStream is not null)
            {
                if (_loadSource == XLLoadSource.Stream && _originalStream == _saveStream)
                    SaveToSource(_saveStream, options);
                else
                    SaveAs(_saveStream, options);
            }
            else if (_loadSource == XLLoadSource.New)
            {
                throw new InvalidOperationException("This is a new file. Please use one of the 'SaveAs' methods.");
            }
            else
            {
                throw new InvalidOperationException("The workbook has no file or stream that a save can write to. Please use one of the 'SaveAs' methods.");
            }
        }

        /// <summary>
        ///   Saves the current workbook to a file.
        /// </summary>
        public void SaveAs(String file)
        {
            ThrowIfDisposed();
#if DEBUG
            SaveAs(file, true, false);
#else
            SaveAs(file, false, false);
#endif
        }

        /// <summary>
        ///   Saves the current workbook to a file and optionally validates it.
        /// </summary>
        public void SaveAs(String file, Boolean validate, Boolean evaluateFormulae = false)
        {
            ThrowIfDisposed();
            SaveAs(file, new SaveOptions
            {
                ValidatePackage = validate,
                EvaluateFormulasBeforeSaving = evaluateFormulae,
                GenerateCalculationChain = true
            });
        }

        /// <inheritdoc/>
        public void SaveAs(String file, SaveOptions options)
        {
            ThrowIfDisposed();
            checkForWorksheetsPresent();

            SaveToFile(file, options);
            ReleaseSourceCopy();
            _loadSource = XLLoadSource.File;
            SetOriginalFile(file);
            _originalStream = null;
            _saveFile = file;
            _saveStream = null;
        }

        private static SpreadsheetDocumentType GetSpreadsheetDocumentType(string filePath)
        {
            var extension = Path.GetExtension(filePath.AsSpan());

            if (extension.IsEmpty) throw new ArgumentException("Empty extension is not supported.");
            extension = extension[1..];

            if (extension.Equals("xlsm", StringComparison.OrdinalIgnoreCase))
                return SpreadsheetDocumentType.MacroEnabledWorkbook;

            if (extension.Equals("xltm", StringComparison.OrdinalIgnoreCase))
                return SpreadsheetDocumentType.MacroEnabledTemplate;

            if (extension.Equals("xlsx", StringComparison.OrdinalIgnoreCase))
                return SpreadsheetDocumentType.Workbook;

            if (extension.Equals("xltx", StringComparison.OrdinalIgnoreCase))
                return SpreadsheetDocumentType.Template;

            throw new ArgumentException($"Extension '{extension.ToString().ToLowerInvariant()}' is not supported. Supported extensions are '.xlsx', '.xlsm', '.xltx' and '.xltm'.");
        }

        private void checkForWorksheetsPresent()
        {
            if (!Worksheets.Any())
                throw new InvalidOperationException("Workbooks need at least one worksheet.");
        }

        /// <summary>
        ///   Saves the current workbook to a stream.
        /// </summary>
        public void SaveAs(Stream stream)
        {
            ThrowIfDisposed();
#if DEBUG
            SaveAs(stream, true, false);
#else
            SaveAs(stream, false, false);
#endif
        }

        /// <summary>
        ///   Saves the current workbook to a stream and optionally validates it.
        /// </summary>
        public void SaveAs(Stream stream, Boolean validate, Boolean evaluateFormulae = false)
        {
            ThrowIfDisposed();
            SaveAs(stream, new SaveOptions
            {
                ValidatePackage = validate,
                EvaluateFormulasBeforeSaving = evaluateFormulae,
                GenerateCalculationChain = true
            });
        }

        /// <inheritdoc/>
        public void SaveAs(Stream stream, SaveOptions options)
        {
            ThrowIfDisposed();
            checkForWorksheetsPresent();
            if (_loadSource == XLLoadSource.Stream && stream == _originalStream && !_originalStreamIsCopy)
            {
                // The stream is the source of the workbook. The save changes the package in the stream.
                SaveToSource(stream, options);
                return;
            }

            var (package, context) = SaveToMemory(options);
            try
            {
                if (stream == _saveStream)
                {
                    // A save to the same stream replaces the workbook from the load or from the last save.
                    ReplaceContent(stream, package, isSource: false);
                }
                else
                {
                    package.CopyTo(stream);
                    RemoveDataAfterPackage(stream);
                    stream.Flush();
                }
            }
            catch
            {
                Run(context.UndoActions);
                throw;
            }

            OnSaved(package, context, stream);
        }

        /// <summary>
        /// Saves the current workbook to a stream. The copy to the stream uses asynchronous calls.
        /// </summary>
        /// <remarks>
        /// <para>
        /// The work on the package is synchronous, because the OpenXML SDK has no asynchronous API.
        /// Only the copy to the <paramref name="stream"/> is asynchronous.
        /// </para>
        /// <para>
        /// If the <paramref name="stream"/> can read, seek and write, the method calls
        /// <see cref="SaveAs(Stream, SaveOptions)"/>. Then the method writes to the
        /// <paramref name="stream"/> synchronously.
        /// </para>
        /// <para>
        /// A stream can fail to do one of these operations. An example is the response body of a web
        /// server that does not allow synchronous writes. For such a stream, the method makes the
        /// package in memory. Then it copies the package to the <paramref name="stream"/> and flushes
        /// the <paramref name="stream"/> with asynchronous calls. The method keeps the full package in
        /// memory before the copy.
        /// </para>
        /// <para>
        /// Each save removes the digital signatures of a loaded workbook, because it writes the signed parts again. The
        /// signature of a VBA project stays.
        /// </para>
        /// </remarks>
        /// <param name="stream">The stream to save to.</param>
        /// <param name="options">The options of the save. Null uses the default options.</param>
        /// <param name="cancellationToken">A token that cancels the copy to the <paramref name="stream"/>.</param>
        public async Task SaveAsAsync(Stream stream, SaveOptions? options = null, CancellationToken cancellationToken = default)
        {
            ThrowIfDisposed();
            if (stream is null)
                throw new ArgumentNullException(nameof(stream));

            cancellationToken.ThrowIfCancellationRequested();
            options ??= new SaveOptions();
            if (stream.CanRead && stream.CanSeek && stream.CanWrite)
            {
                SaveAs(stream, options);
                return;
            }

            checkForWorksheetsPresent();
            var (package, context) = SaveToMemory(options);
            try
            {
                await package.CopyToAsync(stream, cancellationToken).ConfigureAwait(false);
                RemoveDataAfterPackage(stream);
                await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
            }
            catch
            {
                Run(context.UndoActions);
                throw;
            }

            OnSaved(package, context, stream);
        }

        /// <summary>
        /// Change the state of the workbook after the last step of a save to a <paramref name="stream"/>. Before this step, a save can
        /// fail, and then the workbook must keep its old source.
        /// </summary>
        private void OnSaved(MemoryStream package, SaveContext context, Stream stream)
        {
            Run(context.SourceActions);
            UseAsSource(package);
            SetSaveStream(stream);
        }

        /// <summary>
        /// Use the saved <paramref name="package"/> as the source of the workbook. The model of the
        /// workbook keeps the relationship IDs of the last saved package. For this reason, the next
        /// save must start from that package. The workbook does not read from the stream of the
        /// caller, because the caller owns it and can dispose it.
        /// </summary>
        private void UseAsSource(MemoryStream package)
        {
            ReleaseSourceCopy();
            _loadSource = XLLoadSource.Stream;
            _originalStream = package;
            _originalStreamIsCopy = true;
            SetOriginalFile(null);
        }

        private void SetOriginalFile(string? file)
        {
            var hasNewName = file != _originalFile;
            _originalFile = file;
            if (hasNewName)
                _calcEngine?.OnFileNameChanged(this);
        }

        /// <summary>
        /// Make <paramref name="stream"/> the target of <see cref="Save(SaveOptions)"/>. A stream that
        /// cannot read, seek or write does not change the target.
        /// </summary>
        private void SetSaveStream(Stream stream)
        {
            if (stream.CanRead && stream.CanSeek && stream.CanWrite)
            {
                _saveStream = stream;
                _saveFile = null;
            }
        }

        /// <summary>
        /// Remove the data of the stream after the package, for example from an earlier save.
        /// Otherwise the stream does not hold a valid package.
        /// </summary>
        private static void RemoveDataAfterPackage(Stream stream)
        {
            // Stream has no asynchronous SetLength. For this reason, SaveAsAsync also uses this
            // synchronous call. A stream that cannot seek, for example a response body, skips it.
            if (stream.CanSeek && stream.Length > stream.Position)
                stream.SetLength(stream.Position);
        }

        private void ReleaseSourceCopy()
        {
            if (_originalStreamIsCopy)
                _originalStream?.Dispose();

            _originalStreamIsCopy = false;
        }

        /// <summary>
        /// Save the workbook to a new memory stream. The position of the returned stream is 0. A loaded workbook first copies its source
        /// to the stream, because the save keeps the parts that ClosedXML does not change.
        /// </summary>
        /// <param name="options">The options of the save.</param>
        /// <param name="documentType">The type of the document. Null keeps the type of the source.</param>
        /// <param name="hasSource">Does the source of the workbook still exist?</param>
        /// <returns>The package and the context of the save. The caller must run the actions of the context.</returns>
        private (MemoryStream Package, SaveContext Context) SaveToMemory(SaveOptions options, SpreadsheetDocumentType? documentType = null, Boolean hasSource = true)
        {
            var stream = new MemoryStream();
            var loadSource = hasSource ? _loadSource : XLLoadSource.New;
            if (loadSource == XLLoadSource.File)
            {
                // A different program can have the file open. That does not prevent a save to a different file.
                using var fileStream = new FileStream(OriginalFile, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                fileStream.CopyTo(stream);
            }
            else if (loadSource == XLLoadSource.Stream)
            {
                OriginalStream.Position = 0;
                OriginalStream.CopyTo(stream);
            }

            var package = loadSource == XLLoadSource.New
                ? SpreadsheetDocument.Create(stream, documentType ?? SpreadsheetDocumentType.Workbook)
                : SpreadsheetDocument.Open(stream, true);
            if (documentType is not null && package.DocumentType != documentType)
                package.ChangeDocumentType(documentType.Value);

            var context = WriteParts(package, options);
            stream.Position = 0;
            return (stream, context);
        }

        public IXLTable Table(string tableName, StringComparison comparisonType = StringComparison.OrdinalIgnoreCase)
        {
            ThrowIfDisposed();
            if (!TryGetTable(tableName, out var table, comparisonType))
                throw new ArgumentOutOfRangeException($"Table {tableName} was not found.");

            return table;
        }

        /// <summary>
        /// Try to find a table with <paramref name="tableName"/> in a workbook.
        /// </summary>
        internal bool TryGetTable(string tableName, [NotNullWhen(true)] out XLTable? table, StringComparison comparisonType = StringComparison.OrdinalIgnoreCase)
        {
            ThrowIfDisposed();
            if (comparisonType == StringComparison.OrdinalIgnoreCase)
            {
                // Each sheet has an index of the names with this comparison. The calculation calls the method often.
                foreach (var sheet in WorksheetsInternal)
                {
                    if (sheet.Tables.TryGetTable(tableName, out table))
                        return true;
                }

                table = null;
                return false;
            }

            table = WorksheetsInternal
                .SelectMany<XLWorksheet, XLTable>(ws => ws.Tables)
                .FirstOrDefault(t => t.Name.Equals(tableName, comparisonType));

            return table is not null;
        }

        /// <summary>
        /// Is the <paramref name="name"/> blocked by the <see cref="CalculationNameFilter"/>?
        /// </summary>
        /// <param name="sheet">The sheet of a sheet-scoped defined name. It is <c>null</c> for a
        /// workbook-scoped name, a table and a name that the workbook doesn't have.</param>
        /// <param name="name">The stored name of a defined name or a table, or the text of the
        /// formula for a name that the workbook doesn't have.</param>
        internal bool IsBlockedName(XLWorksheet? sheet, string name)
        {
            return CalculationNameFilter is { } filter && !CalculationRecorder.CallFilter(filter, sheet?.Name, name);
        }

        /// <summary>
        /// Throw when the <see cref="CalculationNameFilter"/> blocks the <paramref name="name"/>.
        /// </summary>
        /// <inheritdoc cref="IsBlockedName"/>
        internal void ThrowIfBlockedName(XLWorksheet? sheet, string name)
        {
            if (IsBlockedName(sheet, name))
                throw new InvalidOperationException($"The calculation name filter blocks the name '{name}'.");
        }

        /// <summary>
        /// Try to find a table that covers same area as the <paramref name="area"/> in a workbook.
        /// </summary>
        internal bool TryGetTable(SheetArea area, [NotNullWhen(true)] out XLTable? foundTable)
        {
            ThrowIfDisposed();
            foreach (var sheet in WorksheetsInternal)
            {
                if (XLHelper.SheetComparer.Equals(sheet.Name, area.Name))
                {
                    foreach (var table in sheet.Tables)
                    {
                        if (table.Area != area.Area)
                            continue;

                        foundTable = table;
                        return true;
                    }

                    // No other sheet has correct name.
                    break;
                }
            }

            foundTable = null;
            return false;
        }

        public IXLWorksheet Worksheet(String name)
        {
            ThrowIfDisposed();
            return WorksheetsInternal.Worksheet(name);
        }

        public IXLWorksheet Worksheet(Int32 position)
        {
            ThrowIfDisposed();
            return WorksheetsInternal.Worksheet(position);
        }

        public IXLCustomProperty CustomProperty(String name)
        {
            ThrowIfDisposed();
            return CustomProperties.CustomProperty(name);
        }

        public IXLCells FindCells(Func<IXLCell, Boolean> predicate)
        {
            ThrowIfDisposed();
            var cells = new XLCells(this, false, XLCellsUsedOptions.AllContents);
            foreach (var ws in WorksheetsInternal)
            {
                foreach (XLCell cell in ws.CellsUsed(XLCellsUsedOptions.All))
                {
                    if (predicate(cell))
                        cells.Add(cell);
                }
            }
            return cells;
        }

        public IXLRows FindRows(Func<IXLRow, Boolean> predicate)
        {
            ThrowIfDisposed();
            var rows = new XLRows(this, worksheet: null, defaultStyleSheet: null);
            foreach (XLWorksheet ws in WorksheetsInternal)
            {
                foreach (IXLRow row in Enumerable.Where(ws.Rows(), predicate))
                    rows.Add((XLRow)row);
            }
            return rows;
        }

        public IXLColumns FindColumns(Func<IXLColumn, Boolean> predicate)
        {
            ThrowIfDisposed();
            var columns = new XLColumns(this, worksheet: null, defaultStyleSheet: null);
            foreach (XLWorksheet ws in WorksheetsInternal)
            {
                foreach (IXLColumn column in Enumerable.Where(ws.Columns(), predicate))
                    columns.Add((XLColumn)column);
            }
            return columns;
        }

        /// <summary>
        /// Searches the cells' contents for a given piece of text
        /// </summary>
        /// <param name="searchText">The search text.</param>
        /// <param name="compareOptions">The compare options.</param>
        /// <param name="searchFormulae">if set to <c>true</c> search formulae instead of cell values.</param>
        public IEnumerable<IXLCell> Search(String searchText, CompareOptions compareOptions = CompareOptions.Ordinal, Boolean searchFormulae = false)
        {
            ThrowIfDisposed();
            foreach (var ws in WorksheetsInternal)
            {
                foreach (var cell in ws.Search(searchText, compareOptions, searchFormulae))
                    yield return cell;
            }
        }

        #region Fields

        private XLLoadSource _loadSource = XLLoadSource.New;
        private String? _originalFile;
        private Stream? _originalStream;

        /// <summary>
        /// True when <see cref="_originalStream"/> is a copy in memory that only the workbook uses.
        /// The copy is of a stream that cannot seek, or of the package from the last save to a stream. For a file or a
        /// stream in the strict format, it is the transitional copy.
        /// </summary>
        private Boolean _originalStreamIsCopy;

        /// <summary>
        /// The file that <see cref="Save(SaveOptions)"/> writes to. It is null when
        /// <see cref="Save(SaveOptions)"/> writes to a stream or cannot save.
        /// </summary>
        private String? _saveFile;

        /// <summary>
        /// The stream that <see cref="Save(SaveOptions)"/> writes to. It is the loaded stream, or the
        /// stream of the last <see cref="SaveAs(Stream, SaveOptions)"/> that can read, seek and write.
        /// </summary>
        private Stream? _saveStream;

        private XLWorkbookProtection _workbookProtection;

        /// <summary>
        /// The file of the last load or save, or <c>null</c> if the workbook has no file.
        /// </summary>
        internal String? FilePath => _originalFile;

        private String OriginalFile => _originalFile ?? throw new InvalidOperationException("The workbook does not have an original file.");

        private Stream OriginalStream => _originalStream ?? throw new InvalidOperationException("The workbook does not have an original stream.");

        #endregion Fields

        #region Constructor

        /// <summary>
        ///   Creates a new Excel workbook.
        /// </summary>
        public XLWorkbook()
            : this(new LoadOptions())
        {
        }

        internal XLWorkbook(String file, Boolean asTemplate)
            : this(new LoadOptions())
        {
            Styles = new XLWorkbookStyles();
            LoadSheetsFromTemplate(file);
        }

        /// <summary>
        ///   Opens an existing workbook from a file.
        /// </summary>
        /// <remarks>
        /// The file can be in the strict format ("Strict Open XML Spreadsheet"). The load makes a copy of the file in
        /// memory, which is in the transitional format ("Excel Workbook"). The load does not change the file. A save
        /// always writes the transitional format, also to the same file.
        /// </remarks>
        /// <param name = "file">The file to open.</param>
        public XLWorkbook(String file)
            : this(file, new LoadOptions())
        {
        }

        public XLWorkbook(String file, LoadOptions loadOptions)
            : this(loadOptions)
        {
            // A save to a file with a different extension throws. So throw before the user changes the workbook.
            GetSpreadsheetDocumentType(file);

            _loadSource = XLLoadSource.File;
            _originalFile = file;
            _saveFile = file;
            Styles = new XLWorkbookStyles();
            Load(file);

            if (loadOptions.RecalculateAllFormulas)
                this.RecalculateAllFormulas();
        }

        /// <summary>
        ///   Opens an existing workbook from a stream.
        /// </summary>
        /// <remarks>
        /// <inheritdoc cref="XLWorkbook(String)" path="/remarks/node()"/>
        /// </remarks>
        /// <param name = "stream">The stream to open.</param>
        public XLWorkbook(Stream stream)
            : this(stream, new LoadOptions())
        {
        }

        public XLWorkbook(Stream stream, LoadOptions loadOptions)
            : this(loadOptions)
        {
            _loadSource = XLLoadSource.Stream;
            _originalStream = stream;
            _saveStream = stream;
            Styles = new XLWorkbookStyles();
            Load(stream);

            if (loadOptions.RecalculateAllFormulas)
                this.RecalculateAllFormulas();
        }

        /// <summary>
        /// Opens an existing workbook from a stream. The copy of a stream that cannot seek uses
        /// asynchronous calls.
        /// </summary>
        /// <remarks>
        /// <para>
        /// The work on the package is synchronous, because the OpenXML SDK has no asynchronous API.
        /// </para>
        /// <para>
        /// If the <paramref name="stream"/> can seek, the method calls
        /// <see cref="XLWorkbook(Stream, LoadOptions)"/>. Then the method reads the
        /// <paramref name="stream"/> synchronously. The <paramref name="stream"/> becomes the source
        /// of the workbook. A stream that can seek, but does not allow synchronous reads, causes an
        /// exception. An example is an ASP.NET Core request body after <c>EnableBuffering</c>. Copy
        /// such a stream to a <see cref="MemoryStream"/> first.
        /// </para>
        /// <para>
        /// If the <paramref name="stream"/> cannot seek, for example a network stream, the method
        /// first copies it to memory with asynchronous calls. Then it reads the copy. The copy is
        /// the source of the workbook. Because of this, <see cref="Save()"/> throws
        /// <see cref="InvalidOperationException"/>. Use one of the <c>SaveAs</c> methods.
        /// </para>
        /// </remarks>
        /// <param name="stream">The stream to open.</param>
        /// <param name="loadOptions">The options of the load. Null uses the default options.</param>
        /// <param name="cancellationToken">A token that cancels the copy of the <paramref name="stream"/>.</param>
        public static async Task<XLWorkbook> LoadAsync(Stream stream, LoadOptions? loadOptions = null, CancellationToken cancellationToken = default)
        {
            if (stream is null)
                throw new ArgumentNullException(nameof(stream));

            cancellationToken.ThrowIfCancellationRequested();
            loadOptions ??= new LoadOptions();
            if (stream.CanSeek)
                return new XLWorkbook(stream, loadOptions);

            var ms = new MemoryStream();
            await stream.CopyToAsync(ms, cancellationToken).ConfigureAwait(false);
            ms.Position = 0;
            return new XLWorkbook(ms, loadOptions)
            {
                _originalStreamIsCopy = true,
                _saveStream = null
            };
        }

        public XLWorkbook(LoadOptions loadOptions)
        {
            if (loadOptions is null)
                throw new ArgumentNullException(nameof(loadOptions));

            CalculationNameFilter = loadOptions.CalculationNameFilter;
            DpiX = loadOptions.Dpi.X;
            DpiY = loadOptions.Dpi.Y;
            StrictAttributeParsing = loadOptions.StrictAttributeParsing;
            WrongArgumentCountAsErrorValue = loadOptions.WrongArgumentCountAsErrorValue;
            _graphicEngine = loadOptions.GraphicEngine ?? LoadOptions.DefaultGraphicEngine ??
                             (DefaultGraphicEngine.IsSupported ? DefaultGraphicEngine.Instance.Value : null);
            CancellationToken = loadOptions.CancellationToken;
            MaxCalculationMemoryBytes = loadOptions.MaxCalculationMemoryBytes;
            TimeProvider = loadOptions.TimeProvider ?? TimeProvider.System;
            Protection = new XLWorkbookProtection(DefaultProtectionAlgorithm);
            DefaultRowHeight = 15;
            DefaultColumnWidth = 8.43;
            Styles = new XLWorkbookStyles();
            Styles.Initialize();
            RowHeight = DefaultRowHeight;
            _columnWidth = DefaultColumnWidth;
            PageOptions = DefaultPageOptions;
            Outline = DefaultOutline;
            Properties = new XLWorkbookProperties();
            CalculateMode = XLCalculateMode.Default;
            ReferenceStyle = XLReferenceStyle.Default;
            InitializeTheme();
            ShowFormulas = DefaultShowFormulas;
            ShowGridLines = DefaultShowGridLines;
            ShowOutlineSymbols = DefaultShowOutlineSymbols;
            ShowRowColHeaders = DefaultShowRowColHeaders;
            ShowRuler = DefaultShowRuler;
            ShowWhiteSpace = DefaultShowWhiteSpace;
            ShowZeros = DefaultShowZeros;
            RightToLeft = DefaultRightToLeft;
            WorksheetsInternal = new XLWorksheets(this);
            DefinedNamesInternal = new XLDefinedNames(this);
            PivotCachesInternal = new XLPivotCaches(this);
            CustomProperties = new XLCustomProperties(this);
            ShapeIdManager = new XLIdManager();
            Author = Environment.UserName;
        }

        #endregion Constructor

        #region Nested type: UnsupportedSheet

        internal sealed class UnsupportedSheet
        {
            /// <summary>
            /// Is the sheet the active tab? A hidden sheet is never active.
            /// </summary>
            public Boolean IsActive;

            /// <summary>
            /// Did a worksheet replace this sheet as the active tab?
            /// </summary>
            public Boolean IsReplaced;

            public UInt32 SheetId;
            public Int32 Position;

            public UnsupportedSheet(XLWorkbook workbook, String name)
            {
                Name = name;
                DefinedNames = new XLDefinedNames(workbook);
            }

            public String Name { get; }

            /// <summary>
            /// The defined names with the scope of the sheet. The save writes them back.
            /// </summary>
            public XLDefinedNames DefinedNames { get; }
        }

        #endregion Nested type: UnsupportedSheet

        public IXLCell? Cell(String namedCell)
        {
            ThrowIfDisposed();
            var namedRange = DefinedName(namedCell);
            if (namedRange != null)
            {
                return namedRange.Ranges?.FirstOrDefault()?.FirstCell();
            }
            else
                return CellFromFullAddress(namedCell, out _);
        }

        public IXLCells Cells(String namedCells)
        {
            ThrowIfDisposed();
            return Ranges(namedCells).Cells();
        }

        public IXLRange? Range(String range)
        {
            ThrowIfDisposed();
            var namedRange = DefinedName(range);
            if (namedRange != null)
                return namedRange.Ranges.FirstOrDefault();
            else
                return RangeFromFullAddress(range, out _);
        }

        public IXLRanges Ranges(String ranges)
        {
            ThrowIfDisposed();
            var retVal = new XLRanges(this);
            var rangePairs = ranges.Split(',');
            foreach (var range in rangePairs.Select(r => Range(r.Trim())).OfType<IXLRange>())
            {
                retVal.Add(range);
            }
            return retVal;
        }

        /// <summary>
        /// Get the text of a formula for a copy to a different workbook. A reference to an external book has a number that belongs to
        /// one workbook, for example <c>[1]Sheet1!A1</c>. So the copy needs the number that the target has for the same file. If the
        /// target does not have the external book, the method adds a copy of it.
        /// </summary>
        /// <param name="formulaA1">The formula in this workbook. It can start with an equal sign.</param>
        /// <param name="target">The workbook of the copy.</param>
        internal string GetFormulaForCopy(string formulaA1, XLWorkbook target)
        {
            if (ReferenceEquals(this, target) || ExternalBooks.Count == 0 || !formulaA1.Contains('['))
                return formulaA1;

            // The parser does not accept the equal sign, but the text of a data validation can have it.
            var formula = formulaA1.TrimFormulaEqual();
            var numbers = new HashSet<int>();
            try
            {
                // Read the complete formula first. An error at its end must not leave a new link in the target.
                ModifyNumbers(number =>
                {
                    numbers.Add(number);
                    return number;
                });
            }
            catch (ParsingException)
            {
                // The parser can't find the references of the formula, so its text stays the same.
                return formulaA1;
            }

            var targetNumbers = numbers.ToDictionary(static number => number, number => target.GetNumberOfCopiedBook(this, number));
            if (targetNumbers.All(static x => x.Key == x.Value))
                return formulaA1;

            var copiedFormula = ModifyNumbers(number => targetNumbers[number]);
            return formula.Length < formulaA1.Length ? "=" + copiedFormula : copiedFormula;

            string ModifyNumbers(Func<int, int> getNumber)
            {
                return FormulaConverter.ModifyA1(formula, string.Empty, 1, 1, new ExternalBookNumberVisitor(getNumber));
            }
        }

        private int GetNumberOfCopiedBook(XLWorkbook source, int number)
        {
            if (source.ProgramLinks.TryGetValue(number, out var programLink))
                return GetNumberOfProgramLink(programLink.GetForCopy(source.FilePath, FilePath));

            // The number 0 is the workbook of the formula. A link without a file has no source for a copy.
            if (number < 1 || number > source.ExternalBooks.Count || source.ExternalBooks[number - 1] is not { File: { } file } book)
                return number;

            // A save can change the folder of a workbook.
            if (_copiedExternalBooks.TryGetValue(book, out var copied) && copied.Version == book.Version && copied.SourcePath == source.FilePath && copied.TargetPath == FilePath)
                return copied.Number;

            // Without the folder of one workbook, only the text of a relative path is known. After the save, equal texts are the same file.
            var absoluteFile = file.GetAbsolute(source.FilePath);
            var index = ExternalBooks.FindIndex(x => x is { IsReadable: true, File: { } other } && (absoluteFile.Path.IsAbsoluteUri ? other.GetAbsolute(FilePath) : other) == absoluteFile);
            if (index < 0)
            {
                index = ExternalBooks.Count;
                var newBook = new XLExternalBook(_graphicEngine, file.GetForCopy(source.FilePath, FilePath));
                newBook.AddContent(book);
                ExternalBooks.Add(newBook);
            }
            else if (ExternalBooks[index]!.AddContent(book))
            {
                _calcEngine?.OnExternalBookChanged(this, index + 1);
            }

            _copiedExternalBooks.AddOrUpdate(book, new CopiedExternalBook(index + 1, book.Version, source.FilePath, FilePath));
            return index + 1;
        }

        private int GetNumberOfProgramLink(XLProgramLink link)
        {
            foreach (var (number, other) in ProgramLinks)
            {
                if (other == link)
                    return number;
            }

            ExternalBooks.Add(null);
            ProgramLinks.Add(ExternalBooks.Count, link);
            return ExternalBooks.Count;
        }

        private sealed record CopiedExternalBook(int Number, int Version, string? SourcePath, string? TargetPath);

        internal XLIdManager ShapeIdManager
        {
            get
            {
                ThrowIfDisposed();
                return field;
            }
            private set
            {
                ThrowIfDisposed();
                field = value;
            }
        }

        public void Dispose()
        {
            if (_disposed)
                return;

            foreach (var worksheet in WorksheetsInternal)
                worksheet.Cleanup();

            foreach (var externalBook in ExternalBooks)
                externalBook?.Dispose();

            ReleaseSourceCopy();
            _disposed = true;
        }

        public Boolean Use1904DateSystem
        {
            get;
            set
            {
                if (field == value)
                    return;

                field = value;
                _calcEngine?.OnDateSystemChanged(this);
            }
        }

        public XLWorkbook SetUse1904DateSystem()
        {
            return SetUse1904DateSystem(true);
        }

        public XLWorkbook SetUse1904DateSystem(Boolean value)
        {
            Use1904DateSystem = value;
            return this;
        }

        public IXLWorksheet AddWorksheet()
        {
            ThrowIfDisposed();
            return Worksheets.Add();
        }

        public IXLWorksheet AddWorksheet(Int32 position)
        {
            ThrowIfDisposed();
            return Worksheets.Add(position);
        }

        public IXLWorksheet AddWorksheet(String sheetName)
        {
            ThrowIfDisposed();
            return Worksheets.Add(sheetName);
        }

        public IXLWorksheet AddWorksheet(String sheetName, Int32 position)
        {
            ThrowIfDisposed();
            return Worksheets.Add(sheetName, position);
        }

        public void AddWorksheet(DataSet dataSet)
        {
            ThrowIfDisposed();
            Worksheets.Add(dataSet);
        }

        public void AddWorksheet(IXLWorksheet worksheet)
        {
            ThrowIfDisposed();
            worksheet.CopyTo(this, worksheet.Name);
        }

        public IXLWorksheet AddWorksheet(DataTable dataTable)
        {
            ThrowIfDisposed();
            return Worksheets.Add(dataTable);
        }

        public IXLWorksheet AddWorksheet(DataTable dataTable, String sheetName)
        {
            ThrowIfDisposed();
            return Worksheets.Add(dataTable, sheetName);
        }

        public IXLWorksheet AddWorksheet(DataTable dataTable, String sheetName, String tableName)
        {
            ThrowIfDisposed();
            return Worksheets.Add(dataTable, sheetName, tableName);
        }

        private XLCalcEngine? _calcEngine;

        internal XLCalcEngine CalcEngine
        {
            get { return _calcEngine ??= new XLCalcEngine(CultureInfo.CurrentCulture, WrongArgumentCountAsErrorValue); }
        }

        public XLCellValue Evaluate(String expression)
        {
            ThrowIfDisposed();
            var formula = FormulaTransformation.AddTableBrackets(FormulaTransformation.FixLocalNames(expression), this, null);
            return CalcEngine.EvaluateFormula(formula, this, recursive: true).ToCellValue();
        }

        /// <summary>
        /// Force recalculation of all cell formulas.
        /// </summary>
        public void RecalculateAllFormulas()
        {
            ThrowIfDisposed();
            MarkAllFormulasDirty();
            CalcEngine.Recalculate(this, null);
        }

        /// <inheritdoc/>
        public void RecalculateAllFormulas(ICollection<IXLCell> failed)
        {
            ThrowIfDisposed();
            if (failed is null)
                throw new ArgumentNullException(nameof(failed));

            MarkAllFormulasDirty();
            CalcEngine.Recalculate(this, null, failed);
        }

        /// <inheritdoc/>
        public void RecalculateAllFormulas(ICollection<IXLCell> failed, ICollection<XLCalculationRecord> records)
        {
            ThrowIfDisposed();
            if (failed is null)
                throw new ArgumentNullException(nameof(failed));
            if (records is null)
                throw new ArgumentNullException(nameof(records));

            MarkAllFormulasDirty();
            CalcEngine.Recalculate(this, null, failed, records);
        }

        /// <inheritdoc/>
        public void RecalculateDirtyFormulas()
        {
            ThrowIfDisposed();
            CalcEngine.Recalculate(this, null);
        }

        /// <inheritdoc/>
        public void RecalculateDirtyFormulas(ICollection<IXLCell> failed)
        {
            ThrowIfDisposed();
            if (failed is null)
                throw new ArgumentNullException(nameof(failed));

            CalcEngine.Recalculate(this, null, failed);
        }

        /// <inheritdoc/>
        public void RecalculateDirtyFormulas(ICollection<IXLCell> failed, ICollection<XLCalculationRecord> records)
        {
            ThrowIfDisposed();
            if (failed is null)
                throw new ArgumentNullException(nameof(failed));
            if (records is null)
                throw new ArgumentNullException(nameof(records));

            CalcEngine.Recalculate(this, null, failed, records);
        }

        /// <inheritdoc/>
        public void MarkDependentsDirty(IXLRangeBase range)
        {
            ThrowIfDisposed();
            if (range is null)
                throw new ArgumentNullException(nameof(range));

            // A range of a deleted worksheet keeps its worksheet, so check that the workbook still has it.
            if (!WorksheetsInternal.TryGetWorksheet(range.Worksheet.Name, out var sheet) ||
                !ReferenceEquals(sheet, range.Worksheet) ||
                !range.RangeAddress.IsValid)
                throw new ArgumentException("The range is not a valid range of a worksheet of the workbook.", nameof(range));

            CalcEngine.MarkDependentsDirty(this, sheet, Area.FromRangeAddress(range.RangeAddress));
        }

        private void MarkAllFormulasDirty()
        {
            foreach (var sheet in WorksheetsInternal)
                sheet.Internals.CellsCollection.FormulaSlice.MarkDirty(Area.Full);
        }

        private static XLCalcEngine? _calcEngineExpr;

        private static XLCalcEngine CalcEngineExpr
        {
            get { return _calcEngineExpr ??= new XLCalcEngine(CultureInfo.InvariantCulture); }
        }

        /// <summary>
        /// Evaluate a formula and return a value. Formulas with references don't work and culture used for conversion is invariant.
        /// </summary>
        public static XLCellValue EvaluateExpr(String expression)
        {
            return CalcEngineExpr.EvaluateFormula(FormulaTransformation.FixLocalNames(expression)).ToCellValue();
        }

        /// <summary>
        /// Evaluate a formula and return a value. Use current culture.
        /// </summary>
        internal static XLCellValue EvaluateExprCurrent(String expression)
        {
            return new XLCalcEngine(CultureInfo.CurrentCulture).EvaluateFormula(FormulaTransformation.FixLocalNames(expression)).ToCellValue();
        }

        public String Author { get; set; }

        public Boolean LockStructure
        {
            get
            {
                ThrowIfDisposed();
                return Protection.IsProtected && !Protection.AllowedElements.HasFlag(XLWorkbookProtectionElements.Structure);
            }
            set
            {
                ThrowIfDisposed();
                if (!Protection.IsProtected)
                    throw new InvalidOperationException($"Enable workbook protection before setting the {nameof(LockStructure)} property");

                Protection.AllowElement(XLWorkbookProtectionElements.Structure, !value);
            }
        }

        public XLWorkbook SetLockStructure(Boolean value)
        {
            ThrowIfDisposed();
            LockStructure = value; return this;
        }

        public Boolean LockWindows
        {
            get
            {
                ThrowIfDisposed();
                return Protection.IsProtected && !Protection.AllowedElements.HasFlag(XLWorkbookProtectionElements.Windows);
            }
            set
            {
                ThrowIfDisposed();
                if (!Protection.IsProtected)
                    throw new InvalidOperationException($"Enable workbook protection before setting the {nameof(LockWindows)} property");

                Protection.AllowElement(XLWorkbookProtectionElements.Windows, !value);
            }
        }

        public XLWorkbook SetLockWindows(Boolean value)
        {
            ThrowIfDisposed();
            LockWindows = value;
            return this;
        }

        public Boolean IsPasswordProtected => Protection.IsPasswordProtected;
        public Boolean IsProtected => Protection.IsProtected;

        IXLWorkbookProtection IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements>.Protection
        {
            get
            {
                ThrowIfDisposed();
                return Protection;
            }
            set
            {
                ThrowIfDisposed();
                ArgumentNullException.ThrowIfNull(value);
                Protection = (XLWorkbookProtection)value;
            }
        }

        internal XLWorkbookProtection Protection
        {
            get
            {
                ThrowIfDisposed();
                return _workbookProtection; }
            [MemberNotNull(nameof(_workbookProtection))]
            set
            {
                ThrowIfDisposed();
                _workbookProtection = value.Clone().CastTo<XLWorkbookProtection>();
            }
        }

        public IXLWorkbookProtection Protect(Algorithm algorithm = DefaultProtectionAlgorithm)
        {
            ThrowIfDisposed();
            return Protection.Protect(algorithm);
        }

        public IXLWorkbookProtection Protect(XLWorkbookProtectionElements allowedElements)
        {
            ThrowIfDisposed();
            return Protection.Protect(allowedElements);
        }

        public IXLWorkbookProtection Protect(Algorithm algorithm, XLWorkbookProtectionElements allowedElements)
        {
            ThrowIfDisposed();
            return Protection.Protect(algorithm, allowedElements);
        }

        public IXLWorkbookProtection Protect(String password, Algorithm algorithm = DefaultProtectionAlgorithm)
        {
            ThrowIfDisposed();
            return Protect(password, algorithm, XLWorkbookProtectionElements.Windows);
        }

        public IXLWorkbookProtection Protect(String password, Algorithm algorithm, XLWorkbookProtectionElements allowedElements)
        {
            ThrowIfDisposed();
            return Protection.Protect(password, algorithm, allowedElements);
        }

        IXLElementProtection IXLProtectable.Protect(Algorithm algorithm)
        {
            ThrowIfDisposed();
            return Protect(algorithm);
        }

        IXLElementProtection IXLProtectable.Protect(string password, Algorithm algorithm)
        {
            ThrowIfDisposed();
            return Protect(password, algorithm);
        }

        IXLWorkbookProtection IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements>.Protect(XLWorkbookProtectionElements allowedElements)
        {
            ThrowIfDisposed();
            return Protect(allowedElements);
        }

        IXLWorkbookProtection IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements>.Protect(Algorithm algorithm, XLWorkbookProtectionElements allowedElements)
        {
            ThrowIfDisposed();
            return Protect(algorithm, allowedElements);
        }

        IXLWorkbookProtection IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements>.Protect(string password, Algorithm algorithm, XLWorkbookProtectionElements allowedElements)
        {
            ThrowIfDisposed();
            return Protect(password, algorithm, allowedElements);
        }

        public IXLWorkbookProtection Unprotect()
        {
            ThrowIfDisposed();
            return Protection.Unprotect();
        }

        public IXLWorkbookProtection Unprotect(String password)
        {
            ThrowIfDisposed();
            return Protection.Unprotect(password);
        }

        IXLElementProtection IXLProtectable.Unprotect()
        {
            ThrowIfDisposed();
            return Unprotect();
        }

        IXLElementProtection IXLProtectable.Unprotect(String password)
        {
            ThrowIfDisposed();
            return Unprotect(password);
        }

        /// <summary>
        /// Notify various component of a workbook that sheet has been added.
        /// </summary>
        internal void NotifyWorksheetAdded(XLWorksheet newSheet)
        {
            ThrowIfDisposed();
            // A calculation engine that does not exist yet has no state to purge.
            _calcEngine?.OnAddedSheet(newSheet);
        }

        /// <summary>
        /// Notify various component of a workbook that sheet is about to be removed.
        /// </summary>
        internal void NotifyWorksheetDeleting(XLWorksheet sheet)
        {
            ThrowIfDisposed();
            _calcEngine?.OnDeletingSheet(sheet);
        }

        /// <summary>
        /// Notify various component of a workbook that sheet has changed its position.
        /// </summary>
        internal void NotifyWorksheetMoved(XLWorksheet sheet)
        {
            ThrowIfDisposed();
            _calcEngine?.OnMovedSheet(sheet);
        }

        public override string ToString()
        {
            ThrowIfDisposed();
            switch (_loadSource)
            {
                case XLLoadSource.New:
                    return "XLWorkbook(new)";

                case XLLoadSource.File:
                    return String.Format("XLWorkbook({0})", OriginalFile);

                case XLLoadSource.Stream:
                    return String.Format("XLWorkbook({0})", _originalFile ?? OriginalStream.ToString());

                default:
                    throw new NotImplementedException();
            }
        }

        internal XLCellFormat Format
        {
            get
            {
                ThrowIfDisposed();
                return XLCellFormat.ForWorkbook(this);
            }
        }

        private void ThrowIfDisposed()
        {
            if (_disposed)
                throw new ObjectDisposedException(nameof(XLWorkbook));
        }
    }
}
