using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.IO;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Loading;

[TestFixture]
[Issue("330")]
internal class StrictFormatTests
{
    private const string MainNs = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    private const string DrawingNs = "http://purl.oclc.org/ooxml/drawingml/main";
    private const string CompatibilityNs = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string VmlNs = "urn:schemas-microsoft-com:vml";
    private const string ExcelFile = @"TryToLoad\LO\xlsx\universal-content-strict.xlsx";

    [Test]
    public void Strict_file_of_excel_is_loaded_and_saved()
    {
        using var stream = OpenResource(ExcelFile);
        using var wb = new XLWorkbook(stream);
        AssertContent(wb);
        Assert.AreEqual(11, wb.Worksheet(1).Cell("C4").CachedValue);
        using var saved = PackageEditor.Save(wb);

        Assert.IsEmpty(StrictPackage.GetStrictParts(saved));
        using var reloaded = new XLWorkbook(saved);
        AssertContent(reloaded);

        static void AssertContent(XLWorkbook wb)
        {
            CollectionAssert.AreEqual(new[] { "Sheet1", "Sheet2" }, wb.Worksheets.Select(ws => ws.Name));
            var ws = wb.Worksheet("Sheet1");
            Assert.AreEqual(1, ws.Cell("A1").Value);
            Assert.AreEqual("2*3", ws.Cell("C1").FormulaA1);
            Assert.AreEqual("E2:F3", ws.MergedRanges.Single().RangeAddress.ToString());

            Assert.AreEqual("Test", ws.Cell("H3").GetComment().Text);
        }
    }

    [TestCase(@"TryToLoad\AllShapes.xlsx")]
    [TestCase(@"TryToLoad\CommentAndButton.xlsx")]
    [TestCase(@"TryToLoad\CommentsWithColorNamesAndIndexes.xlsx")]
    [TestCase(@"TryToLoad\InvalidColors.xlsx")]
    [TestCase(@"TryToLoad\TemplateWithTableSourcePivotTables.xlsx")]
    [TestCase(@"Other\Charts\PreserveCharts\inputfile.xlsx")]
    [TestCase(@"Other\ExternalLinks\WorkbookWithExternalLink.xlsx")]
    [TestCase(@"Other\PivotTableReferenceFiles\ChartsheetAndPivotTable.xlsx")]
    [TestCase(@"Other\Shapes\sheet-with-form-controls-input.xlsx")]
    [TestCase(@"Examples\PivotTables\PivotTables.xlsx")]
    [TestCase(@"Examples\Styles\StyleBorder.xlsx")]
    public void Save_of_strict_file_is_the_same_as_save_of_transitional_file(string resource)
    {
        using var transitional = OpenResource(resource);
        using var strict = StrictPackage.FromTransitional(transitional);
        Assert.IsNotEmpty(StrictPackage.GetStrictParts(strict));

        using var expected = Save(transitional);
        using var actual = Save(strict);

        Assert.IsEmpty(StrictPackage.GetStrictParts(actual));
        var expectedParts = ReadParts(expected);
        var actualParts = ReadParts(actual);
        CollectionAssert.AreEquivalent(expectedParts.Keys, actualParts.Keys);
        foreach (var (name, content) in expectedParts)
            Assert.AreEqual(content, actualParts[name], name);

        static MemoryStream Save(Stream package)
        {
            using var wb = new XLWorkbook(package);
            return PackageEditor.Save(wb, validate: false);
        }
    }

    [Test]
    public void Iso_dates_of_strict_file_are_dates()
    {
        using var strict = CreateStrictFile();
        PackageEditor.Edit(strict, "xl/worksheets/sheet1.xml", xml => xml.Replace(
            "<x:sheetData>",
            "<x:sheetData><x:row r=\"1\"><x:c r=\"C1\" t=\"d\"><x:v>1990-01-01</x:v></x:c><x:c r=\"D1\" t=\"d\"><x:v>2024-02-29T13:30:15.5</x:v></x:c><x:c r=\"E1\" t=\"d\"><x:v>18:00:00</x:v></x:c></x:row>"));

        using var wb = new XLWorkbook(strict);
        var ws = wb.Worksheet(1);
        Assert.AreEqual(new DateTime(1990, 1, 1), ws.Cell("C1").GetDateTime());
        Assert.AreEqual(new DateTime(2024, 2, 29, 13, 30, 15, 500), ws.Cell("D1").GetDateTime());
        Assert.AreEqual(TimeSpan.FromHours(18), ws.Cell("E1").GetTimeSpan());
        using var saved = PackageEditor.Save(wb);
        CollectionAssert.Contains(PackageEditor.ReadElements(saved, "xl/worksheets/sheet1.xml", "v"), "<v>32874</v>");
    }

    // ECMA-376 Part 1, 18.17.4.1: the first day of the full date range is 1899-12-30, and 1900 is not a leap year.
    [TestCase("0", "[h]:mm", "1899-12-30T18:00:00", 0.75)]
    [TestCase("0", "h:mm", "1899-12-30T18:00:00", 0.75)]
    [TestCase("false", "[h]:mm", "1899-12-31T06:00:00", 1.25)]
    [TestCase("0", "[h]:mm", "1900-01-01", 2)]
    [TestCase("0", "[h]:mm", "1900-02-28T12:00:00", 60.5)]
    [TestCase("0", "[h]:mm", "1900-03-01", 61)]
    // The compatible date range starts one day later, and it has the day 1900-02-29.
    [TestCase("1", "[h]:mm", "1899-12-30T18:00:00", 0.75)]
    [TestCase("1", "[h]:mm", "1899-12-31T06:00:00", 0.25)]
    [TestCase("1", "[h]:mm", "1900-01-01", 1)]
    [TestCase("1", "[h]:mm", "1900-02-28T12:00:00", 59.5)]
    [TestCase("1", "[h]:mm", "1900-03-01", 61)]
    // A date keeps its day in each date range. A saved serial number is always in the compatible date range.
    [TestCase("0", "yyyy-mm-dd", "1899-12-30T18:00:00", 0.75)]
    [TestCase("0", "yyyy-mm-dd", "1899-12-31T06:00:00", 0.25)]
    [TestCase("0", "yyyy-mm-dd", "1900-01-01", 1)]
    [TestCase("0", "yyyy-mm-dd", "1900-02-28", 59)]
    [TestCase("0", "yyyy-mm-dd", "1900-03-01", 61)]
    [TestCase("1", "yyyy-mm-dd", "1900-01-01", 1)]
    [TestCase("1", "yyyy-mm-dd", "1900-02-28", 59)]
    [TestCase("1", "yyyy-mm-dd", "1900-03-01", 61)]
    [TestCase("0", "yyyy-mm-dd", "2024-02-29T12:00:00", 45351.5)]
    // The compatible date range has the day 1900-02-29.
    [TestCase("1", "yyyy-mm-dd", "1900-02-29", 60)]
    [TestCase("1", "yyyy-mm-dd", "1900-02-29T12:00:00Z", 60.5)]
    [TestCase("1", "[h]:mm", "1900-02-29T12:00:00", 60.5)]
    // An elapsed time in a later section also shows a duration.
    [TestCase("0", "[=0]0;[h]:mm", "1899-12-31T06:00:00", 1.25)]
    // A format with a day or a year shows a date.
    [TestCase("0", "hh:mm dd/mm/yyyy", "1900-01-01T12:00:00", 1.5)]
    // ECMA-376 does not define a duration. According to the source code of openpyxl, Excel writes it.
    [TestCase("0", "[h]:mm", "PT30H", 1.25)]
    public void Iso_date_has_the_serial_number_of_the_date_range(string dateCompatibility, string numberFormat, string isoDate, double serialNumber)
    {
        AssertIsoDate(dateCompatibility, false, numberFormat, isoDate, serialNumber, serialNumber);
    }

    [TestCase("[h]:mm:ss", "1904-01-01T18:00:00", 0.75, 0.75)]
    [TestCase("[h]:mm:ss", "1904-01-02T06:00:00", 1.25, 1.25)]
    [TestCase("h:mm", "1899-12-30T18:00:00", 0.75, 0.75)]
    [TestCase("[h]:mm:ss", "1899-12-30T18:00:00", 0.75, 0.75)]
    [TestCase("yyyy-mm-dd", "1904-01-01", 1462, 0)]
    [TestCase("yyyy-mm-dd", "2024-02-29T12:00:00", 45351.5, 43889.5)]
    public void Iso_date_has_the_serial_number_of_the_1904_date_system(string numberFormat, string isoDate, double serialNumber, double savedNumber)
    {
        AssertIsoDate("0", true, numberFormat, isoDate, serialNumber, savedNumber);
    }

    [Test]
    public void Iso_date_before_the_date_system_is_text(
        [Values("yyyy-mm-dd", "h:mm", "[h]:mm")] string numberFormat,
        [Values("1899-12-29", "0001-01-01T06:00:00", "1903-12-31T18:00:00", "1899-12-31T06:00:00")] string isoDate)
    {
        AssertText("0", isoDate.StartsWith("1903") || isoDate.StartsWith("1899-12-31"), numberFormat, isoDate);
    }

    [TestCase("0", false, "1900-02-29")]
    [TestCase("1", true, "1900-02-29")]
    [TestCase("1", false, "1900-02-29x")]
    [TestCase("0", false, "2023-02-29")]
    [TestCase("0", false, "yesterday")]
    [TestCase("0", false, "+02:00")]
    [TestCase("0", false, "Z")]
    [TestCase("0", false, "1E+999")]
    [TestCase("0", false, "99999999")]
    [TestCase("0", false, "-99999999")]
    [TestCase("0", true, "99999999")]
    [TestCase("0", true, "-99999999")]
    public void Date_cell_of_strict_file_without_a_date_is_text(string dateCompatibility, bool use1904DateSystem, string text)
    {
        AssertText(dateCompatibility, use1904DateSystem, "yyyy-mm-dd", text);
    }

    [TestCase("hh:mm dd/mm/yyyy")]
    [TestCase("yyyy")]
    [TestCase("0.00")]
    public void Iso_date_is_date_if_the_format_is_not_only_a_time(string numberFormat)
    {
        using var strict = CreateFileWithIsoDate("0", false, numberFormat, "2024-02-29T13:30");
        using var wb = new XLWorkbook(strict);
        Assert.AreEqual(new DateTime(2024, 2, 29, 13, 30, 0), wb.Worksheet(1).Cell("A1").Value);
    }

    [Test]
    public void Xml_part_with_a_different_extension_is_converted([Values] bool hasDefaultContentType)
    {
        using var strict = CreateStrictFile();
        using (var archive = new ZipArchive(strict, ZipArchiveMode.Update, leaveOpen: true))
        {
            var part = archive.GetEntry("xl/styles.xml")!;
            using (var source = part.Open())
            using (var target = archive.CreateEntry("xl/styles.part").Open())
                source.CopyTo(target);

            part.Delete();
        }

        const string contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
        PackageEditor.Edit(strict, "xl/_rels/workbook.xml.rels", xml => xml.Replace("styles.xml", "styles.part"));
        PackageEditor.Edit(strict, "[Content_Types].xml", xml => hasDefaultContentType
            ? Regex.Replace(xml, "<Override[^>]*/xl/styles.xml[^>]*>", "").Replace("</Types>", $"<Default Extension=\"part\" ContentType=\"{contentType}\"/></Types>")
            : xml.Replace("/xl/styles.xml", "/xl/styles.part"));

        using var wb = new XLWorkbook(strict);

        Assert.AreEqual(XLBorderStyleValues.Thick, wb.Worksheet(1).Cell("A1").Style.Border.LeftBorder);
        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(StrictPackage.GetStrictParts(saved));
    }

    [Test]
    public void Leap_day_of_1900_keeps_its_serial_number([Values(60, 60.25)] double serialNumber)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = serialNumber;
        cell.Style.NumberFormat.Format = "yyyy-mm-dd";
        using var first = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(first);
        Assert.AreEqual(XLDataType.DateTime, loaded.Worksheet(1).Cell("A1").DataType);
        Assert.AreEqual(serialNumber + 1, loaded.Worksheet(1).Evaluate("A1+1"));

        using var second = PackageEditor.Save(loaded);

        Assert.AreEqual(
            FormattableString.Invariant($"<v>{serialNumber}</v>"),
            PackageEditor.ReadElements(second, "xl/worksheets/sheet1.xml", "v").Single());
    }

    [Test]
    public void Failed_load_does_not_close_strict_stream_and_file()
    {
        using var strict = CreateStrictFile();
        PackageEditor.Edit(strict, "xl/workbook.xml", xml => "<!DOCTYPE a>" + xml[(xml.IndexOf("?>") + 2)..]);
        Assert.Catch(() => new XLWorkbook(strict));
        Assert.True(strict.CanRead);

        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, strict.ToArray());
        Assert.Catch(() => new XLWorkbook(file.Path));
        Assert.Catch(() => XLWorkbook.OpenFromTemplate(file.Path));
        using var exclusive = new FileStream(file.Path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        Assert.AreEqual(strict.Length, exclusive.Length);
    }

    [Test]
    public void Load_does_not_change_strict_file_and_save_writes_transitional_file()
    {
        using var file = new TemporaryFile();
        using (var strict = CreateStrictFile())
            File.WriteAllBytes(file.Path, strict.ToArray());

        var original = File.ReadAllBytes(file.Path);
        using (var wb = new XLWorkbook(file.Path))
        {
            Assert.AreEqual($"XLWorkbook({file.Path})", wb.ToString());
            Assert.AreEqual(original, File.ReadAllBytes(file.Path));

            wb.Worksheet(1).Cell("A1").Value = "first save";
            wb.Save(true);
            AssertFile("first save");

            wb.Worksheet(1).Cell("A1").Value = "second save";
            wb.Save(true);
            AssertFile("second save");
        }

        void AssertFile(string expected)
        {
            using var stream = new MemoryStream(File.ReadAllBytes(file.Path));
            Assert.IsEmpty(StrictPackage.GetStrictParts(stream));
            using var wb = new XLWorkbook(stream);
            Assert.AreEqual(expected, wb.Worksheet(1).Cell("A1").Value);
            Assert.AreEqual(XLBorderStyleValues.Thick, wb.Worksheet(1).Cell("A1").Style.Border.LeftBorder);

            // The strict file has the VML shape of the comment only in a choice.
            Assert.AreEqual(XLColor.Red, wb.Worksheet(1).Cell("A2").GetComment().Style.ColorsAndLines.FillColor);
        }
    }

    [Test]
    public void Load_does_not_change_strict_stream_and_save_writes_transitional_file([Values] bool saveAs)
    {
        using var stream = CreateStrictFile();
        var original = stream.ToArray();
        using var wb = new XLWorkbook(stream);
        Assert.AreEqual(original, stream.ToArray());

        for (var i = 1; i <= 2; ++i)
        {
            wb.Worksheet(1).Cell("A1").Value = i;
            if (saveAs)
                wb.SaveAs(stream, true);
            else
                wb.Save(true);

            Assert.IsEmpty(StrictPackage.GetStrictParts(stream));
            using var reloaded = new XLWorkbook(stream);
            Assert.AreEqual(i, reloaded.Worksheet(1).Cell("A1").Value);
        }
    }

    [Test]
    public async Task Strict_stream_that_cannot_seek_is_loaded()
    {
        using var strict = CreateStrictFile();
        using var wb = await XLWorkbook.LoadAsync(new ForwardOnlyReadStream(strict.ToArray()));

        Assert.AreEqual("text", wb.Worksheet(1).Cell("A1").Value);
        Assert.Throws<InvalidOperationException>(() => wb.Save());
        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(StrictPackage.GetStrictParts(saved));
    }

    [Test]
    public void Strict_file_can_be_a_template()
    {
        using var file = new TemporaryFile();
        using (var strict = CreateStrictFile())
            File.WriteAllBytes(file.Path, strict.ToArray());

        using var wb = XLWorkbook.OpenFromTemplate(file.Path);

        Assert.AreEqual("text", wb.Worksheet(1).Cell("A1").Value);
        Assert.AreEqual("XLWorkbook(new)", wb.ToString());
        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(StrictPackage.GetStrictParts(saved));
    }

    [Test]
    public void Parts_that_the_converter_cannot_convert_keep_their_bytes_and_other_encodings_are_converted()
    {
        // The first part has no valid XML, and the second part has only a URL in the text of a file that is not XML.
        // The converter cannot read the parts with a DTD and with an element that is not closed. The content of a choice
        // at the root can have two elements, a text or no element, so it is not a document.
        var parts = new Dictionary<string, byte[]>
        {
            ["custom.xml"] = Encoding.UTF8.GetBytes("<a><b></a>"),
            ["data.bin"] = Encoding.UTF8.GetBytes(DrawingNs),
            ["dtd.xml"] = Encoding.UTF8.GetBytes($"<!DOCTYPE a><a xmlns=\"{DrawingNs}\"/>"),
            ["open.xml"] = Encoding.UTF8.GetBytes($"<a xmlns=\"{DrawingNs}\"><b/>"),
            ["two.xml"] = GetRootChoice("<a/><b/>"),
            ["text.xml"] = GetRootChoice("a"),
            ["empty.xml"] = GetRootChoice(""),
            ["little.xml"] = GetUtf16(Encoding.Unicode),
            ["big.xml"] = GetUtf16(Encoding.BigEndianUnicode),
        };
        using var strict = new MemoryStream();
        using (var archive = new ZipArchive(strict, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, content) in parts)
            {
                using var part = archive.CreateEntry(name).Open();
                part.Write(content);
            }
        }

        using var transitional = new MemoryStream();
        StrictPackageConverter.WriteTransitional(strict, transitional);

        using var converted = new ZipArchive(transitional);
        foreach (var name in new[] { "custom.xml", "data.bin", "dtd.xml", "open.xml", "two.xml", "text.xml", "empty.xml" })
            Assert.AreEqual(parts[name], Read(name), name);

        foreach (var name in new[] { "little.xml", "big.xml" })
            Assert.AreEqual("http://schemas.openxmlformats.org/drawingml/2006/main", XElement.Load(new MemoryStream(Read(name))).Name.NamespaceName);

        static byte[] GetRootChoice(string content) => Encoding.UTF8.GetBytes(
            $"<mc:AlternateContent xmlns:mc=\"{CompatibilityNs}\" xmlns:v=\"{VmlNs}\" xmlns:s=\"{MainNs}\"><mc:Choice Requires=\"v\">{content}</mc:Choice></mc:AlternateContent>");

        static byte[] GetUtf16(Encoding encoding) => [.. encoding.GetPreamble(), .. encoding.GetBytes($"<a xmlns=\"{DrawingNs}\"/>")];

        byte[] Read(string name)
        {
            using var part = converted.GetEntry(name)!.Open();
            using var content = new MemoryStream();
            part.CopyTo(content);
            return content.ToArray();
        }
    }

    [TestCase("spreadsheetml/main", "spreadsheetml/2006/main")]
    [TestCase("drawingml/spreadsheetDrawing", "drawingml/2006/spreadsheetDrawing")]
    [TestCase("officeDocument/relationships", "officeDocument/2006/relationships")]
    [TestCase("officeDocument/docPropsVTypes", "officeDocument/2006/docPropsVTypes")]
    [TestCase("officeDocument/extendedProperties", "officeDocument/2006/extended-properties")]
    [TestCase("officeDocument/customProperties", "officeDocument/2006/custom-properties")]
    [TestCase("officeDocument/relationships/worksheet", "officeDocument/2006/relationships/worksheet")]
    [TestCase("officeDocument/relationships/customXml", "officeDocument/2006/relationships/customXml")]
    [TestCase("officeDocument/relationships/extendedProperties", "officeDocument/2006/relationships/extended-properties")]
    [TestCase("officeDocument/relationships/customProperties", "officeDocument/2006/relationships/custom-properties")]
    [TestCase("officeDocument/relationships/metadata/thumbnail", "package/2006/relationships/metadata/thumbnail")]
    public void Strict_uri_has_a_transitional_uri(string strict, string transitional)
    {
        Assert.AreEqual("http://schemas.openxmlformats.org/" + transitional, StrictPartConverter.ToTransitionalUri(StrictPackage.StrictNamespaceStart + strict));
    }

    [TestCase("http://schemas.microsoft.com/office/spreadsheetml/2009/9/main")]
    [TestCase("http://purl.org/dc/terms/")]
    [TestCase("http://purl.oclc.org/ooxml/other")]
    public void Other_uri_stays_as_it_is(string uri)
    {
        Assert.AreEqual(uri, StrictPartConverter.ToTransitionalUri(uri));
    }

    // A percentage of DrawingML is in thousandths of a percent.
    [TestCase("<a:alpha val='50%'/>", "<a:alpha val='50000'/>")]
    [TestCase("<a:gs pos='33.333%'/>", "<a:gs pos='33333'/>")]
    [TestCase("<a:fillToRect t='-80%' b='180%'/>", "<a:fillToRect t='-80000' b='180000'/>")]
    [TestCase("<a:rPr baseline='30%' spc='1.5pt'/>", "<a:rPr baseline='30000' spc='150'/>")]
    [TestCase("<a:miter lim='800%'/>", "<a:miter lim='800000'/>")]
    // A length without a unit is in EMU.
    [TestCase("<a:off x='1.5in' y='-1cm'/>", "<a:off x='1371600' y='-360000'/>")]
    [TestCase("<a:bodyPr lIns='1mm' tIns='1pt' rIns='1pc' bIns='1pi'/>", "<a:bodyPr lIns='36000' tIns='12700' rIns='152400' bIns='152400'/>")]
    [TestCase("<xdr:colOff>0.5in</xdr:colOff>", "<xdr:colOff>457200</xdr:colOff>")]
    // A percentage of a chart is in percents.
    [TestCase("<c:gapWidth val='150%'/>", "<c:gapWidth val='150'/>")]
    [TestCase("<c:numFmt formatCode='0%'/>", "<c:numFmt formatCode='0%'/>")]
    [TestCase("<a:graphicData uri='http://purl.oclc.org/ooxml/drawingml/chart'/>", "<a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/chart'/>")]
    // These values are text or the name of a guide.
    [TestCase("<xdr:cNvPr name='50%' descr='1in'/>", "<xdr:cNvPr name='50%' descr='1in'/>")]
    [TestCase("<a:pt x='hc' y='begin'/>", "<a:pt x='hc' y='begin'/>")]
    [TestCase("<a:off x='99999999999in' y='x%'/>", "<a:off x='99999999999in' y='x%'/>")]
    [TestCase("<a:t>50% 1in</a:t>", "<a:t>50% 1in</a:t>")]
    public void Values_of_drawing_are_converted(string strict, string transitional)
    {
        AssertPart(
            Root(strict),
            Root(transitional).Replace("http://purl.oclc.org/ooxml/drawingml/", "http://schemas.openxmlformats.org/drawingml/2006/"));

        static string Root(string content) =>
            $"<r xmlns:a='{DrawingNs}' xmlns:c='http://purl.oclc.org/ooxml/drawingml/chart' xmlns:xdr='http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing'>{content}</r>";
    }

    // The content of the choice that requires VML is the content of a transitional file.
    [TestCase("<mc:AlternateContent><mc:Choice Requires='v'><legacyDrawing/></mc:Choice></mc:AlternateContent><b/>", "<legacyDrawing/><b/>")]
    [TestCase("<mc:AlternateContent> <mc:Choice Requires=' v '><b><c/></b></mc:Choice><mc:Fallback><d><e/></d><f/></mc:Fallback></mc:AlternateContent><g/>", " <b><c/></b><g/>")]
    [TestCase("<mc:AlternateContent><mc:Choice Requires='v'/><mc:Fallback><b/></mc:Fallback></mc:AlternateContent><c/>", "<c/>")]
    [TestCase("<mc:AlternateContent><mc:Choice Requires='v'/><mc:Fallback/></mc:AlternateContent><c/>", "<c/>")]
    [TestCase("<mc:AlternateContent></mc:AlternateContent><b/>", "<b/>")]
    // The readers and Excel know the other choices.
    [TestCase("<mc:AlternateContent/>", "<mc:AlternateContent/>")]
    [TestCase("<mc:AlternateContent mc:Ignorable='v'><mc:Choice Requires='x'><b/></mc:Choice><mc:Fallback><c/></mc:Fallback></mc:AlternateContent>", "<mc:AlternateContent mc:Ignorable='v'><mc:Choice Requires='x'><b/></mc:Choice><mc:Fallback><c/></mc:Fallback></mc:AlternateContent>")]
    [TestCase("<mc:AlternateContent><mc:Choice Requires='v'><mc:AlternateContent><mc:Choice Requires='x'><b/></mc:Choice></mc:AlternateContent></mc:Choice><mc:Fallback><c/></mc:Fallback></mc:AlternateContent>", "<mc:AlternateContent><mc:Choice Requires='x'><b/></mc:Choice></mc:AlternateContent>")]
    [TestCase("<mc:AlternateContent><mc:Choice Requires='x'><mc:AlternateContent><mc:Choice Requires='v'><b/></mc:Choice></mc:AlternateContent></mc:Choice></mc:AlternateContent>", "<mc:AlternateContent><mc:Choice Requires='x'><b/></mc:Choice></mc:AlternateContent>")]
    public void Choice_that_requires_vml_replaces_alternate_content(string strict, string transitional)
    {
        AssertPart(Root(strict, MainNs), Root(transitional, PackageEditor.Main));

        static string Root(string content, string ns) =>
            $"<worksheet xmlns='{ns}' xmlns:mc='{CompatibilityNs}' xmlns:v='{VmlNs}' xmlns:x='urn:x'>{content}</worksheet>";
    }

    [Test]
    public void Text_and_other_nodes_are_kept()
    {
        var strict = $"<!--c--><?p data?><t xmlns='{MainNs}' xml:space='preserve'> a&#13;\n&lt;<![CDATA[ <b> ]]></t>";
        AssertPart(strict, strict.Replace(MainNs, PackageEditor.Main));
    }

    [Test]
    public void Conformance_of_strict_workbook_is_removed()
    {
        AssertPart(
            $"<workbook xmlns='{MainNs}' conformance='strict'><workbookPr dateCompatibility='0' date1904='1'/></workbook>",
            $"<workbook xmlns='{PackageEditor.Main}'><workbookPr dateCompatibility='0' date1904='1'/></workbook>");
    }

    // A value of the content uses the prefix, so the declaration must stay. The inner declaration applies.
    [TestCase("xmlns:x='urn:x'", "", "", "xmlns:x='urn:x'")]
    [TestCase("", "xmlns:x='urn:x'", "", "xmlns:x='urn:x'")]
    [TestCase("xmlns:x='urn:1'", "xmlns:x='urn:2'", "", "xmlns:x='urn:2'")]
    [TestCase("xmlns:x='urn:1'", "xmlns:x='urn:2'", "xmlns:x='urn:3'", "xmlns:x='urn:3'")]
    [TestCase("xmlns:x='http://purl.oclc.org/ooxml/drawingml/main'", "", "", "xmlns:x='http://schemas.openxmlformats.org/drawingml/2006/main'")]
    public void Content_of_vml_choice_keeps_the_namespaces_of_the_replaced_elements(string alternateContent, string choice, string content, string expected)
    {
        AssertPart(
            $"<r xmlns:mc='{CompatibilityNs}' xmlns:v='{VmlNs}'><mc:AlternateContent {alternateContent}><mc:Choice Requires='v' {choice}><a {content} mc:Ignorable='x'><b/></a><mc:AlternateContent {content}><mc:Choice Requires='x'><c/></mc:Choice></mc:AlternateContent></mc:Choice></mc:AlternateContent><d/></r>",
            $"<r xmlns:mc='{CompatibilityNs}' xmlns:v='{VmlNs}'><a {expected} mc:Ignorable='x'><b/></a><mc:AlternateContent {expected}><mc:Choice Requires='x'><c/></mc:Choice></mc:AlternateContent><d/></r>");
    }

    [Test]
    public void Content_of_vml_choice_keeps_the_default_namespace()
    {
        AssertPart(
            $"<x:r xmlns:x='{MainNs}' xmlns:mc='{CompatibilityNs}' xmlns:v='{VmlNs}'><mc:AlternateContent xmlns='{MainNs}'><mc:Choice Requires='v'><a/></mc:Choice></mc:AlternateContent></x:r>",
            $"<x:r xmlns:x='{PackageEditor.Main}' xmlns:mc='{CompatibilityNs}' xmlns:v='{VmlNs}'><a xmlns='{PackageEditor.Main}'/></x:r>");
    }

    private static void AssertPart(string strict, string transitional)
    {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(strict));
        using var target = new MemoryStream();
        StrictPartConverter.Convert(source, target);

        // The XDocument has the same text for a different quotation mark or prefix declaration.
        target.Position = 0;
        var actual = XDocument.Load(target, System.Xml.Linq.LoadOptions.PreserveWhitespace);
        var expected = XDocument.Parse(transitional, System.Xml.Linq.LoadOptions.PreserveWhitespace);
        Assert.AreEqual(expected.ToString(System.Xml.Linq.SaveOptions.DisableFormatting), actual.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
    }

    private static void AssertText(string dateCompatibility, bool use1904DateSystem, string numberFormat, string text)
    {
        using var strict = CreateFileWithIsoDate(dateCompatibility, use1904DateSystem, numberFormat, text);
        using var wb = new XLWorkbook(strict);
        Assert.AreEqual(text, wb.Worksheet(1).Cell("A1").Value);
        using var saved = PackageEditor.Save(wb);
        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual(text, reloaded.Worksheet(1).Cell("A1").Value);
    }

    private static void AssertIsoDate(string dateCompatibility, bool use1904DateSystem, string numberFormat, string isoDate, double serialNumber, double savedNumber)
    {
        using var strict = CreateFileWithIsoDate(dateCompatibility, use1904DateSystem, numberFormat, isoDate);
        using var wb = new XLWorkbook(strict);
        Assert.AreEqual(serialNumber, wb.Worksheet(1).Cell("A1").Value.GetUnifiedNumber());

        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(PackageEditor.Read(saved, "xl/workbook.xml").Descendants().Attributes("dateCompatibility"));
        CollectionAssert.AreEqual(
            new[] { FormattableString.Invariant($"<v>{savedNumber}</v>") },
            PackageEditor.ReadElements(saved, "xl/worksheets/sheet1.xml", "v"));
        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual(serialNumber, reloaded.Worksheet(1).Cell("A1").Value.GetUnifiedNumber());
    }

    private static MemoryStream CreateFileWithIsoDate(string dateCompatibility, bool use1904DateSystem, string numberFormat, string isoDate)
    {
        using var wb = new XLWorkbook { Use1904DateSystem = use1904DateSystem };
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = "text";
        cell.Style.NumberFormat.Format = numberFormat;
        using var transitional = PackageEditor.Save(wb);
        var strict = StrictPackage.FromTransitional(transitional);
        PackageEditor.Edit(strict, "xl/workbook.xml", xml => xml.Replace("dateCompatibility=\"0\"", $"dateCompatibility=\"{dateCompatibility}\""));
        PackageEditor.Edit(strict, "xl/worksheets/sheet1.xml", xml => xml.Replace("t=\"s\"><x:v>0<", $"t=\"d\"><x:v>{isoDate}<"));
        return strict;
    }

    private static MemoryStream CreateStrictFile()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "text";
        ws.Cell("A1").Style.Border.LeftBorder = XLBorderStyleValues.Thick;
        ws.Cell("A2").GetComment().AddText("comment");
        ws.Cell("A2").GetComment().Style.ColorsAndLines.FillColor = XLColor.Red;
        using var transitional = PackageEditor.Save(wb);
        return StrictPackage.FromTransitional(transitional);
    }

    private static MemoryStream OpenResource(string path)
    {
        using var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(path));
        var stream = new MemoryStream();
        resource.CopyTo(stream);
        stream.Position = 0;
        return stream;
    }

    /// <summary>
    /// Read the text of the parts without the part of the core properties, which has the time of the save.
    /// </summary>
    private static Dictionary<string, string> ReadParts(MemoryStream package)
    {
        var parts = new Dictionary<string, string>();
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        foreach (var entry in archive.Entries.Where(entry => !entry.FullName.StartsWith("docProps/core") && entry.Name != ".rels"))
        {
            using var stream = entry.Open();
            if (entry.Name.EndsWith(".xml") || entry.Name.EndsWith(".rels"))
            {
                parts.Add(entry.FullName, XElement.Load(stream).ToString());
            }
            else
            {
                using var reader = new StreamReader(stream, Encoding.Latin1);
                parts.Add(entry.FullName, reader.ReadToEnd());
            }
        }

        return parts;
    }
}
