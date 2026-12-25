using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Saving;

/// <summary>
/// A save writes the signed parts again, so the saved package must not have a digital signature.
/// </summary>
[TestFixture]
[Issue("344")]
internal class DigitalSignatureTests
{
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    private static readonly string[] SignatureParts =
    [
        "_xmlsignatures/origin.sigs",
        "_xmlsignatures/_rels/origin.sigs.rels",
        "_xmlsignatures/sig1.xml",
        "_xmlsignatures/_rels/sig1.xml.rels",
        "_xmlsignatures/sig2.xml",
        "package/certificate/cert1.cer"
    ];

    private static readonly string[] VbaParts =
    [
        "xl/vbaProject.bin",
        "xl/_rels/vbaProject.bin.rels",
        "xl/vbaProjectSignature.bin"
    ];

    [Test]
    public void Save_to_the_source_removes_the_signature([Values] bool isFile, [Values] bool hasChange)
    {
        using var stream = CreateSignedFile();
        using var file = CreateTemporaryFile();
        File.WriteAllBytes(file.Path, stream.ToArray());
        using var wb = isFile ? new XLWorkbook(file.Path) : new XLWorkbook(stream);
        if (hasChange)
            wb.Worksheet(1).Cell("A1").Value = "changed";

        wb.Save(true);
        AssertNoSignature(Read());

        // The second save starts from the package without the signature.
        wb.Save(true);
        AssertNoSignature(Read());

        MemoryStream Read() => isFile ? new MemoryStream(File.ReadAllBytes(file.Path)) : stream;
    }

    [Test]
    public void Save_to_a_different_target_removes_the_signature_only_from_the_target([Values] bool fromFile, [Values] bool toFile)
    {
        using var stream = CreateSignedFile();
        var original = stream.ToArray();
        using var source = CreateTemporaryFile();
        using var target = CreateTemporaryFile();
        File.WriteAllBytes(source.Path, original);
        using var wb = fromFile ? new XLWorkbook(source.Path) : new XLWorkbook(stream);

        using var saved = new MemoryStream();
        if (toFile)
        {
            wb.SaveAs(target.Path, true);
            saved.Write(File.ReadAllBytes(target.Path));
        }
        else
        {
            wb.SaveAs(saved, true);
        }

        AssertNoSignature(saved);
        Assert.AreEqual(original, fromFile ? File.ReadAllBytes(source.Path) : stream.ToArray());
    }

    /// <summary>
    /// The save makes the package in memory for a stream that can only write.
    /// </summary>
    [Test]
    public async Task Asynchronous_save_removes_the_signature([Values] bool canOnlyWrite)
    {
        using var stream = CreateSignedFile();
        using var wb = await XLWorkbook.LoadAsync(stream);
        using var saved = new MemoryStream();
        using var writeOnlyStream = new WriteOnlyStream { AllowSynchronousIO = false };
        await wb.SaveAsAsync(canOnlyWrite ? writeOnlyStream : saved);
        AssertNoSignature(canOnlyWrite ? writeOnlyStream.GetWrittenBytes() : saved);
    }

    [Test]
    public void Workbook_from_a_signed_template_has_no_signature()
    {
        using var stream = CreateSignedFile();
        using var file = CreateTemporaryFile();
        File.WriteAllBytes(file.Path, stream.ToArray());
        using var wb = XLWorkbook.OpenFromTemplate(file.Path);

        using var saved = PackageEditor.Save(wb);

        CollectionAssert.IsEmpty(GetParts(saved).Keys.Intersect(SignatureParts));
    }

    [Test]
    public void Failed_save_to_the_source_keeps_the_signature([Values] bool isFile)
    {
        using var stream = CreateSignedFile(isValid: false);
        using var file = CreateTemporaryFile();
        File.WriteAllBytes(file.Path, stream.ToArray());
        using var wb = isFile ? new XLWorkbook(file.Path) : new XLWorkbook(stream);

        Assert.Catch(() => wb.Save(true));
        CollectionAssert.IsSubsetOf(SignatureParts, GetParts(Read()).Keys);

        wb.Save(false);
        AssertNoSignature(Read());

        MemoryStream Read() => isFile ? new MemoryStream(File.ReadAllBytes(file.Path)) : stream;
    }

    [Test]
    public void Failed_save_to_a_different_target_does_not_change_the_source()
    {
        using var stream = CreateSignedFile(isValid: false);
        var original = stream.ToArray();
        using var wb = new XLWorkbook(stream);

        Assert.Catch(() => wb.SaveAs(new MemoryStream(), true));
        Assert.AreEqual(original, stream.ToArray());

        using var saved = PackageEditor.Save(wb, validate: false);
        AssertNoSignature(saved);
    }

    private static void AssertNoSignature(MemoryStream package)
    {
        var parts = GetParts(package);
        CollectionAssert.IsEmpty(parts.Keys.Where(name => name.Contains("signatures") || name.Contains("certificate")));
        StringAssert.DoesNotContain("digital-signature", parts["_rels/.rels"]);
        StringAssert.DoesNotContain("/_xmlsignatures/", parts["[Content_Types].xml"]);
        StringAssert.DoesNotContain("/package/certificate/", parts["[Content_Types].xml"]);

        // The signature of the VBA project stays.
        foreach (var name in VbaParts)
            Assert.AreEqual(GetVbaContent(name), parts[name], name);

        using var wb = new XLWorkbook(package);
        Assert.AreEqual(1, wb.Worksheets.Count);
    }

    private static Dictionary<string, string> GetParts(MemoryStream package)
    {
        var parts = new Dictionary<string, string>();
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        foreach (var entry in archive.Entries)
        {
            using var reader = new StreamReader(entry.Open());
            parts.Add(entry.FullName, reader.ReadToEnd());
        }

        return parts;
    }

    /// <summary>
    /// Create a macro-enabled workbook with the parts that Excel writes for two signatures, a certificate and the signature
    /// of a VBA project. The content of the signatures is not real.
    /// </summary>
    private static MemoryStream CreateSignedFile(bool isValid = true)
    {
        using var file = CreateTemporaryFile();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("A1").Value = "text";
            wb.SaveAs(file.Path);
        }

        if (!isValid)
        {
            // The attribute makes the validation fail. The save creates all parts before the validation.
            using var package = SpreadsheetDocument.Open(file.Path, true);
            var fileVersion = new FileVersion();
            fileVersion.SetAttribute(new OpenXmlAttribute("wrong", string.Empty, "1"));
            package.WorkbookPart!.Workbook!.InsertAt(fileVersion, 0);
        }

        var stream = new MemoryStream();
        stream.Write(File.ReadAllBytes(file.Path));
        const string signatureType = PackageRelationships + "/digital-signature";
        const string signatureContentType = "application/vnd.openxmlformats-package.digital-signature";
        AddRelationship("_rels/.rels", "rIdSignature", signatureType + "/origin", "_xmlsignatures/origin.sigs");
        AddRelationship("xl/_rels/workbook.xml.rels", "rIdVba", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin");
        PackageEditor.Edit(stream, "[Content_Types].xml", xml => xml.Replace(
            "</Types>",
            $"""
             <Default Extension="sigs" ContentType="{signatureContentType}-origin"/>
             <Default Extension="cer" ContentType="{signatureContentType}-certificate"/>
             <Override PartName="/_xmlsignatures/sig1.xml" ContentType="{signatureContentType}-xmlsignature+xml"/>
             <Override PartName="/_xmlsignatures/sig2.xml" ContentType="{signatureContentType}-xmlsignature+xml"/>
             <Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>
             <Override PartName="/xl/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/>
             </Types>
             """));

        const string signature = "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"/>";
        AddPart("_xmlsignatures/origin.sigs", string.Empty);
        AddPart("_xmlsignatures/_rels/origin.sigs.rels", GetRelationships(
            ("rId1", signatureType + "/signature", "sig1.xml"),
            ("rId2", signatureType + "/signature", "sig2.xml")));
        AddPart("_xmlsignatures/sig1.xml", signature);
        AddPart("_xmlsignatures/_rels/sig1.xml.rels", GetRelationships(("rId1", signatureType + "/certificate", "/package/certificate/cert1.cer")));
        AddPart("_xmlsignatures/sig2.xml", signature);
        AddPart("package/certificate/cert1.cer", "certificate");
        foreach (var name in VbaParts)
            AddPart(name, GetVbaContent(name));

        return stream;

        void AddPart(string path, string content) => PackageEditor.Edit(stream, path, _ => content);

        void AddRelationship(string path, string id, string type, string target) => PackageEditor.Edit(stream, path, xml =>
            xml.Replace("</Relationships>", $"<Relationship Id=\"{id}\" Type=\"{type}\" Target=\"{target}\"/></Relationships>"));
    }

    private static TemporaryFile CreateTemporaryFile() => new(Path.ChangeExtension(Path.GetTempFileName(), "xlsm"));

    private static string GetVbaContent(string name)
    {
        return name.EndsWith(".rels")
            ? GetRelationships(("rId1", "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature", "vbaProjectSignature.bin"))
            : name;
    }

    private static string GetRelationships(params (string Id, string Type, string Target)[] relationships)
    {
        var elements = relationships.Select(item => $"<Relationship Id=\"{item.Id}\" Type=\"{item.Type}\" Target=\"{item.Target}\"/>");
        return $"<Relationships xmlns=\"{PackageRelationships}\">{string.Concat(elements)}</Relationships>";
    }
}
