using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Saving;

[TestFixture]
[Issue("349")]
public class FailedSaveTests
{
    [TestCase("new workbook", "existing file", false)]
    [TestCase("new workbook", "new file", false)]
    [TestCase("file", "source", false)]
    [TestCase("file", "source", true)]
    [TestCase("file", "existing file", false)]
    [TestCase("file", "existing file", true)]
    [TestCase("file", "new file", false)]
    [TestCase("file", "new file", true)]
    [TestCase("stream", "source", false)]
    [TestCase("stream", "source", true)]
    [TestCase("stream", "existing file", false)]
    [TestCase("stream", "existing file", true)]
    [TestCase("stream", "new file", false)]
    [TestCase("stream", "new file", true)]
    public void Failed_save_does_not_change_the_target(string source, string target, bool isInvalid)
    {
        using var file = new TemporaryFile();
        using var targetFile = new TemporaryFile();
        using var stream = new MemoryStream();
        var content = CreatePackage(isInvalid);
        File.WriteAllBytes(file.Path, content);
        stream.Write(content);
        var oldTarget = new byte[] { 1, 2, 3 };
        if (target == "existing file")
            File.WriteAllBytes(targetFile.Path, oldTarget);
        else
            File.Delete(targetFile.Path);

        using var wb = source switch { "new workbook" => new XLWorkbook(), "file" => new XLWorkbook(file.Path), _ => new XLWorkbook(stream) };
        wb.AddWorksheet("New").Cell("A1").Value = 5;
        if (!isInvalid)
            AddFailingSheet(wb);

        Assert.Catch(() => Save(isInvalid));
        CollectionAssert.AreEqual(content, File.ReadAllBytes(file.Path));
        CollectionAssert.AreEqual(content, stream.ToArray());
        if (target == "existing file")
            CollectionAssert.AreEqual(oldTarget, File.ReadAllBytes(targetFile.Path));
        else
            Assert.False(File.Exists(targetFile.Path));

        if (!isInvalid)
            wb.Worksheets.Delete("Failing");

        Save(validate: !isInvalid);
        using var saved = target != "source" ? new XLWorkbook(targetFile.Path) : source == "file" ? new XLWorkbook(file.Path) : new XLWorkbook(stream);
        Assert.AreEqual(5, saved.Worksheet("New").Cell("A1").Value);
        CollectionAssert.AreEqual(wb.Worksheets.Select(ws => ws.Name), saved.Worksheets.Select(ws => ws.Name));

        void Save(bool validate)
        {
            if (target == "source")
                wb.Save(validate);
            else
                wb.SaveAs(targetFile.Path, validate);
        }
    }

    [Test]
    public void Failed_write_keeps_the_content_of_the_source()
    {
        using var stream = new FailingStream();
        var content = CreatePackage();
        stream.Write(content);
        using var wb = new XLWorkbook(stream);
        wb.AddWorksheet("New");
        stream.Failures = 1;
        Assert.Throws<IOException>(() => wb.Save());
        CollectionAssert.AreEqual(content, stream.ToArray());

        wb.Save(validate: true);
        using var saved = new XLWorkbook(stream);
        CollectionAssert.AreEqual(new[] { "Old", "New" }, saved.Worksheets.Select(ws => ws.Name));
    }

    [Test]
    public void Save_after_a_failed_write_of_the_old_content_uses_the_old_package()
    {
        using var stream = new FailingStream();
        stream.Write(CreatePackage());
        using var wb = new XLWorkbook(stream);
        wb.AddWorksheet("New");

        // The write of the old content also fails, so the stream has no valid package.
        stream.Failures = 2;
        Assert.Throws<IOException>(() => wb.Save());
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);
        using var reloaded = new XLWorkbook(saved);
        CollectionAssert.AreEqual(new[] { "Old", "New" }, reloaded.Worksheets.Select(ws => ws.Name));
    }

    [Test]
    public void Save_to_an_open_file_keeps_its_content()
    {
        using var file = new TemporaryFile();
        var content = CreatePackage();
        File.WriteAllBytes(file.Path, content);
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("New");
            using (new FileStream(file.Path, FileMode.Open, FileAccess.Read, FileShare.Read))
                Assert.Throws<IOException>(() => wb.SaveAs(file.Path));

            CollectionAssert.AreEqual(content, File.ReadAllBytes(file.Path));
            wb.SaveAs(file.Path);
        }

        using var saved = new XLWorkbook(file.Path);
        Assert.AreEqual("New", saved.Worksheets.Single().Name);
    }

    [Test]
    public void Save_with_a_wrong_extension_keeps_the_file([Values] bool isLoaded)
    {
        using var file = new TemporaryFile(Path.ChangeExtension(Path.GetTempFileName(), "txt"));
        var path = file.Path;
        File.WriteAllText(path, "text");
        using var source = new MemoryStream(CreatePackage());
        using var wb = isLoaded ? new XLWorkbook(source) : new XLWorkbook();
        wb.AddWorksheet("New");
        Assert.Throws<ArgumentException>(() => wb.SaveAs(path));
        Assert.AreEqual("text", File.ReadAllText(path));
    }

    /// <summary>
    /// Excel does not open a file with a different type than its extension.
    /// </summary>
    [Test]
    public void Second_save_keeps_the_type_of_the_document([Values] bool isLoaded)
    {
        using var target = new TemporaryFile(Path.ChangeExtension(Path.GetTempFileName(), "xlsm"));
        var path = target.Path;
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, CreatePackage());
        using (var wb = isLoaded ? new XLWorkbook(file.Path) : new XLWorkbook())
        {
            wb.AddWorksheet("New");
            wb.SaveAs(path);
            wb.Save();
        }

        using var document = SpreadsheetDocument.Open(path, false);
        Assert.AreEqual(SpreadsheetDocumentType.MacroEnabledWorkbook, document.DocumentType);
    }

    [Test]
    public void Save_without_the_source_file_writes_a_new_file()
    {
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, CreatePackage());
        using (var wb = new XLWorkbook(file.Path))
        {
            File.Delete(file.Path);
            wb.AddWorksheet("New");
            wb.Save(validate: true);
        }

        using var saved = new XLWorkbook(file.Path);
        CollectionAssert.AreEqual(new[] { "Old", "New" }, saved.Worksheets.Select(ws => ws.Name));
    }

    [Test]
    public void Smaller_package_leaves_no_old_data_in_the_file()
    {
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, new byte[100_000]);
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("New");
            wb.SaveAs(file.Path);
        }

        Assert.Less(new FileInfo(file.Path).Length, 100_000);
        using var saved = new XLWorkbook(file.Path);
        Assert.AreEqual("New", saved.Worksheets.Single().Name);
    }

    /// <param name="isInvalid">Has the package an attribute that the validation refuses? The save keeps the attribute.</param>
    private static byte[] CreatePackage(bool isInvalid = false)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Old").Cell("A1").Value = "old";
        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        if (isInvalid)
            PackageEditor.Edit(stream, "xl/workbook.xml", xml => xml.Replace("<x:bookViews>", "<x:fileVersion wrong=\"1\"/><x:bookViews>"));

        return stream.ToArray();
    }

    /// <summary>
    /// A table without data rows fails after the save wrote the other sheets.
    /// </summary>
    private static void AddFailingSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Failing");
        ws.Cell("A1").InsertData(new[] { "h", "1" });
        ws.Range("A1:A2").CreateTable();
        ws.Row(2).Delete();
    }
}
