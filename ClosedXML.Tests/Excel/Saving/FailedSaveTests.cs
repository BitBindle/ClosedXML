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
    public void Failed_write_keeps_the_content_of_the_stream_of_the_last_save()
    {
        using var stream = new FailingStream();
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Old");
        wb.SaveAs(stream);
        var content = stream.ToArray();
        wb.AddWorksheet("New");
        stream.Failures = 1;
        Assert.Throws<IOException>(() => wb.Save());
        CollectionAssert.AreEqual(content, stream.ToArray());

        wb.Save(validate: true);
        using var saved = new XLWorkbook(stream);
        CollectionAssert.AreEqual(new[] { "Old", "New" }, saved.Worksheets.Select(ws => ws.Name));
    }

    [Test]
    public void Save_to_a_stream_with_a_fixed_size_keeps_the_content_of_the_last_save()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Old");
        var buffer = new byte[20_000];
        using var stream = new MemoryStream(buffer);
        wb.SaveAs(stream);
        var content = stream.ToArray();
        var random = new Random(1);
        ws.Cell("A1").InsertData(Enumerable.Range(0, 5_000).Select(_ => random.NextDouble()));
        Assert.Throws<NotSupportedException>(() => wb.Save());
        CollectionAssert.AreEqual(content, stream.ToArray());
    }

    /// <summary>
    /// A strict package has a transitional copy as the source of the save, but the save writes to the stream of the user.
    /// </summary>
    [Test]
    public void Failed_write_keeps_the_content_of_a_strict_stream()
    {
        using var stream = new FailingStream();
        using (var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"TryToLoad\LO\xlsx\universal-content-strict.xlsx")))
            resource.CopyTo(stream);

        var content = stream.ToArray();
        using var wb = new XLWorkbook(stream);
        wb.AddWorksheet("New");
        stream.Failures = 1;
        Assert.Throws<IOException>(() => wb.Save());
        CollectionAssert.AreEqual(content, stream.ToArray());

        wb.Save(validate: true);
        using var saved = new XLWorkbook(stream);
        Assert.True(saved.Worksheets.Contains("New"));
    }

    [Test]
    public void Failed_write_deletes_the_new_file()
    {
        using var file = new TemporaryFile();
        File.Delete(file.Path);
        using var package = new FailingPackage();
        Assert.Throws<IOException>(() => XLWorkbook.CreateFile(file.Path, package, sourcePath: null));
        Assert.False(File.Exists(file.Path));
    }

    [TestCase(UnixFileMode.UserRead | UnixFileMode.UserWrite, false)]
    [TestCase(UnixFileMode.UserRead | UnixFileMode.UserWrite, true)]
    [TestCase(UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.GroupRead | UnixFileMode.GroupWrite | UnixFileMode.OtherWrite, false)]
    [TestCase(UnixFileMode.UserRead, false)]
    [Platform("Linux,Unix,MacOsX")]
    public void New_file_has_the_permissions_of_its_source(UnixFileMode mode, bool isLink)
    {
        if (OperatingSystem.IsWindows())
            return;

        using var file = new TemporaryFile();
        using var target = new TemporaryFile();
        File.WriteAllBytes(file.Path, CreatePackage());
        File.SetUnixFileMode(file.Path, mode);
        File.Delete(target.Path);
        using var link = new TemporaryFile();
        File.Delete(link.Path);
        File.CreateSymbolicLink(link.Path, file.Path);
        using (var wb = new XLWorkbook(isLink ? link.Path : file.Path))
            wb.SaveAs(target.Path);

        // The next save writes to the new file, so it is never read-only.
        Assert.AreEqual(mode | UnixFileMode.UserWrite, File.GetUnixFileMode(target.Path));
    }

    /// <summary>
    /// The attribute for a read-only file does not tell if the process can write. For example, the root user of Unix can write each file.
    /// </summary>
    [Test]
    public void Save_of_a_loaded_workbook_writes_a_read_only_file_if_the_process_can()
    {
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, CreatePackage());
        using var wb = new XLWorkbook(file.Path);
        wb.AddWorksheet("New");
        File.SetAttributes(file.Path, FileAttributes.ReadOnly);
        try
        {
            if (CanWrite())
                wb.Save();
            else
                Assert.Throws<UnauthorizedAccessException>(() => wb.Save());

            using var saved = new XLWorkbook(file.Path);
            Assert.AreEqual(CanWrite(), saved.Worksheets.Contains("New"));
        }
        finally
        {
            File.SetAttributes(file.Path, FileAttributes.Normal);
        }

        bool CanWrite()
        {
            try
            {
                using var stream = File.OpenWrite(file.Path);
                return true;
            }
            catch (UnauthorizedAccessException)
            {
                return false;
            }
        }
    }

    [Test]
    [Platform("Linux,Unix,MacOsX")]
    public void Save_to_a_link_writes_a_new_file_after_a_delete_of_the_source()
    {
        using var source = new TemporaryFile();
        using var link = new TemporaryFile();
        File.WriteAllBytes(source.Path, CreatePackage());
        File.Delete(link.Path);
        File.CreateSymbolicLink(link.Path, source.Path);
        using (var wb = new XLWorkbook(link.Path))
        {
            wb.AddWorksheet("New");
            File.Delete(source.Path);

            wb.Save();
        }

        Assert.AreEqual(source.Path, new FileInfo(link.Path).LinkTarget);
        using var saved = new XLWorkbook(source.Path);
        Assert.True(saved.Worksheets.Contains("New"));
    }

    [Test]
    [Platform("Linux,Unix,MacOsX")]
    public void Save_to_a_symbolic_link_writes_the_file_behind_the_link([Values] bool isLoaded, [Values] bool hasTarget)
    {
        using var source = new TemporaryFile();
        using var target = new TemporaryFile();
        using var link = new TemporaryFile();
        File.WriteAllBytes(source.Path, CreatePackage());
        if (hasTarget)
            File.WriteAllBytes(target.Path, CreatePackage());
        else
            File.Delete(target.Path);

        File.Delete(link.Path);
        File.CreateSymbolicLink(link.Path, target.Path);
        using (var wb = isLoaded ? new XLWorkbook(source.Path) : new XLWorkbook())
        {
            wb.AddWorksheet("New");
            wb.SaveAs(link.Path);
            wb.AddWorksheet("Second");
            wb.Save();
        }

        Assert.AreEqual(target.Path, new FileInfo(link.Path).LinkTarget);
        using var saved = new XLWorkbook(target.Path);
        Assert.True(saved.Worksheets.Contains("New"));
        Assert.True(saved.Worksheets.Contains("Second"));
    }

    /// <summary>
    /// The system reads a relative link from the real path of its directory. The directory can also be a link.
    /// </summary>
    [Test]
    [Platform("Linux,Unix,MacOsX")]
    public void Save_uses_a_relative_link_in_a_linked_directory([Values] bool isLoaded, [Values] bool hasTarget)
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            var release = Directory.CreateDirectory(Path.Combine(root.FullName, "app", "releases", "42")).FullName;
            var shared = Directory.CreateDirectory(Path.Combine(root.FullName, "app", "shared")).FullName;
            var target = Path.Combine(shared, "report.xlsx");
            var current = Path.Combine(root.FullName, "app", "current");
            Directory.CreateSymbolicLink(current, release);
            File.CreateSymbolicLink(Path.Combine(release, "report.xlsx"), Path.Combine("..", "..", "shared", "report.xlsx"));
            var source = isLoaded && hasTarget ? target : Path.Combine(root.FullName, "source.xlsx");
            File.WriteAllBytes(source, CreatePackage());
            if (hasTarget)
                File.WriteAllBytes(target, CreatePackage());

            using (var wb = isLoaded ? new XLWorkbook(source) : new XLWorkbook())
            {
                wb.AddWorksheet("New");
                wb.SaveAs(Path.Combine(current, "report.xlsx"));
                wb.AddWorksheet("Second");
                wb.Save();
            }

            using var saved = new XLWorkbook(target);
            Assert.True(saved.Worksheets.Contains("New"));
            Assert.True(saved.Worksheets.Contains("Second"));
            Assert.False(Directory.Exists(Path.Combine(root.FullName, "shared")));
        }
        finally
        {
            root.Delete(recursive: true);
        }
    }

    [Test]
    [Platform("Linux,Unix,MacOsX")]
    public void Save_to_a_link_to_itself_throws()
    {
        using var link = new TemporaryFile();
        File.Delete(link.Path);
        File.CreateSymbolicLink(link.Path, link.Path);
        using var wb = new XLWorkbook();
        wb.AddWorksheet();

        Assert.Throws(Is.InstanceOf<IOException>(), () => wb.SaveAs(link.Path));
    }

    /// <summary>
    /// The workbook knows its source also by a different path, so it does not need the deleted file.
    /// </summary>
    [Test]
    public void Save_to_a_different_path_of_a_deleted_source_writes_a_new_file()
    {
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, CreatePackage());
        using (var wb = new XLWorkbook(file.Path))
        {
            wb.AddWorksheet("New");
            File.Delete(file.Path);
            var directory = Path.GetDirectoryName(file.Path)!;
            wb.SaveAs(Path.Combine(directory, ".", Path.GetFileName(file.Path)));
        }

        using var saved = new XLWorkbook(file.Path);
        Assert.True(saved.Worksheets.Contains("New"));
    }

    /// <summary>
    /// ClosedXML does not know the parts of the source that it keeps. A file system can have two names that differ only in the case.
    /// </summary>
    [Test]
    public void Save_to_a_name_with_a_different_case_keeps_the_unknown_parts()
    {
        using var file = new TemporaryFile(Path.ChangeExtension(Path.GetTempFileName(), null) + "a.xlsx");
        using var target = new TemporaryFile(file.Path[..^6] + "A.xlsx");
        File.WriteAllBytes(file.Path, CreatePackage());
        using (var document = SpreadsheetDocument.Open(file.Path, true))
            document.WorkbookPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml).FeedData(new MemoryStream("<a/>"u8.ToArray()));

        using (var wb = new XLWorkbook(file.Path))
            wb.SaveAs(target.Path);

        using var saved = SpreadsheetDocument.Open(target.Path, false);
        Assert.AreEqual(1, saved.WorkbookPart!.CustomXmlParts.Count());
    }

    [TestCase("txt")]
    [TestCase("xls")]
    public void Load_of_a_file_with_a_wrong_extension_throws(string extension)
    {
        using var file = new TemporaryFile(Path.ChangeExtension(Path.GetTempFileName(), extension));
        File.WriteAllBytes(file.Path, CreatePackage());
        var exception = Assert.Throws<ArgumentException>(() => _ = new XLWorkbook(file.Path))!;
        StringAssert.Contains($"'{extension}'", exception.Message);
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

    private sealed class FailingPackage : MemoryStream
    {
        public override void CopyTo(Stream destination, int bufferSize)
        {
            destination.Write([1, 2, 3]);
            throw new IOException("The disk has no space.");
        }
    }
}
