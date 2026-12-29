#nullable enable
using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;
using ClosedXML.DocFilter;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.DocFilter;

/// <summary>
/// Test of <see cref="DocumentationFilter"/>. The sample types are in the assembly of the tests.
/// </summary>
[TestFixture]
public class DocumentationFilterTests
{
    private const string SampleName = "ClosedXML.Tests.DocFilter.DocumentationFilterTests.Sample`1";

    [TestCase("T:" + SampleName)]
    [TestCase("M:" + SampleName + ".#ctor")]
    [TestCase("M:" + SampleName + ".PublicMethod``1(``0,System.Int32)")]
    [TestCase("M:" + SampleName + ".ProtectedMethod")]
    [TestCase("M:" + SampleName + ".ProtectedInternalMethod")]
    [TestCase("F:" + SampleName + ".PublicField")]
    [TestCase("P:" + SampleName + ".PublicGetter")]
    [TestCase("E:" + SampleName + ".PublicEvent")]
    [TestCase("T:" + SampleName + ".PublicNested")]
    [TestCase("F:" + SampleName + ".PublicNested.Value")]
    public async Task Visible_member_keeps_its_documentation(string id)
    {
        CollectionAssert.AreEqual(new[] { id }, await FilterAsync(Member(id)));
    }

    [TestCase("M:" + SampleName + ".InternalMethod")]
    [TestCase("M:" + SampleName + ".PrivateProtectedMethod")]
    [TestCase("F:" + SampleName + ".PrivateField")]
    [TestCase("P:" + SampleName + ".InternalProperty")]
    [TestCase("E:" + SampleName + ".InternalEvent")]
    [TestCase("T:" + SampleName + ".InternalNested")]
    [TestCase("F:" + SampleName + ".InternalNested.Field")]
    [TestCase("T:" + SampleName + ".InternalNested.PublicInInternal")]
    [TestCase("T:ClosedXML.Tests.DocFilter.MissingType")]
    public async Task Member_that_is_not_visible_loses_its_documentation(string id)
    {
        CollectionAssert.IsEmpty(await FilterAsync(Member(id)));
    }

    [Test]
    public async Task Internal_source_of_inherited_documentation_stays()
    {
        const string visible = "M:" + SampleName + ".ProtectedMethod";
        const string source = "M:" + SampleName + ".InternalMethod";
        const string sourceOfSource = "F:" + SampleName + ".PrivateField";
        const string unused = "P:" + SampleName + ".InternalProperty";

        var members = await FilterAsync(
            Member(visible, $"<inheritdoc cref=\"{source}\"/>"),
            Member(source, $"<inheritdoc cref=\"{sourceOfSource}\"/>"),
            Member(sourceOfSource, "<inheritdoc/><inheritdoc cref=\"T:System.String\"/>"),
            Member(unused));

        CollectionAssert.AreEqual(new[] { visible, source, sourceOfSource }, members);
    }

    [Test]
    public async Task Library_has_only_documentation_of_visible_members()
    {
        var path = Path.ChangeExtension(typeof(XLWorkbook).Assembly.Location, ".xml");
        await using var file = File.OpenRead(path);
        var documentation = await XDocument.LoadAsync(file, System.Xml.Linq.LoadOptions.None, TestContext.CurrentContext.CancellationToken);

        var members = GetIds(documentation);

        CollectionAssert.Contains(members, "T:ClosedXML.Excel.IXLAutoFilter");
        CollectionAssert.DoesNotContain(members, "T:ClosedXML.Excel.XLCellFormula");
    }

    private static string Member(string id, string content = "<summary>Text</summary>") => $"<member name=\"{id}\">{content}</member>";

    private static async Task<string[]> FilterAsync(params string[] members)
    {
        var cancellationToken = TestContext.CurrentContext.CancellationToken;
        var path = Path.GetTempFileName();
        try
        {
            // The new text must be shorter than the old text, so a rest of the old text makes the file invalid.
            await File.WriteAllTextAsync(path, $"<?xml version=\"1.0\"?>\n<doc>\n    <members>\n        {string.Join("\n        ", members)}\n    </members>\n</doc>\n", cancellationToken);

            await DocumentationFilter.RemoveInternalMembersAsync(typeof(DocumentationFilterTests).Assembly.Location, path, cancellationToken);

            var text = await File.ReadAllTextAsync(path, cancellationToken);
            var documentation = XDocument.Parse(text);
            Assert.That(text.ReplaceLineEndings("\n"), Does.Not.Contain("\n\n").And.Not.Contain("\n        \n"));
            return GetIds(documentation);
        }
        finally
        {
            File.Delete(path);
        }
    }

    private static string[] GetIds(XDocument documentation) => documentation.Descendants("member").Select(member => (string)member.Attribute("name")!).ToArray();

#pragma warning disable CS0067, CS0169, CS0649 // The test uses only the names of the members.
    public class Sample<T>
    {
        public int PublicField;
        private int PrivateField;

        public event EventHandler? PublicEvent;
        internal event EventHandler? InternalEvent;

        public T? PublicGetter { get; internal set; }
        internal T? InternalProperty { get; set; }

        public void PublicMethod<TItem>(TItem item, int count) { }
        protected void ProtectedMethod() { }
        protected internal void ProtectedInternalMethod() { }
        private protected void PrivateProtectedMethod() { }
        internal void InternalMethod() { }

        public enum PublicNested { Value }

        internal class InternalNested
        {
            public int Field;

            public class PublicInInternal { }
        }
    }
#pragma warning restore CS0067, CS0169, CS0649
}
