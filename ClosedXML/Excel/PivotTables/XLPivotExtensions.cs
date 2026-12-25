using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel.IO;

namespace ClosedXML.Excel;

/// <summary>
/// Methods for the extensions (<c>ext</c>) of a pivot table and its fields.
/// </summary>
internal static class XLPivotExtensions
{
    internal const string PivotTableUri = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}";
    internal const string PivotFieldUri = "{2946ED86-A175-432a-8AC1-64E0C546D7DE}";

    internal static readonly XNamespace X14 = OpenXmlConst.X14Main2009SsNs;
    internal static readonly XNamespace X15 = OpenXmlConst.X15Main2010SsNs;

    private static readonly XNamespace Main = OpenXmlConst.Main2006SsNs;

    /// <summary>
    /// Get the extensions without an attribute. An extension that has no other content is gone.
    /// </summary>
    internal static IReadOnlyList<XElement> RemoveAttribute(IReadOnlyList<XElement> extensions, XName elementName, string attributeName)
    {
        if (!extensions.Elements(elementName).Attributes(attributeName).Any())
            return extensions;

        var result = new List<XElement>();
        foreach (var extension in extensions)
        {
            // A copy of a pivot table shares the elements.
            var copy = new XElement(extension);
            copy.Elements(elementName).Attributes(attributeName).Remove();
            copy.Elements(elementName).Where(static element => !element.HasElements && element.Attributes().All(static attribute => attribute.IsNamespaceDeclaration)).Remove();
            if (copy.HasElements)
                result.Add(copy);
        }

        return result;
    }

    /// <summary>
    /// Get the extensions with an attribute. The method adds the extension, if the list doesn't have it.
    /// </summary>
    internal static IReadOnlyList<XElement> SetAttribute(IReadOnlyList<XElement> extensions, string uri, XName elementName, string attributeName, string value)
    {
        var result = extensions.Select(static extension => new XElement(extension)).ToList();
        var element = result.Elements(elementName).FirstOrDefault();
        if (element is null)
        {
            element = new XElement(elementName);
            result.Add(new XElement(Main + "ext", new XAttribute("uri", uri), element));
        }

        element.SetAttributeValue(attributeName, value);
        return result;
    }
}
