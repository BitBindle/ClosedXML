using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using ClosedXML.Utils;
using DocumentFormat.OpenXml.Packaging;
using static ClosedXML.Excel.XLWorkbook;

namespace ClosedXML.Excel.IO;

/// <summary>
/// Reads and writes the property of a dynamic array formula in the metadata part of a workbook. The <c>cm</c>
/// attribute of a cell is the 1-based index of a cell metadata block. The block of a dynamic array formula refers
/// to a metadata type <c>XLDAPR</c> with the property <c>fDynamic</c>.
/// </summary>
/// <remarks>The part can also have the metadata of other features, e.g. of cube functions. The class keeps them.</remarks>
internal static class DynamicArrayMetadata
{
    private const string TypeName = "XLDAPR";
    private const string PropertiesExtensionUri = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";
    private static readonly XNamespace DynamicArrayNs = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

    /// <summary>
    /// The elements after the future metadata in the metadata element.
    /// </summary>
    private static readonly string[] AfterFutureMetadata = { "cellMetadata", "valueMetadata", "extLst" };

    /// <summary>
    /// Get the 1-based indexes of the cell metadata blocks for a dynamic array formula.
    /// </summary>
    internal static HashSet<uint> GetIndexes(WorkbookPart workbookPart)
    {
        return workbookPart.CellMetadataPart is { } part
            ? GetIndexes(Load(part), static _ => true)
            : new HashSet<uint>();
    }

    /// <summary>
    /// Get the 1-based index of a cell metadata block for a dynamic array formula. Add the block to the part, if the
    /// part doesn't have one.
    /// </summary>
    internal static uint EnsureIndex(WorkbookPart workbookPart, SaveContext context)
    {
        var part = workbookPart.CellMetadataPart;
        var root = part is null ? null : Load(part);
        if (root is not null)
        {
            // The writer can't find if a formula is collapsed, so it doesn't use such a block.
            var indexes = GetIndexes(root, static properties => !IsTrue(properties, "fCollapsed"));
            if (indexes.Count > 0)
                return indexes.Min();
        }

        part ??= workbookPart.AddNewPart<CellMetadataPart>(context.RelIdGenerator.GetNext(RelType.Workbook));
        root ??= new XElement(XName.Get("metadata", OpenXmlConst.Main2006SsNs));
        var index = AddBlock(root);

        var settings = new XmlWriterSettings { CloseOutput = true, Encoding = XLHelper.NoBomUTF8 };
        using var xml = XmlWriter.Create(part.GetStream(FileMode.Create), settings);
        new XDocument(root).Save(xml);
        return index;
    }

    private static XElement Load(CellMetadataPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream);
        return XElement.Load(reader);
    }

    private static HashSet<uint> GetIndexes(XElement root, Func<XElement, bool> isIncluded)
    {
        var ns = root.Name.Namespace;
        var typeIndex = GetTypeIndex(root);
        var isDynamic = GetFutureMetadata(root)?
            .Elements(ns + "bk")
            .Select(IsDynamic)
            .ToList();
        var indexes = new HashSet<uint>();
        if (typeIndex == 0 || isDynamic is null)
            return indexes;

        var index = 0u;
        foreach (var block in root.Elements(ns + "cellMetadata").Elements(ns + "bk"))
        {
            index++;
            foreach (var record in block.Elements(ns + "rc"))
            {
                if (GetNumber(record, "t") == typeIndex &&
                    GetNumber(record, "v") is { } valueIndex && valueIndex < isDynamic.Count && isDynamic[(int)valueIndex])
                    indexes.Add(index);
            }
        }

        return indexes;

        bool IsDynamic(XElement futureBlock)
        {
            return futureBlock
                .Descendants(DynamicArrayNs + "dynamicArrayProperties")
                .Any(x => IsTrue(x, "fDynamic") && isIncluded(x));
        }
    }

    private static bool IsTrue(XElement properties, string attribute)
    {
        return (string?)properties.Attribute(attribute) is "1" or "true";
    }

    private static uint AddBlock(XElement root)
    {
        var ns = root.Name.Namespace;
        var types = root.Element(ns + "metadataTypes");
        if (types is null)
        {
            types = new XElement(ns + "metadataTypes");
            root.AddFirst(types);
        }

        var typeIndex = GetTypeIndex(root);
        if (typeIndex == 0)
        {
            types.Add(new XElement(ns + "metadataType",
                new XAttribute("name", TypeName),
                new XAttribute("minSupportedVersion", "120000"),
                new XAttribute("copy", "1"),
                new XAttribute("pasteAll", "1"),
                new XAttribute("pasteValues", "1"),
                new XAttribute("merge", "1"),
                new XAttribute("splitFirst", "1"),
                new XAttribute("rowColShift", "1"),
                new XAttribute("clearFormats", "1"),
                new XAttribute("clearComments", "1"),
                new XAttribute("assign", "1"),
                new XAttribute("coerce", "1"),
                new XAttribute("cellMeta", "1")));
            typeIndex = UpdateCount(types);
        }

        var futureMetadata = GetFutureMetadata(root);
        if (futureMetadata is null)
        {
            futureMetadata = new XElement(ns + "futureMetadata", new XAttribute("name", TypeName));
            AddBefore(root, futureMetadata, AfterFutureMetadata);
        }

        futureMetadata.Add(new XElement(ns + "bk",
            new XElement(ns + "extLst",
                new XElement(ns + "ext",
                    new XAttribute("uri", PropertiesExtensionUri),
                    new XElement(DynamicArrayNs + "dynamicArrayProperties",
                        new XAttribute(XNamespace.Xmlns + "xda", DynamicArrayNs),
                        new XAttribute("fDynamic", "1"),
                        new XAttribute("fCollapsed", "0"))))));
        var valueIndex = UpdateCount(futureMetadata) - 1;

        var cellMetadata = root.Element(ns + "cellMetadata");
        if (cellMetadata is null)
        {
            cellMetadata = new XElement(ns + "cellMetadata");
            AddBefore(root, cellMetadata, AfterFutureMetadata.AsSpan(1));
        }

        cellMetadata.Add(new XElement(ns + "bk",
            new XElement(ns + "rc", new XAttribute("t", typeIndex), new XAttribute("v", valueIndex))));
        return UpdateCount(cellMetadata);
    }

    /// <summary>
    /// Get the 1-based index of the metadata type, or 0 when the part doesn't have it.
    /// </summary>
    private static uint GetTypeIndex(XElement root)
    {
        var index = 0u;
        foreach (var type in root.Elements(root.Name.Namespace + "metadataTypes").Elements(root.Name.Namespace + "metadataType"))
        {
            index++;
            if ((string?)type.Attribute("name") == TypeName)
                return index;
        }

        return 0;
    }

    private static XElement? GetFutureMetadata(XElement root)
    {
        return root
            .Elements(root.Name.Namespace + "futureMetadata")
            .FirstOrDefault(x => (string?)x.Attribute("name") == TypeName);
    }

    private static uint? GetNumber(XElement element, string attributeName)
    {
        return uint.TryParse((string?)element.Attribute(attributeName), NumberStyles.None, CultureInfo.InvariantCulture, out var number)
            ? number
            : null;
    }

    /// <summary>
    /// Set the count attribute to the number of children, and return the number.
    /// </summary>
    private static uint UpdateCount(XElement element)
    {
        var count = (uint)element.Elements().Count();
        element.SetAttributeValue("count", count);
        return count;
    }

    private static void AddBefore(XElement root, XElement element, ReadOnlySpan<string> nextNames)
    {
        foreach (var child in root.Elements())
        {
            if (nextNames.Contains(child.Name.LocalName))
            {
                child.AddBeforeSelf(element);
                return;
            }
        }

        root.Add(element);
    }
}
