using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel.IO;
using DocumentFormat.OpenXml;

namespace ClosedXML.Excel;

/// <summary>
/// An element of a pivot table that ClosedXML keeps as XML, because it has no model for it. The element refers to fields, items
/// and data fields by index. The class finds the objects of the indexes at the load and writes the indexes that the objects have
/// at the save. If one of the objects is gone, the complete element is gone, because Excel repairs a file with a wrong index.
/// </summary>
/// <remarks>
/// The references are in these places:
/// <list type="bullet">
///   <item><c>pivotArea@field</c> and <c>reference@field</c>: a field. It must stay on its axis.</item>
///   <item><c>reference/x@v</c>: a data field, if the field is -2. Otherwise an item of the field. A value that is a position or
///     an index of a shared item has no reference to an item.</item>
///   <item><c>pivotArea@fieldPosition</c>: the position of a field on an axis.</item>
///   <item><c>filter@fld</c>: a field. It must stay on its axis.</item>
///   <item><c>filter@iMeasureFld</c>: a data field.</item>
/// </list>
/// An index that has no object at the load stays as it is.
/// </remarks>
internal sealed class XLPivotTableElement
{
    private static readonly XNamespace Main = OpenXmlConst.Main2006SsNs;
    private static readonly XNamespace MarkupCompatibility = OpenXmlConst.MarkupCompatibilityNs;

    private readonly XElement _xml;
    private readonly XLPivotTable _pivotTable;
    private readonly List<Reference> _references = new();
    private readonly List<Func<bool>> _conditions = new();

    internal XLPivotTableElement(XElement xml, XLPivotTable pivotTable)
    {
        _xml = xml;
        _pivotTable = pivotTable;

        // The area of an edited value (x14:pivotEdit) is in the namespace of the extension. Its children are not.
        foreach (var element in xml.DescendantsAndSelf())
        {
            if (element.Name == Main + "pivotArea" || element.Name == XLPivotExtensions.X14 + "pivotArea")
                AddPivotArea(element);
        }

        if (xml.Name == Main + "filter")
            AddFilter(xml);
    }

    /// <summary>
    /// The value of <c>filter@fld</c>.
    /// </summary>
    internal int? FilterField => GetIndex(_xml, "fld");

    /// <summary>
    /// Does the filter use the values of a data field?
    /// </summary>
    internal bool IsMeasureFilter =>
        _xml.Attribute("type")?.Value is { } type &&
        (type is "count" or "percent" or "sum" || type.StartsWith("value", StringComparison.Ordinal));

    /// <summary>
    /// Does the element refer to a field that is not the 'data' field?
    /// </summary>
    internal bool HasFieldReference { get; private set; }

    /// <summary>
    /// Read the element of a file, so it doesn't depend on the namespaces and the ignorable attributes of the root element.
    /// </summary>
    internal static XElement Read(OpenXmlElement element)
    {
        var xml = XElement.Parse(element.OuterXml);

        // The text of the attribute has prefixes. The root element of the part can declare them.
        var choices = element.Descendants<AlternateContentChoice>().Zip(xml.Descendants(MarkupCompatibility + "Choice"));
        foreach (var (choice, choiceXml) in choices)
        {
            foreach (var prefix in choice.Requires?.Value?.Split(' ', StringSplitOptions.RemoveEmptyEntries) ?? [])
            {
                if (choice.LookupNamespace(prefix) is { } prefixNamespace)
                    choiceXml.SetAttributeValue(XNamespace.Xmlns + prefix, prefixNamespace);
            }
        }

        foreach (var item in xml.DescendantsAndSelf())
        {
            // An attribute such as xr:uid needs the attribute mc:Ignorable of the root element. The new root doesn't have it.
            // The writer makes the main namespace the default one.
            item.Attributes()
                .Where(attribute => attribute.IsNamespaceDeclaration
                    ? attribute.Value == Main.NamespaceName
                    : item.Name.Namespace == Main && attribute.Name.Namespace != XNamespace.None && attribute.Name.Namespace != XNamespace.Xml)
                .Remove();
        }

        return xml;
    }

    /// <summary>
    /// Read the child elements of a list. A list can also have comments.
    /// </summary>
    internal static IEnumerable<XElement> ReadItems(OpenXmlElement? list)
    {
        return list?.ChildElements.Where(static item => item is not OpenXmlMiscNode).Select(Read) ?? [];
    }

    /// <summary>
    /// Add a condition of the element. If it is not true at the save, the element is gone.
    /// </summary>
    internal XLPivotTableElement KeepOnlyIf(Func<bool> condition)
    {
        _conditions.Add(condition);
        return this;
    }

    /// <summary>
    /// The element stays only until the <paramref name="axis"/> gets, loses or moves a field.
    /// </summary>
    internal XLPivotTableElement KeepOnlyWithFieldsOf(XLPivotTableAxis axis)
    {
        var fields = axis.Fields.ToArray();
        return KeepOnlyIf(() => axis.Fields.SequenceEqual(fields));
    }

    /// <summary>
    /// The element stays only until the field leaves its axis or a refresh replaces the fields.
    /// </summary>
    internal XLPivotTableElement KeepOnlyWithField(int fieldIndex)
    {
        if (fieldIndex < 0 || fieldIndex >= _pivotTable.PivotFields.Count)
            return this;

        var field = _pivotTable.PivotFields[fieldIndex];
        var removalCount = field.AxisRemovalCount;
        return KeepOnlyIf(() => fieldIndex < _pivotTable.PivotFields.Count &&
                                _pivotTable.PivotFields[fieldIndex] == field &&
                                field.AxisRemovalCount == removalCount);
    }

    /// <summary>
    /// Get the element with the current indexes.
    /// </summary>
    /// <returns>The element, or null if one of its objects is gone. Don't change the element.</returns>
    internal XElement? GetXml()
    {
        return _conditions.TrueForAll(static condition => condition()) && SetIndexes(static reference => reference.GetIndex())
            ? _xml
            : null;
    }

    /// <summary>
    /// Get the value of an attribute that is not an index, also if one of the objects of the element is gone.
    /// </summary>
    internal string? GetAttribute(string name) => _xml.Attribute(name)?.Value;

    /// <summary>
    /// Create the element for a copy of the pivot table. The copy has the same fields and data fields, but the items of a field
    /// can have a different order.
    /// </summary>
    /// <returns>The copy without the conditions of the caller, or null if the element doesn't apply to the copy.</returns>
    internal XLPivotTableElement? CopyTo(XLPivotTable target)
    {
        // The next call of the method GetXml sets the indexes of this pivot table again.
        return GetXml() is not null && SetIndexes(reference => reference.GetIndexInCopy(target))
            ? new XLPivotTableElement(new XElement(_xml), target)
            : null;
    }

    private bool SetIndexes(Func<Reference, int> getIndex)
    {
        foreach (var reference in _references)
        {
            var index = getIndex(reference);
            if (index < 0)
                return false;

            reference.Element.SetAttributeValue(reference.Attribute, index.ToString(CultureInfo.InvariantCulture));
        }

        return true;
    }

    private void AddFilter(XElement filter)
    {
        if (FilterField is { } field)
            KeepOnlyWithField(field);

        // The default of Excel is the first data field. A filter of OLAP data uses a hierarchy.
        if (IsMeasureFilter && filter.Attribute("iMeasureHier") is null)
            AddDataField(filter, "iMeasureFld", GetIndex(filter, "iMeasureFld") ?? 0);
    }

    private void AddPivotArea(XElement pivotArea)
    {
        if (GetIndex(pivotArea, "field") is >= 0 and var areaField)
            AddField(areaField);

        if (GetIndex(pivotArea, "fieldPosition") is { } position)
            AddFieldPosition(pivotArea, pivotArea.Attribute("axis")?.Value, position);

        foreach (var reference in pivotArea.Elements(Main + "references").Elements(Main + "reference"))
        {
            if (GetIndex(reference, "field") is not { } field)
                continue;

            if (field == FieldIndex.DataField.Value)
            {
                // The flags for the items don't change the meaning of a data field index.
                foreach (var item in reference.Elements(Main + "x"))
                {
                    if (GetIndex(item, "v") is { } dataFieldIndex)
                        AddDataField(item, "v", dataFieldIndex);
                }

                continue;
            }

            AddField(field);
            if (IsTrue(pivotArea, "cacheIndex") || IsTrue(reference, "byPosition") || IsTrue(reference, "relative"))
                continue;

            foreach (var item in reference.Elements(Main + "x"))
            {
                if (GetIndex(item, "v") is { } index)
                    AddItem(item, field, index);
            }
        }
    }

    private void AddField(int fieldIndex)
    {
        HasFieldReference = true;
        KeepOnlyWithField(fieldIndex);
    }

    private void AddFieldPosition(XElement pivotArea, string? axisName, int position)
    {
        switch (axisName)
        {
            case "axisRow":
                AddAxisPosition(static pivotTable => pivotTable.RowAxis.Fields);
                break;
            case "axisCol":
                AddAxisPosition(static pivotTable => pivotTable.ColumnAxis.Fields);
                break;
            case "axisPage":
                AddAxisPosition(static pivotTable => pivotTable.Filters.Fields.Select(static field => (FieldIndex)field.Field).ToList());
                break;
            case "axisValues":
                AddDataField(pivotArea, "fieldPosition", position);
                break;
        }

        void AddAxisPosition(Func<XLPivotTable, IReadOnlyList<FieldIndex>> getFields)
        {
            var fields = getFields(_pivotTable);
            if (position < 0 || position >= fields.Count)
                return;

            var field = fields[position];
            if (!field.IsDataField)
                KeepOnlyWithField(field);

            _references.Add(new Reference(pivotArea, "fieldPosition",
                () => GetPosition(getFields(_pivotTable), field),
                target => GetPosition(getFields(target), field)));
        }
    }

    private void AddDataField(XElement element, string attribute, int index)
    {
        if (index < 0 || index >= _pivotTable.DataFields.Count)
            return;

        var dataField = _pivotTable.DataFields[index];
        _references.Add(new Reference(element, attribute,
            () => GetPosition(_pivotTable.DataFields, dataField),
            target => GetPosition(_pivotTable.DataFields, dataField) is var position && position < target.DataFields.Count ? position : -1));
    }

    private void AddItem(XElement element, int fieldIndex, int index)
    {
        if (fieldIndex < 0 || fieldIndex >= _pivotTable.PivotFields.Count)
            return;

        var items = _pivotTable.PivotFields[fieldIndex].Items;
        if (index < 0 || index >= items.Count)
            return;

        var item = items[index];
        _references.Add(new Reference(element, "v",
            () => index < items.Count && items[index] == item ? index : GetPosition(items, item),
            target => GetPosition(target.PivotFields[fieldIndex].Items, item, static (x, y) => x.ItemType == y.ItemType && x.ItemIndex == y.ItemIndex)));
    }

    private static int GetPosition<T>(IReadOnlyList<T> list, T item, Func<T, T, bool>? isSame = null)
    {
        isSame ??= EqualityComparer<T>.Default.Equals;
        for (var i = 0; i < list.Count; ++i)
        {
            if (isSame(list[i], item))
                return i;
        }

        return -1;
    }

    /// <summary>
    /// Get an index from an attribute. Excel writes -2 as an unsigned number.
    /// </summary>
    private static int? GetIndex(XElement element, string attribute)
    {
        return long.TryParse(element.Attribute(attribute)?.Value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value) &&
               value is >= int.MinValue and <= uint.MaxValue
            ? unchecked((int)value)
            : null;
    }

    private static bool IsTrue(XElement element, string attribute) => element.Attribute(attribute)?.Value is "1" or "true";

    /// <summary>
    /// An attribute with an index. The functions get the index of the object. The index is negative, if the object is gone.
    /// </summary>
    private readonly record struct Reference(XElement Element, string Attribute, Func<int> GetIndex, Func<XLPivotTable, int> GetIndexInCopy);
}
