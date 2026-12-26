using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Xml.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// A field that describes calculation of value to display in the <see cref="XLPivotAreaType.Data"/>
/// area of pivot table.
/// </summary>
internal class XLPivotDataField : IXLPivotValue
{
    private const int BaseFieldDefaultValue = -1;
    private const int BaseItemPreviousValue = 1048828;
    private const int BaseItemNextValue = 1048829;
    private const int BaseItemDefaultValue = 1048832;

    private readonly XLPivotTable _pivotTable;

    /// <summary>
    /// The source name of a data field that the pivot table no longer has. The user can keep the object, but its
    /// <see cref="Field"/> can then be the index of a different field.
    /// </summary>
    private string? _removedSourceName;

    private XLNumberFormat? _numberFormat;
    private int _baseField = BaseFieldDefaultValue;
    private uint _baseItem = BaseItemDefaultValue;
    private XLPivotCalculation _showDataAsFormat = XLPivotCalculation.Normal;
    private XLPivotSummary _subtotal = XLPivotSummary.Sum;

    internal XLPivotDataField(XLPivotTable pivotTable, int field)
    {
        _pivotTable = pivotTable;
        Field = field;
    }

    /// <summary>
    /// Custom name of the data field (e.g. <em>Sum of Sold</em>). Can be left empty to keep same
    /// as source name. Use <see cref="CustomName"/> to get value with fallback.
    /// </summary>
    /// <remarks>
    /// For data fields, the name is duplicated at <see cref="XLPivotTableField.Name"/> and here.
    /// This property has a preference.
    /// </remarks>
    internal string? DataFieldName { get; set; }

    /// <summary>
    /// Field index to <see cref="XLPivotTable.PivotFields"/>.
    /// </summary>
    /// <remarks>
    /// Unlike axis, this field index can't be <c>-2</c> for data fields. That field can't be in
    /// the data area.
    /// </remarks>
    internal int Field { get; private set; }

    /// <summary>
    /// An aggregation function that calculates the value to display in the data cells of pivot area.
    /// </summary>
    public XLPivotSummary Subtotal
    {
        get => _subtotal;
        set => _subtotal = value;
    }

    /// <summary>
    /// A calculation takes value calculated by <see cref="Subtotal"/> aggregation and transforms
    /// it into the final value to display to the user. The calculation might need
    /// <see cref="BaseField"/> and/or <see cref="BaseItem"/>.
    /// </summary>
    public XLPivotCalculation ShowDataAsFormat
    {
        get => _showDataAsFormat;
        init => _showDataAsFormat = value;
    }

    /// <summary>
    /// Index to the base field (<see cref="XLPivotTable.PivotFields"/>) when
    /// <see cref="ShowDataAsFormat"/> needs a field for its calculation.
    /// </summary>
    public int BaseField
    {
        get => _baseField;
        init => _baseField = value;
    }

    /// <summary>
    /// Index to the base item of <see cref="BaseField"/> when <see cref="ShowDataAsFormat"/> needs
    /// an item for its calculation.
    /// </summary>
    public uint BaseItem
    {
        get => _baseItem;
        init => _baseItem = value;
    }

    /// <summary>
    /// Gets <c>true</c> for a data field with a base field and a base item that has a value. Gets
    /// <c>false</c> for a base item that is not set, the previous item or the next item.
    /// </summary>
    internal bool HasBaseItemValue =>
        _baseField != BaseFieldDefaultValue &&
        _baseItem is not (BaseItemDefaultValue or BaseItemPreviousValue or BaseItemNextValue);

    /// <summary>
    /// The base item, if the data field has one. Excel writes the index 0 for a data field that does not use a base item. So the base
    /// field can have no item at that index.
    /// </summary>
    internal XLPivotFieldItem? BaseFieldItem
    {
        get
        {
            if (!HasBaseItemValue || _baseField < 0 || _baseField >= _pivotTable.PivotFields.Count)
                return null;

            var items = _pivotTable.PivotFields[_baseField].Items;
            return _baseItem < items.Count ? items[(int)_baseItem] : null;
        }
    }

    /// <summary>
    /// Formatting to apply to the data field. If <see cref="XLPivotFormat"/> disagree, this has precedence.
    /// </summary>
    internal XLNumberFormat? NumberFormatValue
    {
        get => _numberFormat;
        set
        {
            _numberFormat = value is not null
                ? _pivotTable.Worksheet.Workbook.Styles.RegisterNumberFormat(value.Value)
                : null;
            NumberFormatIdWithoutFormat = null;
        }
    }

    /// <summary>
    /// The <c>numFmtId</c> of the file, if the id is not for a user format and the styles have no format for it. A new
    /// <see cref="NumberFormatValue"/> replaces it.
    /// </summary>
    internal uint? NumberFormatIdWithoutFormat { get; set; }

    /// <summary>
    /// The extensions of the data field. They have no references to the items or the data fields, so they stay as long as the data
    /// field. The attribute <c>x14:dataField@pivotShowAs</c> is a calculation in place of <see cref="ShowDataAsFormat"/>. A new
    /// calculation removes it, because the file format doesn't allow both. Most of its values need a base field.
    /// </summary>
    internal IReadOnlyList<XElement> Extensions { get; set; } = [];

    #region IXLPivotValue

    public string? BaseFieldName
    {
        get
        {
            var sourceNames = _pivotTable.PivotCache.FieldNames;
            if (_baseField < 0 || _baseField >= sourceNames.Count)
                return null;

            return sourceNames[_baseField];
        }
        set
        {
            if (value is null)
            {
                SetBaseField(BaseFieldDefaultValue);
                RemovePivotShowAs();
                _pivotTable.RemoveAxisItems();
                return;
            }

            if (!_pivotTable.TryGetSourceNameFieldIndex(value, out var index))
            {
                throw new ArgumentOutOfRangeException($"Source name '{value}' not found.");
            }

            SetBaseField(index);
            _pivotTable.RemoveAxisItems();
        }
    }

    public XLCellValue BaseItemValue
    {
        get => BaseFieldItem?.GetValue() ?? Blank.Value;
        set
        {
            if (_baseField == BaseFieldDefaultValue)
                throw new InvalidOperationException("Base field not specified for the field.");

            // The base item is a position in the items of the base field, not a shared item index.
            var pivotField = _pivotTable.PivotFields[_baseField];
            var fieldItem = pivotField.GetOrAddItem(value);
            _baseItem = checked((uint)pivotField.IndexOfItem(fieldItem));
            _pivotTable.RemoveAxisItems();
        }
    }

    public XLPivotCalculation Calculation
    {
        get => ShowDataAsFormat;
        set
        {
            _showDataAsFormat = value;
            RemovePivotShowAs();
            _pivotTable.RemoveAxisItems();
        }
    }

    public XLPivotCalculationItem CalculationItem
    {
        get
        {
            return _baseItem switch
            {
                BaseItemPreviousValue => XLPivotCalculationItem.Previous,
                BaseItemNextValue => XLPivotCalculationItem.Next,
                _ => XLPivotCalculationItem.Value,
            };
        }
        set
        {
            switch (value)
            {
                case XLPivotCalculationItem.Previous:
                    _baseItem = BaseItemPreviousValue;
                    break;
                case XLPivotCalculationItem.Next:
                    _baseItem = BaseItemNextValue;
                    break;
                case XLPivotCalculationItem.Value:
                    // Calculation value should be set in tandem with the base item value.
                    // Base item other than prev/next special constants is implicitly a value.
                    if (BaseItem is BaseItemPreviousValue or BaseItemNextValue)
                    {
                        // If value is not yet set, just use unspecified value. User should
                        // set value by calling `BaseItemValue` after calling this, but Excel
                        // accepts valid base field with unspecified item without need to repair.
                        _baseItem = BaseItemDefaultValue;
                    }

                    // When base item is not a valid reference to the field.Items, Excel
                    // tries to repair the workbook, so user should always set base value.
                    break;
                default:
                    throw new UnreachableException();
            }

            _pivotTable.RemoveAxisItems();
        }
    }

    public string CustomName
    {
        get => DataFieldName ?? _removedSourceName ?? _pivotTable.PivotFields[Field].Name ?? _pivotTable.PivotCache.FieldNames[Field];
        set => DataFieldName = value;
    }

    public IXLPivotValueFormat NumberFormat => new XLPivotValueFormat(this);

    public string SourceName => _removedSourceName ?? _pivotTable.PivotCache.FieldNames[Field];

    public XLPivotSummary SummaryFormula
    {
        get => Subtotal;
        set
        {
            _subtotal = value;
            _pivotTable.RemoveAxisItems();
        }
    }

    public IXLPivotValue SetBaseFieldName(string? value)
    {
        BaseFieldName = value;
        return this;
    }

    public IXLPivotValue SetBaseItemValue(XLCellValue value)
    {
        BaseItemValue = value;
        return this;
    }

    public IXLPivotValue SetCalculation(XLPivotCalculation value)
    {
        Calculation = value;
        return this;
    }

    public IXLPivotValue SetCalculationItem(XLPivotCalculationItem value)
    {
        CalculationItem = value;
        return this;
    }

    public IXLPivotValue SetSummaryFormula(XLPivotSummary value)
    {
        SummaryFormula = value;
        return this;
    }

    public IXLPivotValueCombination ShowAsDifferenceFrom(string fieldSourceName)
    {
        BaseFieldName = fieldSourceName;
        SetCalculation(XLPivotCalculation.DifferenceFrom);
        return new XLPivotValueCombination(this);
    }

    public IXLPivotValue ShowAsIndex()
    {
        return SetCalculation(XLPivotCalculation.Index);
    }

    public IXLPivotValue ShowAsNormal()
    {
        return SetCalculation(XLPivotCalculation.Normal);
    }

    public IXLPivotValueCombination ShowAsPercentageDifferenceFrom(string fieldSourceName)
    {
        BaseFieldName = fieldSourceName;
        SetCalculation(XLPivotCalculation.PercentageDifferenceFrom);
        return new XLPivotValueCombination(this);
    }

    public IXLPivotValueCombination ShowAsPercentageFrom(string fieldSourceName)
    {
        BaseFieldName = fieldSourceName;
        SetCalculation(XLPivotCalculation.PercentageOf);
        return new XLPivotValueCombination(this);
    }

    public IXLPivotValue ShowAsPercentageOfColumn()
    {
        return SetCalculation(XLPivotCalculation.PercentageOfColumn);
    }

    public IXLPivotValue ShowAsPercentageOfRow()
    {
        return SetCalculation(XLPivotCalculation.PercentageOfRow);
    }

    public IXLPivotValue ShowAsPercentageOfTotal()
    {
        return SetCalculation(XLPivotCalculation.PercentageOfTotal);
    }

    public IXLPivotValue ShowAsRunningTotalIn(string fieldSourceName)
    {
        BaseFieldName = fieldSourceName;
        return SetCalculation(XLPivotCalculation.RunningTotal);
    }

    #endregion IXPivotValue

    /// <summary>
    /// Keep the source name, because the pivot table no longer updates the <see cref="Field"/>.
    /// </summary>
    internal void OnRemoved(string sourceName) => _removedSourceName = sourceName;

    /// <summary>
    /// Set the field and remove the properties that belong to the old fields and items of the cache. The object stays the same,
    /// because the user can have it.
    /// </summary>
    internal void OnCacheFieldsChanged(int field)
    {
        Field = field;
        _removedSourceName = null;
        _showDataAsFormat = XLPivotCalculation.Normal;
        _baseField = BaseFieldDefaultValue;
        _baseItem = BaseItemDefaultValue;
        NumberFormatValue = null;
        Extensions = [];
    }

    /// <summary>
    /// Update the <see cref="BaseItem"/> after a change of the items of the <see cref="BaseField"/>.
    /// </summary>
    /// <param name="getNewIndex">A function that returns the new index, or null if the item is gone.</param>
    internal void UpdateBaseItem(Func<int, int?> getNewIndex)
    {
        if (HasBaseItemValue)
            _baseItem = (uint?)getNewIndex(checked((int)_baseItem)) ?? BaseItemDefaultValue;
    }

    private void SetBaseField(int baseField)
    {
        // The base item is an index into the items of the old base field.
        if (baseField != _baseField && HasBaseItemValue)
            _baseItem = BaseItemDefaultValue;

        _baseField = baseField;
    }

    private void RemovePivotShowAs()
    {
        Extensions = XLPivotExtensions.RemoveAttribute(Extensions, XLPivotExtensions.X14 + "dataField", "pivotShowAs");
    }
}
