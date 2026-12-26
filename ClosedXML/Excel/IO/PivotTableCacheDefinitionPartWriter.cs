using ClosedXML.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml;
using System;
using System.Diagnostics;
using System.Linq;
using ClosedXML.Extensions;
using ClosedXML.IO;
using static ClosedXML.Excel.XLWorkbook;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace ClosedXML.Excel.IO
{
    internal class PivotTableCacheDefinitionPartWriter
    {
        /// <summary>
        /// Get the relationship id for the records of a new cache part. The relationships to external workbooks keep their
        /// ids from the loaded file.
        /// </summary>
        internal static string GetRecordsRelId(XLPivotCache pivotCache)
        {
            var number = 1;
            while (pivotCache.ExternalRelationships.Any(relationship => relationship.Id == $"rId{number}"))
                number++;

            return $"rId{number}";
        }

        /// <summary>
        /// Write the changes to the part of a cache that no pivot table on a worksheet uses. These are a changed source and the
        /// new ids of the number formats. The other content of the part stays the same.
        /// </summary>
        internal static void UpdateContent(PivotTableCacheDefinitionPart cachePart, XLPivotCache pivotCache, SaveContext context)
        {
            if (cachePart.PivotCacheDefinition is not { } definition)
                return;

            if (definition.CacheSource is { } cacheSource)
                UpdateSource(cacheSource, pivotCache.Source);

            foreach (var cacheField in definition.CacheFields?.Elements<CacheField>() ?? [])
            {
                if (cacheField.NumberFormatId?.Value is not { } oldId || XStringConvert.Decode(cacheField.Name?.Value) is not { } name)
                    continue;

                var numberFormat = pivotCache.TryGetFieldIndex(name, out var fieldIndex) ? pivotCache.GetFieldValues(fieldIndex).NumberFormatValue : null;
                if (numberFormat is not null)
                    cacheField.NumberFormatId = checked((uint)context.GetNumberFormatId(numberFormat)!.Value);
                else if (oldId >= XLWorkbookStyles.FirstUserDefinedNumberFormatIndex)
                    cacheField.NumberFormatId = null;
            }
        }

        /// <summary>
        /// Write a changed source to the element from the file. The element can have content that ClosedXML does not use, for
        /// example the name of the connection to a data model.
        /// </summary>
        private static void UpdateSource(CacheSource cacheSource, IXLPivotSource source)
        {
            if (source is XLPivotSourceReference reference && cacheSource.WorksheetSource is { } worksheetSource)
            {
                if (reference.UsesName)
                {
                    worksheetSource.Name = reference.Name;
                }
                else
                {
                    worksheetSource.Reference = GetReference(worksheetSource.Reference, reference.Area.Value.Area);
                    worksheetSource.Sheet = reference.Area.Value.Name;
                }
            }
            else if (source is XLPivotSourceConsolidation consolidation && cacheSource.Consolidation?.RangeSets is { } rangeSets)
            {
                foreach (var (element, rangeSet) in rangeSets.Elements<RangeSet>().Zip(consolidation.RangeSets))
                {
                    if (rangeSet.UsesName)
                    {
                        element.Name = rangeSet.TableOrName;
                    }
                    else
                    {
                        element.Reference = GetReference(element.Reference, rangeSet.Area.Value.Area);
                        element.Sheet = rangeSet.Area.Value.Name;
                    }
                }
            }

            // The text of the file can be different from the text of the area, for example $A$1:$B$2.
            static string GetReference(StringValue? oldReference, Area area)
            {
                return oldReference?.Value is { } text && Area.TryParse(text.AsSpan(), out var oldArea) && oldArea == area ? text : area.ToString();
            }
        }

        internal static void GenerateContent(
            PivotTableCacheDefinitionPart pivotTableCacheDefinitionPart,
            XLPivotCache pivotCache,
            SaveContext context)
        {
            var pivotCacheDefinition = pivotTableCacheDefinitionPart.PivotCacheDefinition;

            if (pivotCacheDefinition == null)
            {
                pivotCacheDefinition = new PivotCacheDefinition { Id = GetRecordsRelId(pivotCache) };

                pivotCacheDefinition.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                pivotTableCacheDefinitionPart.PivotCacheDefinition = pivotCacheDefinition;
            }

            var existingRelIds = pivotTableCacheDefinitionPart.ExternalRelationships.Select(relationship => relationship.Id).ToHashSet();
            foreach (var (relId, type, uri) in pivotCache.ExternalRelationships)
            {
                if (existingRelIds.Add(relId))
                    pivotTableCacheDefinitionPart.AddExternalRelationship(type, uri, relId);
            }

            #region CreatedVersion

            byte createdVersion = XLConstants.PivotTable.CreatedVersion;

            if (pivotCacheDefinition.CreatedVersion?.HasValue ?? false)
                pivotCacheDefinition.CreatedVersion = Math.Max(createdVersion, pivotCacheDefinition.CreatedVersion.Value);
            else
                pivotCacheDefinition.CreatedVersion = createdVersion;

            #endregion CreatedVersion

            #region RefreshedVersion

            byte refreshedVersion = XLConstants.PivotTable.RefreshedVersion;
            if (pivotCacheDefinition.RefreshedVersion?.HasValue ?? false)
                pivotCacheDefinition.RefreshedVersion = Math.Max(refreshedVersion, pivotCacheDefinition.RefreshedVersion.Value);
            else
                pivotCacheDefinition.RefreshedVersion = refreshedVersion;

            #endregion RefreshedVersion

            #region MinRefreshableVersion

            byte minRefreshableVersion = 3;
            if (pivotCacheDefinition.MinRefreshableVersion?.HasValue ?? false)
                pivotCacheDefinition.MinRefreshableVersion = Math.Max(minRefreshableVersion, pivotCacheDefinition.MinRefreshableVersion.Value);
            else
                pivotCacheDefinition.MinRefreshableVersion = minRefreshableVersion;

            #endregion MinRefreshableVersion

            pivotCacheDefinition.SaveData = pivotCache.SaveSourceData;
            pivotCacheDefinition.RefreshOnLoad = true; //pt.RefreshDataOnOpen

            if (pivotCache.ItemsToRetainPerField == XLItemsToRetain.None)
                pivotCacheDefinition.MissingItemsLimit = 0U;
            else if (pivotCache.ItemsToRetainPerField == XLItemsToRetain.Max)
                pivotCacheDefinition.MissingItemsLimit = XLHelper.MaxRowNumber;
            else if (pivotCacheDefinition.MissingItemsLimit?.Value is 0 or XLHelper.MaxRowNumber)
                pivotCacheDefinition.MissingItemsLimit = null;

            // The optional counts have old values after a refresh. A file without records can have the number of records too.
            if (pivotCacheDefinition.RecordCount is not null && (pivotCache.HasRefreshedRecords || pivotCache.RecordCount > 0))
                pivotCacheDefinition.RecordCount = checked((uint)pivotCache.RecordCount);

            if (pivotCacheDefinition.CacheSource is { } cacheSource)
                UpdateSource(cacheSource, pivotCache.Source);
            else
                pivotCacheDefinition.CacheSource = CreateSource(pivotCache.Source);

            // Begin CacheFields
            var cacheFields = pivotCacheDefinition.CacheFields;
            if (cacheFields == null)
            {
                cacheFields = new CacheFields();
                pivotCacheDefinition.CacheFields = cacheFields;
            }

            if (cacheFields.Count is not null)
                cacheFields.Count = checked((uint)pivotCache.FieldCount);

            for (var fieldIdx = 0; fieldIdx < pivotCache.FieldCount; ++fieldIdx)
            {
                var cacheFieldName = XmlEncoder.EncodeString(pivotCache.FieldNames[fieldIdx], escapeLineFeed: true);
                var fieldValues = pivotCache.GetFieldValues(fieldIdx);
                var xlSharedItems = pivotCache.GetFieldSharedItems(fieldIdx)
                    .GetCellValues()
                    .ToArray();

                var cacheField = (CacheField?)fieldValues.OtherContent?.CloneNode(true) ?? new CacheField();
                cacheField.Name = cacheFieldName;
                if (fieldValues.NumberFormatValue is { } numberFormat)
                    cacheField.NumberFormatId = checked((uint)context.GetNumberFormatId(numberFormat)!.Value);

                cacheFields.AppendChild(cacheField);

                cacheField.Formula = fieldValues.Formula is { } formula ? new StringValue(formula) : null;
                cacheField.DatabaseField = fieldValues.IsDatabaseField ? null : false;
                cacheField.FieldGroup = fieldValues.FieldGroupXml is { } fieldGroupXml
                    ? new FieldGroup(fieldGroupXml)
                    : null;

                // The records have no values for a calculated field or a group field. If such a
                // field has no shared items, Excel writes no sharedItems element. The writer then
                // drops the statistics.
                if (!fieldValues.IsDatabaseField && fieldValues.SharedCount == 0)
                    continue;

                var sharedItems = cacheField.SharedItems ??= new SharedItems();

                var stats = fieldValues.Stats;

                sharedItems.Count = fieldValues.SharedCount != 0 ? checked((uint)xlSharedItems.Length) : null;

                // https://docs.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.shareditems?view=openxml-2.8.1#remarks
                // The following attributes are not required or used if there are no items in sharedItems.
                // - containsBlank
                // - containsSemiMixedTypes
                // - containsMixedTypes
                // - longText

                // Specifies a boolean value that indicates whether this field contains a blank value.
                sharedItems.ContainsBlank = OpenXmlHelper.GetBooleanValue(stats.ContainsBlank, false);

                sharedItems.ContainsDate = OpenXmlHelper.GetBooleanValue(stats.ContainsDate, false);

                // Remember: Blank is not a type in OOXML, but is a value
                var typesCount = 0;
                if (stats.ContainsNumber)
                    typesCount++;

                if (stats.ContainsString)
                    typesCount++;

                if (stats.ContainsDate)
                    typesCount++;

                // ISO29500: Specifies a boolean value that indicates whether this field contains more than one data type.
                // MS-OI29500: In Office, the containsMixedTypes attribute assumes that boolean and error shall be considered part of the string type.
                sharedItems.ContainsMixedTypes = OpenXmlHelper.GetBooleanValue(typesCount > 1, false);

                // ISO29500: Specifies a boolean value that indicates that the field contains at least one value that is not a date.
                sharedItems.ContainsNonDate = OpenXmlHelper.GetBooleanValue(stats.ContainsNonDate, true);

                // Excel will have to repair the cache definition, if both @containsNumber and @containsDate are specified. Likely because
                // ultimately they are both numbers, but date has preference.
                if (stats.ContainsDate)
                {
                    // If the field contains a date, the number values are considered serial date times.

                    // This is an exception to the "1900 is a leap year". Values are saved correctly, i.e starting at 1899-12-30.
                    long? minValueAsDateTime = stats.MinValue is { } minValue ? GetTicks(minValue) : null;
                    long? maxValueAsDateTime = stats.MaxValue is { } maxValue ? GetTicks(maxValue) : null;

                    long? minDateTicks = Min(stats.MinDate?.Ticks, minValueAsDateTime);
                    long? maxDateTicks = Max(stats.MaxDate?.Ticks, maxValueAsDateTime);

                    // @minDate/@maxDate can be present, only if at least one child is a d element.
                    sharedItems.MinDate = minDateTicks is not null ? new DateTime(minDateTicks.Value) : null;
                    sharedItems.MaxDate = maxDateTicks is not null ? new DateTime(maxDateTicks.Value) : null;

                    long GetTicks(double number)
                    {
                        // A date can't have each number. Use the nearest date.
                        const double firstDate = -657434;
                        const double lastDate = 2958465;
                        if (!pivotCache.Workbook.Use1904DateSystem)
                            return DateTime.FromOADate(number.IsValidOADateNumber() ? number : Math.Clamp(number, firstDate, lastDate)).Ticks;

                        if (XLHelper.TryGetDate1904(number, out var date))
                            return date.Ticks;

                        return DateTime.FromOADate(number < 0 ? firstDate : lastDate).Ticks;
                    }

                    static long? Min(long? val1, long? val2)
                    {
                        if (val1 is null || val2 is null)
                            return val1 ?? val2;

                        return Math.Min(val1.Value, val2.Value);
                    }

                    static long? Max(long? val1, long? val2)
                    {
                        if (val1 is null || val2 is null)
                            return val1 ?? val2;

                        return Math.Max(val1.Value, val2.Value);
                    }
                }
                else if (stats.ContainsNumber)
                {
                    // Don't indicate that date field with numbers contains numbers, Excel would refuse to load the file
                    sharedItems.ContainsNumber = OpenXmlHelper.GetBooleanValue(stats.ContainsNumber, false);

                    // @containsInteger has a prerequisite @containsNumber, MS-OI29500: In Office, @containsNumber shall be 1 or true when @containsInteger is specified.
                    // MS-OI29500: In Office, a value of 1 or true for the containsInteger attribute indicates this field contains only integer values and does not contain non - integer numeric values.
                    sharedItems.ContainsInteger = OpenXmlHelper.GetBooleanValue(stats.ContainsInteger, false);

                    sharedItems.MinValue = stats.MinValue;
                    sharedItems.MaxValue = stats.MaxValue;
                }

                // ISO29500: A value of 1 or true indicates at least one text value, and can also contain a mix of other data types and blank values.
                // MS-OI29500: Office expects that the containsSemiMixedTypes attribute is true when the field contains text, blank, boolean or error values.
                var containsSemiMixedTypes = stats.ContainsString || stats.ContainsBlank;
                sharedItems.ContainsSemiMixedTypes = OpenXmlHelper.GetBooleanValue(containsSemiMixedTypes, true);

                // MS-OI29500: In Office, boolean and error are considered strings in the context of the containsString attribute.
                sharedItems.ContainsString = OpenXmlHelper.GetBooleanValue(stats.ContainsString, true);

                sharedItems.LongText = OpenXmlHelper.GetBooleanValue(stats.LongText, false);

                for (var itemIndex = 0; itemIndex < xlSharedItems.Length; ++itemIndex)
                {
                    var value = xlSharedItems[itemIndex];
                    var toAdd = fieldValues.SharedItems.GetElement(itemIndex)?.CloneNode(true) ?? value.Type switch
                    {
                        XLDataType.Blank => new MissingItem(),
                        XLDataType.Boolean => new BooleanItem { Val = value.GetBoolean() },
                        XLDataType.Number => new NumberItem { Val = value.GetNumber() },
                        XLDataType.Text => new StringItem { Val = XmlEncoder.EncodeString(value.GetText(), escapeLineFeed: true) },
                        XLDataType.Error => new ErrorItem { Val = value.GetError().ToFileString() },
                        XLDataType.DateTime => new DateTimeItem { Val = fieldValues.SharedItems.GetValue((uint)itemIndex).GetDateTime() },
                        _ => throw new InvalidOperationException()
                    };
                    sharedItems.AppendChild(toAdd);
                }
            }

            // End CacheFields

            if (context.PivotCacheIds.TryGetValue(pivotCache, out var pivotCacheId))
                SetPivotCacheId(pivotCacheDefinition, pivotCacheId);
        }

        /// <summary>
        /// Write the id that the slicers and the timelines use for the cache.
        /// </summary>
        private static void SetPivotCacheId(PivotCacheDefinition definition, uint pivotCacheId)
        {
            if (PivotCachesWithoutWorksheet.GetExtension(definition) is { } extension)
            {
                extension.PivotCacheId = pivotCacheId;
                return;
            }

            var extensionList = definition.GetFirstChild<PivotCacheDefinitionExtensionList>() ?? definition.AppendChild(new PivotCacheDefinitionExtensionList());
            extensionList.PrependChild(new PivotCacheDefinitionExtension(new X14.PivotCacheDefinition { PivotCacheId = pivotCacheId }) { Uri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}" });
        }

        private static CacheSource CreateSource(IXLPivotSource source)
        {
            var cacheSource = new CacheSource();

            if (source is XLPivotSourceReference localSource)
            {
                // The attribute has the name of the sheet without quotes, also for a name with a space.
                var worksheetSource = localSource.UsesName
                    ? new WorksheetSource { Name = localSource.Name }
                    : new WorksheetSource { Reference = localSource.Area.Value.Area.ToString(), Sheet = localSource.Area.Value.Name };
                cacheSource.Type = SourceValues.Worksheet;
                cacheSource.AddChild(worksheetSource);
            }
            else if (source is XLPivotSourceExternalWorkbook externalSource)
            {
                var worksheetSource = externalSource.UsesName
                    ? new WorksheetSource { Id = externalSource.RelId, Name = externalSource.TableOrName }
                    : new WorksheetSource { Id = externalSource.RelId, Sheet = externalSource.Area.Value.Name, Reference = externalSource.Area.Value.Area.ToString() };
                cacheSource.Type = SourceValues.Worksheet;
                cacheSource.AddChild(worksheetSource);
            }
            else if (source is XLPivotSourceConnection connectionSource)
            {
                cacheSource.Type = SourceValues.External;
                cacheSource.ConnectionId = connectionSource.ConnectionId;
            }
            else if (source is XLPivotSourceConsolidation consolidationSource)
            {
                cacheSource.Type = SourceValues.Consolidation;
                var consolidation = new Consolidation
                {
                    AutoPage = consolidationSource.AutoPage
                };

                // OpenXML SDK has few bugs here. Use AppendChild to add more children, AddChild keeps only one child. 
                if (consolidationSource.Pages.Count > 0)
                {
                    var pages = new Pages();
                    foreach (var xlPageFilter in consolidationSource.Pages)
                    {
                        var page = new Page();
                        foreach (var xlPageItem in xlPageFilter.PageItems)
                            page.AppendChild(new PageItem { Name = xlPageItem });

                        pages.AppendChild(page);
                    }

                    consolidation.AddChild(pages);
                }

                var rangeSets = new RangeSets();
                foreach (var xlRangeSet in consolidationSource.RangeSets)
                {
                    var indexes = xlRangeSet.Indexes;
                    var rangeSet = new RangeSet
                    {
                        FieldItemIndexPage1 = indexes.Count > 0 ? indexes[0] : null,
                        FieldItemIndexPage2 = indexes.Count > 1 ? indexes[1] : null,
                        FieldItemIndexPage3 = indexes.Count > 2 ? indexes[2] : null,
                        FieldItemIndexPage4 = indexes.Count > 3 ? indexes[3] : null,
                    };

                    // Properties can't be set to null and be skipped, OpenXML SDK would
                    // write out empty string. Don't touch them unless setting a value.
                    if (xlRangeSet.RelId is not null)
                        rangeSet.Id = xlRangeSet.RelId;

                    if (xlRangeSet.UsesName)
                    {
                        rangeSet.Name = xlRangeSet.TableOrName;
                    }
                    else
                    {
                        var rangeArea = xlRangeSet.Area.Value;
                        rangeSet.Sheet = rangeArea.Name;
                        rangeSet.Reference = rangeArea.Area.ToString();
                    }

                    rangeSets.AppendChild(rangeSet);
                }

                consolidation.AddChild(rangeSets);
                cacheSource.AddChild(consolidation);
            }
            else if (source is XLPivotSourceScenario)
            {
                cacheSource.Type = SourceValues.Scenario;
            }
            else
            {
                throw new UnreachableException();
            }

            return cacheSource;
        }
    }
}
