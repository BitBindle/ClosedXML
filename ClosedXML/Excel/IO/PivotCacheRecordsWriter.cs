using System;
using System.IO;
using System.Xml;
using ClosedXML.Extensions;
using ClosedXML.Utils;
using DocumentFormat.OpenXml.Packaging;
using static ClosedXML.Excel.IO.OpenXmlConst;

namespace ClosedXML.Excel.IO
{
    internal class PivotCacheRecordsWriter
    {
        internal static void WriteContent(PivotTableCacheRecordsPart recordsPart, XLPivotCache pivotCache)
        {
            var settings = new XmlWriterSettings
            {
                Encoding = XLHelper.NoBomUTF8
            };

            using var partStream = recordsPart.GetStream(FileMode.Create);
            using var xml = XmlWriter.Create(partStream, settings);

            xml.WriteStartDocument();
            xml.WriteStartElement("pivotCacheRecords", Main2006SsNs);
            xml.WriteAttributeString("xmlns", "r", null, RelationshipsNs);
            xml.WriteAttributeString("xmlns", "mc", null, MarkupCompatibilityNs);

            // Mark revision as ignorable extension
            xml.WriteAttributeString("mc", "Ignorable", null, "xr");
            xml.WriteAttributeString("xmlns", "xr", null, RevisionNs);

            var recordCount = pivotCache.RecordCount;
            // A record has values only for database fields.
            var databaseFieldIndexes = pivotCache.GetDatabaseFieldIndexes();
            for (var recordIdx = 0; recordIdx < recordCount; ++recordIdx)
            {
                xml.WriteStartElement("r");
                foreach (var fieldIdx in databaseFieldIndexes)
                {
                    var fieldValues = pivotCache.GetFieldValues(fieldIdx);
                    var value = fieldValues.GetValue(recordIdx);
                    switch (value.Type)
                    {
                        case XLPivotCacheValueType.Missing:
                            xml.WriteEmptyElement("m");
                            break;
                        case XLPivotCacheValueType.Number:
                            xml.WriteStartElement("n");
                            xml.WriteAttribute("v", value.GetNumber());
                            xml.WriteEndElement();
                            break;
                        case XLPivotCacheValueType.Boolean:
                            xml.WriteStartElement("b");
                            xml.WriteAttribute("v", value.GetBoolean());
                            xml.WriteEndElement();
                            break;
                        case XLPivotCacheValueType.Error:
                            xml.WriteStartElement("e");
                            xml.WriteAttribute("v", value.GetError().ToFileString());
                            xml.WriteEndElement();
                            break;
                        case XLPivotCacheValueType.String:
                            xml.WriteStartElement("s");
                            xml.WriteAttribute("v", XmlEncoder.EncodeString(fieldValues.GetText(value), escapeLineFeed: true));
                            xml.WriteEndElement();
                            break;
                        case XLPivotCacheValueType.DateTime:
                            xml.WriteStartElement("d");
                            xml.WriteAttribute("v", value.GetDateTime());
                            xml.WriteEndElement();
                            break;
                        case XLPivotCacheValueType.Index:
                            xml.WriteStartElement("x");
                            xml.WriteAttribute("v", value.GetIndex());
                            xml.WriteEndElement();
                            break;
                        default:
                            throw new NotSupportedException();
                    }
                }
                xml.WriteEndElement(); // r
            }

            xml.WriteEndElement(); // pivotCacheRecords
        }
    }
}
