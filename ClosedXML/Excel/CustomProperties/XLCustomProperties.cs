using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.VariantTypes;

namespace ClosedXML.Excel
{
    internal class XLCustomProperties: IXLCustomProperties, IEnumerable<IXLCustomProperty>
    {
        XLWorkbook workbook;
        public XLCustomProperties(XLWorkbook workbook)
        {
            this.workbook = workbook;
        }

        private Dictionary<String, IXLCustomProperty> customProperties = new Dictionary<String, IXLCustomProperty>();
        public void Add(IXLCustomProperty customProperty)
        {
            customProperties.Add(customProperty.Name, customProperty);
        }
        public void Add<T>(String name, T value)
        {
            ArgumentNullException.ThrowIfNull(value);
            var cp = new XLCustomProperty(workbook, name, value);
            Add(cp);
        }

        /// <summary>
        /// Properties from the file with a type that has no value in ClosedXML, for example a vector. The save writes them back.
        /// </summary>
        internal List<CustomDocumentProperty> Unsupported { get; } = new();

        /// <summary>
        /// Add a property from a file.
        /// </summary>
        internal void Load(CustomDocumentProperty source)
        {
            var name = source.Name?.Value;
            if (string.IsNullOrWhiteSpace(name))
                return;

            var element = (CustomDocumentProperty)source.CloneNode(true);
            if (ReadValue(element) is { } value && !customProperties.ContainsKey(name))
                Add(new XLCustomProperty(workbook, name, value) { Source = element });
            else
                Unsupported.Add(element);
        }

        private static Object? ReadValue(CustomDocumentProperty source)
        {
            var element = source.Elements().FirstOrDefault(e => e is not OpenXmlMiscNode);
            var text = element?.InnerText ?? string.Empty;
            try
            {
                return element switch
                {
                    VTLPWSTR or VTLPSTR or VTBString => text,
                    VTFileTime or VTDate => ReadDateTime(text),
                    VTBool vtBool => ReadBoolean(vtBool),
                    VTDouble or VTFloat or VTDecimal or
                        VTByte or VTShort or VTInt32 or VTInt64 or VTInteger or
                        VTUnsignedByte or VTUnsignedShort or VTUnsignedInt32 or VTUnsignedInt64 or VTUnsignedInteger => XmlConvert.ToDouble(text),
                    _ => null,
                };
            }
            catch (FormatException)
            {
                // The text does not have the format of the type. Keep the property, but it has no value.
                return null;
            }

            static bool ReadBoolean(VTBool element)
            {
                // Some programs write True. The save must write the lower case text, because only this text is valid.
                element.Text = element.Text.ToLowerInvariant();
                return XmlConvert.ToBoolean(element.Text);
            }

            static DateTime ReadDateTime(string text)
            {
                // A fraction of a second and a time zone are optional. A time in UTC becomes a local time.
                var dateTime = XmlConvert.ToDateTime(text, XmlDateTimeSerializationMode.RoundtripKind);
                return dateTime.Kind == DateTimeKind.Utc ? dateTime.ToLocalTime() : dateTime;
            }
        }

        public void Delete(String name)
        {
            customProperties.Remove(name);
            Unsupported.RemoveAll(p => p.Name?.Value == name);
        }
        public IXLCustomProperty CustomProperty(String name)
        {
            return customProperties[name];
        }

        public IEnumerator<IXLCustomProperty> GetEnumerator()
        {
            return customProperties.Values.GetEnumerator();
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }

      
    }
}
