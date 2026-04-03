using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OpenXMlSDKCheck.Attributes;

namespace OpenXMlSDKCheck.Services.Generic
{
    /// <summary>
    /// Generic service for dynamically importing/exporting entities to/from Excel formats (.xlsx, .xls).
    /// Uses reflection to discover properties marked with [ExcelColumn] attribute.
    /// Zero hardcoded columns - fully reusable for any entity type.
    /// </summary>
    public class GenericExcelService<T> where T : class, new()
    {
        private readonly List<PropertyMetadata> _properties;

        public GenericExcelService()
        {
            _properties = DiscoverProperties();
        }

        #region Export

        public byte[] ExportToXlsx(List<T> data)
        {
            using (var ms = new MemoryStream())
            {
                using (var document = SpreadsheetDocument.Create(ms, SpreadsheetDocumentType.Workbook))
                {
                    var workbookPart = document.AddWorkbookPart();
                    workbookPart.Workbook = new Workbook();

                    var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                    worksheetPart.Worksheet = new Worksheet(new SheetData());

                    var sheets = workbookPart.Workbook.AppendChild(new Sheets());
                    var sheet = new Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = 1,
                        Name = typeof(T).Name
                    };
                    sheets.Append(sheet);

                    var sheetData = worksheetPart.Worksheet.GetFirstChild<SheetData>();

                    // Header row
                    var headerRow = new Row();
                    foreach (var prop in _properties.Where(p => p.IncludeInExport))
                    {
                        headerRow.Append(CreateCell(prop.DisplayName));
                    }
                    sheetData.AppendChild(headerRow);

                    // Data rows
                    foreach (var item in data)
                    {
                        var dataRow = new Row();
                        foreach (var prop in _properties.Where(p => p.IncludeInExport))
                        {
                            var value = prop.PropertyInfo.GetValue(item);
                            var formattedValue = FormatValue(value, prop.Format);
                            dataRow.Append(CreateCell(formattedValue));
                        }
                        sheetData.AppendChild(dataRow);
                    }

                    workbookPart.Workbook.Save();
                }
                return ms.ToArray();
            }
        }

        public byte[] ExportToXls(List<T> data)
        {
            var exportProps = _properties.Where(p => p.IncludeInExport).ToList();

            var sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            sb.AppendLine("<?mso-application progid=\"Excel.Sheet\"?>");
            sb.AppendLine("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"");
            sb.AppendLine(" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">");
            sb.AppendFormat(" <Worksheet ss:Name=\"{0}\">\n", XmlEscape(typeof(T).Name));
            sb.AppendFormat("  <Table ss:ExpandedColumnCount=\"{0}\" ss:ExpandedRowCount=\"{1}\">\n", 
                exportProps.Count, data.Count + 1);

            // Header
            sb.AppendLine("   <Row>");
            foreach (var prop in exportProps)
            {
                sb.AppendFormat("    <Cell><Data ss:Type=\"String\">{0}</Data></Cell>\n", XmlEscape(prop.DisplayName));
            }
            sb.AppendLine("   </Row>");

            // Data rows
            foreach (var item in data)
            {
                sb.AppendLine("   <Row>");
                foreach (var prop in exportProps)
                {
                    var value = prop.PropertyInfo.GetValue(item);
                    var (dataType, formattedValue) = GetXmlCellValue(value, prop.Format);
                    sb.AppendFormat("    <Cell><Data ss:Type=\"{0}\">{1}</Data></Cell>\n", dataType, XmlEscape(formattedValue));
                }
                sb.AppendLine("   </Row>");
            }

            sb.AppendLine("  </Table>");
            sb.AppendLine(" </Worksheet>");
            sb.AppendLine("</Workbook>");
            return Encoding.UTF8.GetBytes(sb.ToString());
        }

        #endregion

        #region Import

        public List<T> ImportFromXlsx(Stream fileStream)
        {
            var results = new List<T>();

            using (var document = SpreadsheetDocument.Open(fileStream, false))
            {
                var workbookPart = document.WorkbookPart;
                var worksheetPart = workbookPart.WorksheetParts.First();
                var sheetData = worksheetPart.Worksheet.GetFirstChild<SheetData>();
                var rows = sheetData.Elements<Row>().ToList();

                if (rows.Count < 2)
                    return results;

                // Build column map from header row
                var headerCells = rows[0].Elements<Cell>().ToList();
                var columnMap = BuildColumnMap(headerCells.Select((c, i) => new { Index = i, Name = GetCellValue(workbookPart, c) }).ToList());

                // Import data rows
                for (int i = 1; i < rows.Count; i++)
                {
                    var cells = rows[i].Elements<Cell>().ToList();
                    var entity = CreateEntityFromRow(columnMap, idx => idx < cells.Count ? GetCellValue(workbookPart, cells[idx]) : string.Empty);
                    results.Add(entity);
                }
            }
            return results;
        }

        public List<T> ImportFromXls(Stream fileStream)
        {
            using (var ms = new MemoryStream())
            {
                fileStream.CopyTo(ms);
                ms.Position = 0;

                var content = DetectXlsFormat(ms);
                ms.Position = 0;

                switch (content)
                {
                    case XlsFormat.SpreadsheetML:
                        return ImportFromSpreadsheetML(ms);
                    case XlsFormat.OpenXml:
                        return ImportFromXlsx(ms);
                    default:
                        throw new NotSupportedException(
                            "This .xls file format is not supported. Please convert to .xlsx or SpreadsheetML XML format.");
                }
            }
        }

        private List<T> ImportFromSpreadsheetML(Stream stream)
        {
            var results = new List<T>();
            var doc = new System.Xml.XmlDocument();
            doc.Load(stream);

            var nsmgr = new System.Xml.XmlNamespaceManager(doc.NameTable);
            nsmgr.AddNamespace("ss", "urn:schemas-microsoft-com:office:spreadsheet");

            var rows = doc.SelectNodes("//ss:Worksheet[1]/ss:Table/ss:Row", nsmgr);
            if (rows == null || rows.Count < 2)
                return results;

            // Header row
            var headerCells = rows[0].SelectNodes("ss:Cell/ss:Data", nsmgr);
            var columnMap = BuildColumnMap(headerCells.Cast<System.Xml.XmlNode>().Select((n, i) => new { Index = i, Name = n.InnerText.Trim() }).ToList());

            // Data rows
            for (int i = 1; i < rows.Count; i++)
            {
                var cells = rows[i].SelectNodes("ss:Cell/ss:Data", nsmgr);
                var entity = CreateEntityFromRow(columnMap, idx => idx < cells.Count ? cells[idx].InnerText : string.Empty);
                results.Add(entity);
            }
            return results;
        }

        #endregion

        #region Helpers

        private class PropertyMetadata
        {
            public PropertyInfo PropertyInfo { get; set; }
            public string DisplayName { get; set; }
            public int Order { get; set; }
            public bool IncludeInImport { get; set; }
            public bool IncludeInExport { get; set; }
            public string Format { get; set; }
        }

        private List<PropertyMetadata> DiscoverProperties()
        {
            var props = typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.CanRead && p.CanWrite)
                .Select(p =>
                {
                    var attr = p.GetCustomAttribute<ExcelColumnAttribute>();
                    return new PropertyMetadata
                    {
                        PropertyInfo = p,
                        DisplayName = attr?.ColumnName ?? p.Name,
                        Order = attr?.Order ?? int.MaxValue,
                        IncludeInImport = attr?.IncludeInImport ?? true,
                        IncludeInExport = attr?.IncludeInExport ?? true,
                        Format = attr?.Format
                    };
                })
                .OrderBy(p => p.Order)
                .ThenBy(p => p.DisplayName)
                .ToList();

            return props;
        }

        private Dictionary<string, PropertyMetadata> BuildColumnMap<THeader>(List<THeader> headers) where THeader : class
        {
            var map = new Dictionary<string, PropertyMetadata>(StringComparer.OrdinalIgnoreCase);
            var indexProp = typeof(THeader).GetProperty("Index");
            var nameProp = typeof(THeader).GetProperty("Name");

            foreach (var header in headers)
            {
                var headerName = nameProp.GetValue(header)?.ToString()?.Trim();
                if (string.IsNullOrWhiteSpace(headerName))
                    continue;

                var prop = _properties.FirstOrDefault(p => 
                    p.IncludeInImport && 
                    (p.DisplayName.Equals(headerName, StringComparison.OrdinalIgnoreCase) || 
                     p.PropertyInfo.Name.Equals(headerName, StringComparison.OrdinalIgnoreCase)));

                if (prop != null)
                {
                    var index = (int)indexProp.GetValue(header);
                    map[index.ToString()] = prop;
                }
            }
            return map;
        }

        private T CreateEntityFromRow(Dictionary<string, PropertyMetadata> columnMap, Func<int, string> getValue)
        {
            var entity = new T();
            foreach (var kvp in columnMap)
            {
                var index = int.Parse(kvp.Key);
                var prop = kvp.Value;
                var rawValue = getValue(index);

                if (string.IsNullOrWhiteSpace(rawValue))
                    continue;

                try
                {
                    var convertedValue = ConvertValue(rawValue, prop.PropertyInfo.PropertyType);
                    prop.PropertyInfo.SetValue(entity, convertedValue);
                }
                catch
                {
                    // Skip invalid values
                }
            }
            return entity;
        }

        private object ConvertValue(string value, Type targetType)
        {
            if (string.IsNullOrWhiteSpace(value))
                return targetType.IsValueType ? Activator.CreateInstance(targetType) : null;

            var underlyingType = Nullable.GetUnderlyingType(targetType) ?? targetType;

            if (underlyingType == typeof(string))
                return value;
            if (underlyingType == typeof(int))
                return int.Parse(value);
            if (underlyingType == typeof(decimal))
                return decimal.Parse(value);
            if (underlyingType == typeof(double))
                return double.Parse(value);
            if (underlyingType == typeof(DateTime))
                return DateTime.Parse(value);
            if (underlyingType == typeof(bool))
                return bool.Parse(value);

            return Convert.ChangeType(value, underlyingType);
        }

        private string FormatValue(object value, string format)
        {
            if (value == null)
                return string.Empty;

            if (!string.IsNullOrEmpty(format) && value is IFormattable formattable)
                return formattable.ToString(format, null);

            return value.ToString();
        }

        private (string dataType, string value) GetXmlCellValue(object value, string format)
        {
            if (value == null)
                return ("String", string.Empty);

            var type = value.GetType();
            var underlyingType = Nullable.GetUnderlyingType(type) ?? type;

            // If a format is specified, always use String type to preserve formatting
            if (!string.IsNullOrEmpty(format))
                return ("String", FormatValue(value, format));

            // For numeric types without format, use Number type with raw values
            if (underlyingType == typeof(int))
                return ("Number", value.ToString());

            if (underlyingType == typeof(decimal))
                return ("Number", ((decimal)value).ToString(System.Globalization.CultureInfo.InvariantCulture));

            if (underlyingType == typeof(double))
                return ("Number", ((double)value).ToString(System.Globalization.CultureInfo.InvariantCulture));

            if (underlyingType == typeof(float))
                return ("Number", ((float)value).ToString(System.Globalization.CultureInfo.InvariantCulture));

            if (underlyingType == typeof(DateTime))
                return ("DateTime", ((DateTime)value).ToString("s"));

            // For everything else, use String type
            return ("String", value.ToString());
        }

        private Cell CreateCell(string text)
        {
            return new Cell
            {
                DataType = CellValues.String,
                CellValue = new CellValue(text ?? string.Empty)
            };
        }

        private string GetCellValue(WorkbookPart workbookPart, Cell cell)
        {
            if (cell.CellValue == null)
                return string.Empty;

            string value = cell.CellValue.InnerText;

            if (cell.DataType != null && cell.DataType.Value == CellValues.SharedString)
            {
                var sst = workbookPart.SharedStringTablePart.SharedStringTable;
                value = sst.ElementAt(int.Parse(value)).InnerText;
            }

            return value;
        }

        private string XmlEscape(string value)
        {
            if (string.IsNullOrEmpty(value))
                return string.Empty;
            return System.Security.SecurityElement.Escape(value);
        }

        private enum XlsFormat { SpreadsheetML, OpenXml, Unsupported }

        private XlsFormat DetectXlsFormat(MemoryStream ms)
        {
            var buffer = new byte[Math.Min(512, ms.Length)];
            ms.Read(buffer, 0, buffer.Length);
            ms.Position = 0;

            var header = Encoding.UTF8.GetString(buffer).TrimStart();

            if (header.StartsWith("<?xml", StringComparison.OrdinalIgnoreCase) &&
                header.Contains("urn:schemas-microsoft-com:office:spreadsheet"))
                return XlsFormat.SpreadsheetML;

            if (buffer.Length >= 4 && buffer[0] == 0x50 && buffer[1] == 0x4B && 
                buffer[2] == 0x03 && buffer[3] == 0x04)
                return XlsFormat.OpenXml;

            return XlsFormat.Unsupported;
        }

        #endregion
    }
}
