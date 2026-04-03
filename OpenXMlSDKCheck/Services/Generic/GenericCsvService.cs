using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using OpenXMlSDKCheck.Attributes;

namespace OpenXMlSDKCheck.Services.Generic
{
    /// <summary>
    /// Generic service for dynamically importing/exporting entities to/from CSV format.
    /// Uses reflection to discover properties marked with [ExcelColumn] attribute.
    /// Zero hardcoded columns - fully reusable for any entity type.
    /// </summary>
    public class GenericCsvService<T> where T : class, new()
    {
        private readonly List<PropertyMetadata> _properties;

        public GenericCsvService()
        {
            _properties = DiscoverProperties();
        }

        #region Export

        public byte[] ExportToCsv(List<T> data)
        {
            var sb = new StringBuilder();
            var exportProps = _properties.Where(p => p.IncludeInExport).ToList();

            // Header
            sb.AppendLine(string.Join(",", exportProps.Select(p => EscapeCsvField(p.DisplayName))));

            // Data rows
            foreach (var item in data)
            {
                var values = exportProps.Select(p =>
                {
                    var value = p.PropertyInfo.GetValue(item);
                    var formattedValue = FormatValue(value, p.Format);
                    return EscapeCsvField(formattedValue);
                });
                sb.AppendLine(string.Join(",", values));
            }

            return Encoding.UTF8.GetBytes(sb.ToString());
        }

        #endregion

        #region Import

        public List<T> ImportFromCsv(Stream fileStream)
        {
            var results = new List<T>();

            using (var reader = new StreamReader(fileStream, Encoding.UTF8))
            {
                var headerLine = reader.ReadLine();
                if (string.IsNullOrWhiteSpace(headerLine))
                    return results;

                var headers = ParseCsvLine(headerLine);
                var columnMap = BuildColumnMap(headers);

                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    if (string.IsNullOrWhiteSpace(line))
                        continue;

                    var fields = ParseCsvLine(line);
                    var entity = CreateEntityFromRow(columnMap, idx => idx < fields.Count ? fields[idx] : string.Empty);
                    results.Add(entity);
                }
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

        private Dictionary<int, PropertyMetadata> BuildColumnMap(List<string> headers)
        {
            var map = new Dictionary<int, PropertyMetadata>();

            for (int i = 0; i < headers.Count; i++)
            {
                var headerName = headers[i].Trim();
                var prop = _properties.FirstOrDefault(p =>
                    p.IncludeInImport &&
                    (p.DisplayName.Equals(headerName, StringComparison.OrdinalIgnoreCase) ||
                     p.PropertyInfo.Name.Equals(headerName, StringComparison.OrdinalIgnoreCase)));

                if (prop != null)
                    map[i] = prop;
            }

            return map;
        }

        private T CreateEntityFromRow(Dictionary<int, PropertyMetadata> columnMap, Func<int, string> getValue)
        {
            var entity = new T();
            foreach (var kvp in columnMap)
            {
                var index = kvp.Key;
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

        private string EscapeCsvField(string field)
        {
            if (string.IsNullOrEmpty(field))
                return string.Empty;

            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n"))
                return "\"" + field.Replace("\"", "\"\"") + "\"";

            return field;
        }

        private List<string> ParseCsvLine(string line)
        {
            var fields = new List<string>();
            var current = new StringBuilder();
            bool inQuotes = false;

            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (inQuotes)
                {
                    if (c == '"')
                    {
                        if (i + 1 < line.Length && line[i + 1] == '"')
                        {
                            current.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        current.Append(c);
                    }
                }
                else
                {
                    if (c == '"')
                    {
                        inQuotes = true;
                    }
                    else if (c == ',')
                    {
                        fields.Add(current.ToString());
                        current.Clear();
                    }
                    else
                    {
                        current.Append(c);
                    }
                }
            }
            fields.Add(current.ToString());
            return fields;
        }

        #endregion
    }
}
