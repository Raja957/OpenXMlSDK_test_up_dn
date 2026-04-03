using System;

namespace OpenXMlSDKCheck.Attributes
{
    /// <summary>
    /// Marks a property for inclusion in Excel/CSV import/export operations.
    /// Provides metadata for column ordering, display names, and formatting.
    /// </summary>
    [AttributeUsage(AttributeTargets.Property, AllowMultiple = false)]
    public class ExcelColumnAttribute : Attribute
    {
        /// <summary>
        /// Display name for the column header. If null, uses property name.
        /// </summary>
        public string ColumnName { get; set; }

        /// <summary>
        /// Order of the column in the export (0-based). If not set, alphabetical order is used.
        /// </summary>
        public int Order { get; set; } = int.MaxValue;

        /// <summary>
        /// Whether to include this column in import operations.
        /// </summary>
        public bool IncludeInImport { get; set; } = true;

        /// <summary>
        /// Whether to include this column in export operations.
        /// </summary>
        public bool IncludeInExport { get; set; } = true;

        /// <summary>
        /// Format string for the value (e.g., "C" for currency, "N2" for 2 decimals).
        /// </summary>
        public string Format { get; set; }

        public ExcelColumnAttribute()
        {
        }

        public ExcelColumnAttribute(string columnName, int order = int.MaxValue)
        {
            ColumnName = columnName;
            Order = order;
        }
    }
}
