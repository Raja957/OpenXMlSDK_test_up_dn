using System.Collections.Generic;
using System.IO;

namespace OpenXMlSDKCheck.Services.Generic
{
    /// <summary>
    /// Generic interface for importing/exporting any entity type to/from Excel and CSV files.
    /// Implementations use reflection to dynamically discover properties marked with [ExcelColumn].
    /// </summary>
    /// <typeparam name="T">Entity type to import/export</typeparam>
    public interface IFileImportExportService<T> where T : class, new()
    {
        /// <summary>
        /// Exports a list of entities to the specified file format.
        /// </summary>
        /// <param name="data">List of entities to export</param>
        /// <param name="format">File format (xlsx, xls, csv)</param>
        /// <returns>File bytes</returns>
        byte[] Export(List<T> data, FileFormat format);

        /// <summary>
        /// Imports entities from a file stream.
        /// </summary>
        /// <param name="fileStream">File stream to read from</param>
        /// <param name="format">File format (xlsx, xls, csv)</param>
        /// <returns>List of imported entities</returns>
        List<T> Import(Stream fileStream, FileFormat format);
    }

    public enum FileFormat
    {
        Xlsx,
        Xls,
        Csv
    }
}
