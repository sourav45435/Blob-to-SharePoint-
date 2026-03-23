using BlobToSharePointMigrator.Core.Models;

namespace BlobToSharePointMigrator.Core.Interfaces
{
    /// <summary>
    /// Scans an Azure Blob Storage container and returns a full inventory
    /// of all files matching the configured extensions.
    /// </summary>
    public interface IBlobInventoryService
    {
        /// <summary>
        /// Enumerates all blobs in the configured container, returning one
        /// <see cref="BlobInventoryItem"/> per file. Filtered to supported
        /// document types (.pdf, .csv, .html, .htm) only.
        /// </summary>
        IAsyncEnumerable<BlobInventoryItem> InventoryAsync(
            CancellationToken cancellationToken = default);

        /// <summary>
        /// Returns total count + size of blobs without downloading full metadata.
        /// Useful for pre-flight checks.
        /// </summary>
        Task<(int Count, long TotalBytes)> GetSummaryAsync(
            CancellationToken cancellationToken = default);
    }
}