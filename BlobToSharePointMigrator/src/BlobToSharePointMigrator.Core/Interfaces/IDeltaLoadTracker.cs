using BlobToSharePointMigrator.Core.Models;

namespace BlobToSharePointMigrator.Core.Interfaces
{
    /// <summary>
    /// Persists the set of already-migrated blobs so that reruns
    /// only process new or changed content (delta loads).
    /// State is stored as a JSON file on the local filesystem
    /// (or optionally in an Azure Blob).
    /// </summary>
    public interface IDeltaLoadTracker
    {
        /// <summary>Loads the persisted state from disk/storage.</summary>
        Task LoadAsync(CancellationToken cancellationToken = default);

        /// <summary>
        /// Returns true if this blob has already been successfully migrated
        /// in a previous run (matched by blob name + ETag).
        /// </summary>
        bool IsAlreadyMigrated(BlobInventoryItem item);

        /// <summary>Marks a blob as successfully migrated.</summary>
        void MarkMigrated(BlobInventoryItem item, string sharePointUrl);

        /// <summary>Persists the current state to disk/storage.</summary>
        Task SaveAsync(CancellationToken cancellationToken = default);

        /// <summary>Returns a count of all tracked migrated items.</summary>
        int TotalTracked { get; }

        /// <summary>
        /// Removes entries for blobs that no longer exist in the source container
        /// (housekeeping for long-running deployments).
        /// </summary>
        Task PruneDeletedAsync(
            IEnumerable<BlobInventoryItem> currentInventory,
            CancellationToken cancellationToken = default);
    }
}