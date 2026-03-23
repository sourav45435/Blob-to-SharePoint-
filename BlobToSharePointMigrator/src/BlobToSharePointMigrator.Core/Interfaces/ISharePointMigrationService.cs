using BlobToSharePointMigrator.Core.Models;

namespace BlobToSharePointMigrator.Core.Interfaces
{
    /// <summary>
    /// Orchestrates communication with the SharePoint Migration API:
    /// packaging, submission, polling and completion.
    /// </summary>
    public interface ISharePointMigrationService
    {
        /// <summary>
        /// Ensures the target document libraries and folder structure
        /// exist in SharePoint before migration starts.
        /// </summary>
        Task ProvisionTargetStructureAsync(
            IEnumerable<MigrationJob> jobs,
            CancellationToken cancellationToken = default);

        /// <summary>
        /// Builds a Migration API import package for a batch of items,
        /// uploads the package to the staging blob container, and returns
        /// a populated <see cref="MigrationJob"/> ready for submission.
        /// </summary>
        Task<MigrationJob> PackageJobAsync(
            MigrationJob job,
            IEnumerable<BlobInventoryItem> items,
            CancellationToken cancellationToken = default);

        /// <summary>
        /// Submits an already-packaged job to the SharePoint Migration API.
        /// Populates <see cref="MigrationJob.SpJobId"/> on success.
        /// </summary>
        Task SubmitJobAsync(
            MigrationJob job,
            CancellationToken cancellationToken = default);

        /// <summary>
        /// Polls the SharePoint Migration API until the job reaches a
        /// terminal state (Completed / Failed) or the token is cancelled.
        /// Updates <see cref="MigrationJob.Status"/> throughout.
        /// </summary>
        Task WaitForJobCompletionAsync(
            MigrationJob job,
            IProgress<MigrationJobProgress>? progress = null,
            CancellationToken cancellationToken = default);

        /// <summary>
        /// Cleans up the staging container after a job finishes.
        /// </summary>
        Task CleanupStagingAsync(
            MigrationJob job,
            CancellationToken cancellationToken = default);
    }

    /// <summary>Progress snapshot reported during job polling.</summary>
    public record MigrationJobProgress(
        Guid JobId,
        MigrationJobStatus Status,
        int SuccessCount,
        int FailureCount,
        int TotalCount,
        string StatusMessage);
}