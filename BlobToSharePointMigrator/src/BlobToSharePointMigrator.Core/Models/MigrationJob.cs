namespace BlobToSharePointMigrator.Core.Models
{
    public enum MigrationJobStatus
    {
        Pending,
        Packaging,
        Submitting,
        InProgress,
        Completed,
        Failed,
        PartiallyFailed
    }

    /// <summary>
    /// Represents one migration batch submitted to the SharePoint Migration API.
    /// A single run may produce multiple jobs (one per target library).
    /// </summary>
    public class MigrationJob
    {
        /// <summary>Unique identifier for this job (generated locally)</summary>
        public Guid JobId { get; set; } = Guid.NewGuid();

        /// <summary>The SharePoint Migration API job ID returned after submission</summary>
        public Guid? SpJobId { get; set; }

        /// <summary>Target SharePoint site URL</summary>
        public string SiteUrl { get; set; } = string.Empty;

        /// <summary>Target document library (server-relative path)</summary>
        public string TargetLibrary { get; set; } = string.Empty;

        /// <summary>Name of the Azure Blob Storage staging container used for this job</summary>
        public string StagingContainerName { get; set; } = string.Empty;

        /// <summary>Azure Storage account URL for staging (used by SharePoint to pull content)</summary>
        public string StagingAccountUrl { get; set; } = string.Empty;

        /// <summary>SAS token for the staging container (read-only, time-limited)</summary>
        public string StagingSasToken { get; set; } = string.Empty;

        /// <summary>Items included in this job batch</summary>
        public List<MigrationJobItem> Items { get; set; } = new();

        /// <summary>Current status of the job</summary>
        public MigrationJobStatus Status { get; set; } = MigrationJobStatus.Pending;

        /// <summary>When this job was created locally</summary>
        public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;

        /// <summary>When the job was submitted to SharePoint Migration API</summary>
        public DateTimeOffset? SubmittedAt { get; set; }

        /// <summary>When the job completed (success or failure)</summary>
        public DateTimeOffset? CompletedAt { get; set; }

        /// <summary>Last error message if the job failed</summary>
        public string? ErrorMessage { get; set; }

        /// <summary>Number of successful item transfers in this job</summary>
        public int SuccessCount { get; set; }

        /// <summary>Number of failed item transfers in this job</summary>
        public int FailureCount { get; set; }

        /// <summary>Migration API polling interval attempts made</summary>
        public int PollAttempts { get; set; }

        /// <summary>Enclosing run identifier (groups all jobs in one execution)</summary>
        public Guid RunId { get; set; }
    }

    /// <summary>
    /// Represents a single file within a migration job batch.
    /// </summary>
    public class MigrationJobItem
    {
        public Guid ItemId { get; set; } = Guid.NewGuid();

        /// <summary>Reference to the source inventory item</summary>
        public string SourceBlobName { get; set; } = string.Empty;

        /// <summary>Full resolved SharePoint destination path (library + folder + filename)</summary>
        public string SharePointDestinationPath { get; set; } = string.Empty;

        /// <summary>Document library this file lands in</summary>
        public string TargetLibrary { get; set; } = string.Empty;

        /// <summary>Folder path within the library</summary>
        public string TargetFolder { get; set; } = string.Empty;

        /// <summary>Final file name in SharePoint (may differ from source if renamed)</summary>
        public string TargetFileName { get; set; } = string.Empty;

        /// <summary>Whether migration of this item succeeded</summary>
        public bool Succeeded { get; set; }

        /// <summary>Final SharePoint URL after successful migration</summary>
        public string? SharePointUrl { get; set; }

        /// <summary>Error details if this item failed</summary>
        public string? ErrorDetail { get; set; }

        /// <summary>File size in bytes (for reporting)</summary>
        public long SizeBytes { get; set; }

        /// <summary>MIME type</summary>
        public string ContentType { get; set; } = "application/octet-stream";

        /// <summary>Original blob creation date (preserved in SP metadata)</summary>
        public DateTimeOffset CreatedOn { get; set; }

        /// <summary>Original blob last-modified date (preserved in SP metadata)</summary>
        public DateTimeOffset LastModified { get; set; }
    }
}