namespace BlobToSharePointMigrator.Core.Models
{
    public enum MigrationRunStatus
    {
        NotStarted,
        Inventorying,
        Transforming,
        Packaging,
        Migrating,
        GeneratingReport,
        Completed,
        Failed
    }

    /// <summary>
    /// Top-level envelope for a complete migration execution.
    /// Persisted to disk to support delta (incremental) reruns.
    /// </summary>
    public class MigrationRun
    {
        public Guid RunId { get; set; } = Guid.NewGuid();

        /// <summary>Human-friendly label, e.g. "2024-06-FullLoad" or "2024-07-DeltaLoad"</summary>
        public string RunLabel { get; set; } = string.Empty;

        public MigrationRunStatus Status { get; set; } = MigrationRunStatus.NotStarted;

        public DateTimeOffset StartedAt { get; set; } = DateTimeOffset.UtcNow;
        public DateTimeOffset? CompletedAt { get; set; }

        /// <summary>Source Azure Blob Storage container name</summary>
        public string SourceContainer { get; set; } = string.Empty;

        /// <summary>Target SharePoint site URL</summary>
        public string TargetSiteUrl { get; set; } = string.Empty;

        // ── Counters ─────────────────────────────────────────────────────────
        public int TotalBlobsDiscovered { get; set; }
        public int TotalBlobsSkipped { get; set; }   // already migrated
        public int TotalBlobsQueued { get; set; }    // pending migration
        public int TotalSucceeded { get; set; }
        public int TotalFailed { get; set; }
        public long TotalBytesTransferred { get; set; }

        /// <summary>All migration jobs submitted in this run</summary>
        public List<MigrationJob> Jobs { get; set; } = new();

        /// <summary>Top-level error message if the run itself failed fatally</summary>
        public string? FatalError { get; set; }

        /// <summary>Path to the HTML report generated after the run</summary>
        public string? ReportPath { get; set; }

        /// <summary>Whether this was a dry-run (no actual uploads)</summary>
        public bool IsDryRun { get; set; }
    }
}