namespace BlobToSharePointMigrator.Core.Models
{
    /// <summary>
    /// Final report model produced at the end of each migration run.
    /// Serialised to JSON + rendered to HTML.
    /// </summary>
    public class MigrationReport
    {
        public Guid RunId { get; set; }
        public string RunLabel { get; set; } = string.Empty;
        public DateTimeOffset GeneratedAt { get; set; } = DateTimeOffset.UtcNow;
        public TimeSpan Duration { get; set; }

        // ── Source ────────────────────────────────────────────────────────────
        public string SourceStorageAccount { get; set; } = string.Empty;
        public string SourceContainer { get; set; } = string.Empty;

        // ── Target ────────────────────────────────────────────────────────────
        public string TargetSiteUrl { get; set; } = string.Empty;
        public bool IsDryRun { get; set; }

        // ── Totals ────────────────────────────────────────────────────────────
        public int TotalDiscovered { get; set; }
        public int TotalSkipped { get; set; }
        public int TotalSucceeded { get; set; }
        public int TotalFailed { get; set; }
        public long TotalBytesTransferred { get; set; }
        public string TotalSizeFormatted => FormatBytes(TotalBytesTransferred);

        // ── Per-library breakdown ─────────────────────────────────────────────
        public List<LibraryMigrationSummary> LibrarySummaries { get; set; } = new();

        // ── Failures ─────────────────────────────────────────────────────────
        public List<MigrationFailureEntry> Failures { get; set; } = new();

        // ── Successful items (for full audit trail) ───────────────────────────
        public List<MigrationSuccessEntry> Successes { get; set; } = new();

        private static string FormatBytes(long bytes)
        {
            string[] suffixes = { "B", "KB", "MB", "GB", "TB" };
            int i = 0;
            double d = bytes;
            while (d >= 1024 && i < suffixes.Length - 1) { d /= 1024; i++; }
            return $"{d:0.##} {suffixes[i]}";
        }
    }

    public class LibraryMigrationSummary
    {
        public string LibraryName { get; set; } = string.Empty;
        public string LibraryUrl { get; set; } = string.Empty;
        public int Succeeded { get; set; }
        public int Failed { get; set; }
        public long BytesTransferred { get; set; }
        public string SizeFormatted => FormatBytes(BytesTransferred);

        private static string FormatBytes(long bytes)
        {
            string[] suffixes = { "B", "KB", "MB", "GB", "TB" };
            int i = 0;
            double d = bytes;
            while (d >= 1024 && i < suffixes.Length - 1) { d /= 1024; i++; }
            return $"{d:0.##} {suffixes[i]}";
        }
    }

    public class MigrationFailureEntry
    {
        public string SourceBlobName { get; set; } = string.Empty;
        public string TargetPath { get; set; } = string.Empty;
        public string ErrorMessage { get; set; } = string.Empty;
        public DateTimeOffset OccurredAt { get; set; } = DateTimeOffset.UtcNow;
    }

    public class MigrationSuccessEntry
    {
        public string SourceBlobName { get; set; } = string.Empty;
        public string SharePointUrl { get; set; } = string.Empty;
        public long SizeBytes { get; set; }
        public DateTimeOffset MigratedAt { get; set; } = DateTimeOffset.UtcNow;
    }
}