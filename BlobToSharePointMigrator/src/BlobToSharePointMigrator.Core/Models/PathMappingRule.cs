namespace BlobToSharePointMigrator.Core.Models
{
    /// <summary>
    /// A single row from the path-mapping CSV / JSON table.
    /// Controls how a source blob virtual folder is translated to
    /// a SharePoint library / folder path.
    /// </summary>
    public class PathMappingRule
    {
        /// <summary>
        /// Source blob prefix to match (prefix match, case-insensitive).
        /// Examples: "legacy/hr/", "archive/finance/reports/"
        /// Use "*" to define a catch-all fallback rule.
        /// </summary>
        public string SourcePrefix { get; set; } = string.Empty;

        /// <summary>
        /// Target SharePoint document library name.
        /// Example: "Human Resources", "Finance Documents"
        /// </summary>
        public string TargetLibrary { get; set; } = string.Empty;

        /// <summary>
        /// Target folder path within the library (relative, no leading slash).
        /// Supports {YEAR}, {MONTH}, {EXT} tokens substituted at runtime.
        /// Example: "Archive/2023/Q1" or "Reports/{YEAR}"
        /// Leave empty to place files directly in the library root.
        /// </summary>
        public string TargetFolder { get; set; } = string.Empty;

        /// <summary>
        /// When true, the remainder of the source path after SourcePrefix is
        /// appended to TargetFolder, preserving sub-structure.
        /// When false, all matched files land flat in TargetFolder.
        /// </summary>
        public bool PreserveSubPath { get; set; } = true;

        /// <summary>
        /// Optional rename pattern for the file itself.
        /// Supports {FILENAME}, {EXT}, {YEAR}, {MONTH}, {DAY} tokens.
        /// Leave empty to keep original file name.
        /// </summary>
        public string? FileRenamePattern { get; set; }

        /// <summary>
        /// Rule execution priority (lower number = evaluated first).
        /// Allows more-specific rules to win over catch-all.
        /// </summary>
        public int Priority { get; set; } = 100;

        /// <summary>Human-readable description for documentation purposes.</summary>
        public string? Description { get; set; }
    }
}