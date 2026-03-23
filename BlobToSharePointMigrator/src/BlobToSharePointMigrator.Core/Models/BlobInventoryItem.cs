using System;

namespace BlobToSharePointMigrator.Core.Models
{
    /// <summary>
    /// Represents a single file discovered during the Azure Blob Storage inventory scan.
    /// </summary>
    public class BlobInventoryItem
    {
        /// <summary>Full blob name including virtual path, e.g. "finance/2023/Q1/report.pdf"</summary>
        public string BlobName { get; set; } = string.Empty;

        /// <summary>Virtual directory prefix, e.g. "finance/2023/Q1"</summary>
        public string ContainerPath { get; set; } = string.Empty;

        /// <summary>File name without path, e.g. "report.pdf"</summary>
        public string FileName { get; set; } = string.Empty;

        /// <summary>File extension in lower case including dot, e.g. ".pdf"</summary>
        public string Extension { get; set; } = string.Empty;

        /// <summary>File size in bytes</summary>
        public long SizeBytes { get; set; }

        /// <summary>Blob creation time (from metadata tag if present, else LastModified)</summary>
        public DateTimeOffset CreatedOn { get; set; }

        /// <summary>Blob last-modified timestamp from Azure</summary>
        public DateTimeOffset LastModified { get; set; }

        /// <summary>ETag for change detection in delta loads</summary>
        public string ETag { get; set; } = string.Empty;

        /// <summary>Content-MD5 hash stored by Azure (may be null)</summary>
        public string? ContentMd5 { get; set; }

        /// <summary>MIME / content type as stored in Blob metadata</summary>
        public string ContentType { get; set; } = "application/octet-stream";

        /// <summary>Any custom metadata tags attached to the blob (key → value)</summary>
        public Dictionary<string, string> Metadata { get; set; } = new();

        /// <summary>Whether this item has been processed in a previous run (delta tracking)</summary>
        public bool AlreadyMigrated { get; set; }

        /// <summary>Computed SharePoint destination path after mapping transformation</summary>
        public string? MappedSharePointPath { get; set; }
    }
}