using Azure.Identity;
using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;
using BlobToSharePointMigrator.Core.Configuration;
using BlobToSharePointMigrator.Core.Interfaces;
using BlobToSharePointMigrator.Core.Models;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using System.Runtime.CompilerServices;

namespace BlobToSharePointMigrator.Infrastructure.Blob
{
    /// <summary>
    /// Scans an Azure Blob Storage container and yields a stream of
    /// <see cref="BlobInventoryItem"/> objects for all supported document types.
    /// </summary>
    public sealed class BlobInventoryService : IBlobInventoryService
    {
        private readonly BlobContainerClient _container;
        private readonly AzureBlobSourceConfig _config;
        private readonly ILogger<BlobInventoryService> _logger;
        private readonly HashSet<string> _allowedExtensions;

        public BlobInventoryService(
            IOptions<MigrationConfiguration> options,
            ILogger<BlobInventoryService> logger)
        {
            _config = options.Value.Source;
            _logger = logger;
            _allowedExtensions = new HashSet<string>(
                _config.AllowedExtensions,
                StringComparer.OrdinalIgnoreCase);

            _container = BuildContainerClient(_config);
        }

        // ── Public API ────────────────────────────────────────────────────────

        public async IAsyncEnumerable<BlobInventoryItem> InventoryAsync(
            [EnumeratorCancellation] CancellationToken cancellationToken = default)
        {
            _logger.LogInformation(
                "Starting blob inventory. Container: {Container}, Prefix: '{Prefix}'",
                _config.ContainerName,
                _config.PathPrefix ?? "(none)");

            int total = 0;
            int skipped = 0;

            await foreach (var blobItem in _container
                .GetBlobsAsync(
                    traits: BlobTraits.Metadata | BlobTraits.Tags,
                    prefix: _config.PathPrefix,
                    cancellationToken: cancellationToken))
            {
                cancellationToken.ThrowIfCancellationRequested();

                var ext = Path.GetExtension(blobItem.Name).ToLowerInvariant();
                if (!_allowedExtensions.Contains(ext))
                {
                    skipped++;
                    continue;
                }

                total++;
                if (total % 500 == 0)
                    _logger.LogInformation("Inventoried {Count} blobs so far...", total);

                yield return MapToInventoryItem(blobItem);
            }

            _logger.LogInformation(
                "Inventory complete. Discovered: {Total}, Skipped (unsupported type): {Skipped}",
                total, skipped);
        }

        public async Task<(int Count, long TotalBytes)> GetSummaryAsync(
            CancellationToken cancellationToken = default)
        {
            int count = 0;
            long totalBytes = 0;

            await foreach (var blob in _container
                .GetBlobsAsync(prefix: _config.PathPrefix, cancellationToken: cancellationToken))
            {
                var ext = Path.GetExtension(blob.Name).ToLowerInvariant();
                if (!_allowedExtensions.Contains(ext)) continue;

                count++;
                totalBytes += blob.Properties.ContentLength ?? 0;
            }

            return (count, totalBytes);
        }

        // ── Private helpers ───────────────────────────────────────────────────

        private static BlobContainerClient BuildContainerClient(AzureBlobSourceConfig cfg)
        {
            if (cfg.UseManagedIdentity)
            {
                var accountUri = new Uri($"https://{cfg.AccountName}.blob.core.windows.net");
                var serviceClient = new BlobServiceClient(accountUri, new DefaultAzureCredential());
                return serviceClient.GetBlobContainerClient(cfg.ContainerName);
            }

            if (!string.IsNullOrWhiteSpace(cfg.ConnectionString))
                return new BlobContainerClient(cfg.ConnectionString, cfg.ContainerName);

            throw new InvalidOperationException(
                "Azure Blob Source requires either a ConnectionString or " +
                "UseManagedIdentity=true with AccountName.");
        }

        private static BlobInventoryItem MapToInventoryItem(BlobItem blob)
        {
            var props = blob.Properties;
            var name = blob.Name;
            var fileName = Path.GetFileName(name);
            var containerPath = name.Contains('/')
                ? name[..name.LastIndexOf('/')]
                : string.Empty;

            // Prefer a "created" metadata tag, fall back to LastModified
            DateTimeOffset created = props.LastModified ?? DateTimeOffset.UtcNow;
            if (blob.Metadata.TryGetValue("created", out var createdStr) &&
                DateTimeOffset.TryParse(createdStr, out var parsedCreated))
                created = parsedCreated;

            return new BlobInventoryItem
            {
                BlobName = name,
                ContainerPath = containerPath,
                FileName = fileName,
                Extension = Path.GetExtension(fileName).ToLowerInvariant(),
                SizeBytes = props.ContentLength ?? 0,
                CreatedOn = created,
                LastModified = props.LastModified ?? DateTimeOffset.UtcNow,
                ETag = props.ETag?.ToString() ?? string.Empty,
                ContentMd5 = props.ContentHash != null
                    ? Convert.ToBase64String(props.ContentHash)
                    : null,
                ContentType = props.ContentType ?? "application/octet-stream",
                Metadata = blob.Metadata?.ToDictionary(k => k.Key, v => v.Value)
                           ?? new Dictionary<string, string>()
            };
        }

        /// <summary>
        /// Returns a BlobClient for downloading a specific blob (used by the packager).
        /// </summary>
        public BlobClient GetBlobClient(string blobName) =>
            _container.GetBlobClient(blobName);
    }
}