using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;
using Azure.Storage.Sas;
using BlobToSharePointMigrator.Core.Configuration;
using BlobToSharePointMigrator.Core.Models;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace BlobToSharePointMigrator.Infrastructure.SharePoint
{
    /// <summary>
    /// Builds a SharePoint Migration API import package for a batch of files.
    ///
    /// The Migration API package format consists of:
    ///   1. SystemData.xml      – package manifest
    ///   2. ExportSettings.xml  – source metadata
    ///   3. LookupListMap.xml   – required stub
    ///   4. Manifest.xml        – the primary content manifest with all files + metadata
    ///   5. Requirements.xml    – feature requirements stub
    ///   6. RootObjectMap.xml   – maps source GUIDs to SP objects
    ///   7. UserGroupMap.xml    – user mapping (stub for app-only migration)
    ///   8. ViewFormsList.xml   – stub
    ///   9. The actual content files (uploaded alongside the manifest)
    ///
    /// All XML manifests are uploaded to a dedicated staging container.
    /// Content files are streamed from source Blob Storage directly to staging.
    /// </summary>
    public sealed class SpmtPackageBuilder
    {
        private readonly MigrationConfiguration _cfg;
        private readonly ILogger<SpmtPackageBuilder> _logger;
        private readonly BlobServiceClient _stagingService;

        public SpmtPackageBuilder(
            IOptions<MigrationConfiguration> options,
            ILogger<SpmtPackageBuilder> logger)
        {
            _cfg = options.Value;
            _logger = logger;
            _stagingService = BuildStagingClient(_cfg.Staging);
        }

        // ── Public API ────────────────────────────────────────────────────────

        /// <summary>
        /// Creates a staging container, streams all content from source to staging,
        /// generates all XML manifests, and populates staging SAS on the job.
        /// </summary>
        public async Task BuildPackageAsync(
            MigrationJob job,
            IEnumerable<BlobInventoryItem> sourceItems,
            BlobServiceClient sourceService,
            string sourceContainerName,
            CancellationToken ct = default)
        {
            job.Status = MigrationJobStatus.Packaging;
            _logger.LogInformation(
                "Building SPMT package for job {JobId} → library '{Library}'",
                job.JobId, job.TargetLibrary);

            // 1. Create dedicated staging container
            var containerName = $"{_cfg.Staging.ContainerPrefix}-{job.JobId:N}".ToLowerInvariant();
            job.StagingContainerName = containerName;

            var stagingContainer = _stagingService.GetBlobContainerClient(containerName);
            await stagingContainer.CreateIfNotExistsAsync(
                PublicAccessType.None, cancellationToken: ct);

            _logger.LogDebug("Staging container created: {Container}", containerName);

            // 2. Stream content files from source → staging and build manifest entries
            var sourceContainer = sourceService.GetBlobContainerClient(sourceContainerName);
            var manifestEntries = new List<ManifestEntry>();

            int count = 0;
            long totalBytes = 0;

            foreach (var item in sourceItems)
            {
                ct.ThrowIfCancellationRequested();

                // Derive the staging blob name (flat structure with GUID prefix to avoid collisions)
                var stagingBlobName = $"content/{item.ItemId:N}_{SanitiseForBlobName(item.FileName)}";

                // Copy blob from source to staging using server-side copy
                var sourceBlob = sourceContainer.GetBlobClient(item.SourceBlobName);
                var stagingBlob = stagingContainer.GetBlobClient(stagingBlobName);

                _logger.LogDebug(
                    "Copying '{Source}' → staging '{Dest}'",
                    item.SourceBlobName, stagingBlobName);

                // Use StartCopyFromUri for server-side copy (no bandwidth consumed locally)
                var sourceUri = sourceBlob.Uri;

                // If source is not public, generate a short-lived SAS for the copy operation
                if (!string.IsNullOrEmpty(_cfg.Source.ConnectionString))
                {
                    var sasUri = sourceBlob.GenerateSasUri(
                        BlobSasPermissions.Read,
                        DateTimeOffset.UtcNow.AddHours(2));
                    sourceUri = sasUri;
                }

                await stagingBlob.StartCopyFromUriAsync(sourceUri, cancellationToken: ct);

                // Wait for copy to complete
                await WaitForCopyAsync(stagingBlob, ct);

                manifestEntries.Add(new ManifestEntry
                {
                    ItemId = item.ItemId,
                    StagingBlobName = stagingBlobName,
                    TargetFolder = item.TargetFolder,
                    TargetFileName = item.TargetFileName,
                    SizeBytes = item.SizeBytes,
                    ContentType = item.ContentType,
                    CreatedOn = item.CreatedOn,
                    LastModified = item.LastModified,
                    SourceBlobName = item.SourceBlobName
                });

                count++;
                totalBytes += item.SizeBytes;

                if (count % 100 == 0)
                    _logger.LogInformation(
                        "Package progress: {Count} files copied, {Bytes:N0} bytes",
                        count, totalBytes);
            }

            _logger.LogInformation(
                "Content copy complete: {Count} files, {Bytes:N0} bytes total",
                count, totalBytes);

            // 3. Generate XML manifest files
            await UploadManifestXmlsAsync(stagingContainer, job, manifestEntries, ct);

            // 4. Generate SAS token for the staging container (used by SharePoint)
            job.StagingAccountUrl = _stagingService.Uri.ToString();
            job.StagingSasToken = GenerateStagingSas(containerName);

            _logger.LogInformation(
                "Package built successfully for job {JobId}. Files: {Count}",
                job.JobId, count);
        }

        // ── XML Manifest generation ───────────────────────────────────────────

        private async Task UploadManifestXmlsAsync(
            BlobContainerClient staging,
            MigrationJob job,
            List<ManifestEntry> entries,
            CancellationToken ct)
        {
            await UploadXmlAsync(staging, "SystemData.xml",
                BuildSystemDataXml(job), ct);

            await UploadXmlAsync(staging, "ExportSettings.xml",
                BuildExportSettingsXml(), ct);

            await UploadXmlAsync(staging, "LookupListMap.xml",
                BuildLookupListMapXml(), ct);

            await UploadXmlAsync(staging, "Requirements.xml",
                BuildRequirementsXml(), ct);

            await UploadXmlAsync(staging, "RootObjectMap.xml",
                BuildRootObjectMapXml(job), ct);

            await UploadXmlAsync(staging, "UserGroupMap.xml",
                BuildUserGroupMapXml(), ct);

            await UploadXmlAsync(staging, "ViewFormsList.xml",
                BuildViewFormsListXml(), ct);

            // Manifest.xml is the largest — generated last
            await UploadXmlAsync(staging, "Manifest.xml",
                BuildManifestXml(job, entries), ct);
        }

        private static string BuildSystemDataXml(MigrationJob job)
        {
            var doc = new XDocument(
                new XDeclaration("1.0", "utf-8", "yes"),
                new XElement("SystemData",
                    new XElement("SchemaVersion",
                        new XAttribute("Version", "15.0.0.0"),
                        new XAttribute("MinorVersion", "0"),
                        new XAttribute("BuildVersion", "16.0.3111.1200"),
                        new XAttribute("DatabaseVersion", "11552")),
                    new XElement("ManifestFiles",
                        new XElement("ManifestFile",
                            new XAttribute("Name", "Manifest.xml"))),
                    new XElement("SystemObjects"),
                    new XElement("MasterPageGallerySettings",
                        new XAttribute("IsMasterGalleryEmpty", "true"))));
            return doc.ToString();
        }

        private static string BuildExportSettingsXml()
        {
            var doc = new XDocument(
                new XDeclaration("1.0", "utf-8", "yes"),
                new XElement("ExportSettings",
                    new XAttribute("xmlns", "urn:deployment-exportsettings-schema"),
                    new XAttribute("SiteUrl", ""),
                    new XAttribute("FileLocation", ""),
                    new XAttribute("IncludeSecurity", "None"),
                    new XAttribute("SourceType", "None"),
                    new XAttribute("ExportMethod", "ExportAll")));
            return doc.ToString();
        }

        private static string BuildLookupListMapXml()
        {
            return new XDocument(
                new XDeclaration("1.0", "utf-8", "yes"),
                new XElement("LookupLists",
                    new XAttribute("xmlns", "urn:deployment-lookuplistmap-schema")))
                .ToString();
        }

        private static string BuildRequirementsXml()
        {
            return new XDocument(
                new XDeclaration("1.0", "utf-8", "yes"),
                new XElement("Requirements",
                    new XAttribute("xmlns", "urn:deployment-requirements-schema")))
                .ToString();
        }

        private static string BuildRootObjectMapXml(MigrationJob job)
        {
            // The root object corresponds to the target document library
            return new XDocument(
                new XDeclaration("1.0", "utf-8", "yes"),
                new XElement("RootObjects",
                    new XAttribute("xmlns", "urn:deployment-rootobjectmap-schema"),
                    new XElement("RootObject",
                        new XAttribute("Id", job.JobId.ToString("D")),
                        new XAttribute("Type", "List"),
                        new XAttribute("ParentId", "00000000-0000-0000-0000-000000000000"),
                        new XAttribute("WebUrl", ""),
                        new XAttribute("Url", job.TargetLibrary),
                        new XAttribute("IsDependency", "false"))))
                .ToString();
        }

        private static string BuildUserGroupMapXml()
        {
            return new XDocument(
                new XDeclaration("1.0", "utf-8", "yes"),
                new XElement("UserGroupMap",
                    new XAttribute("xmlns", "urn:deployment-usergroupmap-schema")))
                .ToString();
        }

        private static string BuildViewFormsListXml()
        {
            return new XDocument(
                new XDeclaration("1.0", "utf-8", "yes"),
                new XElement("ViewFormsList",
                    new XAttribute("xmlns", "urn:deployment-viewformslist-schema")))
                .ToString();
        }

        private static string BuildManifestXml(
            MigrationJob job,
            List<ManifestEntry> entries)
        {
            var ns = "urn:deployment-manifest-schema";
            var listId = job.JobId.ToString("D");

            // Build file elements
            var spObjects = new List<XElement>();

            // 1. Root list object
            spObjects.Add(new XElement(XName.Get("SPObject", ns),
                new XAttribute("Id", listId),
                new XAttribute("ObjectType", "SPDocumentLibrary"),
                new XAttribute("ParentId", "00000000-0000-0000-0000-000000000000"),
                new XAttribute("ParentWebId", "00000000-0000-0000-0000-000000000000"),
                new XAttribute("ParentWebUrl", "/"),
                new XAttribute("Url", job.TargetLibrary),
                new XElement(XName.Get("DocumentLibrary", ns),
                    new XAttribute("Id", listId),
                    new XAttribute("BaseTemplate", "101"),
                    new XAttribute("Title", job.TargetLibrary),
                    new XAttribute("RootFolderId", Guid.NewGuid().ToString("D")),
                    new XAttribute("RootFolderUrl", job.TargetLibrary),
                    new XAttribute("ParentWebUrl", "/"),
                    new XAttribute("ParentWebId", "00000000-0000-0000-0000-000000000000"))));

            // 2. Folder objects (unique folders only)
            var folders = entries
                .Where(e => !string.IsNullOrEmpty(e.TargetFolder))
                .Select(e => e.TargetFolder)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            var folderIds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var folder in folders)
            {
                var folderId = Guid.NewGuid().ToString("D");
                folderIds[folder] = folderId;

                spObjects.Add(new XElement(XName.Get("SPObject", ns),
                    new XAttribute("Id", folderId),
                    new XAttribute("ObjectType", "SPFolder"),
                    new XAttribute("ParentId", listId),
                    new XAttribute("ParentWebId", "00000000-0000-0000-0000-000000000000"),
                    new XAttribute("ParentWebUrl", "/"),
                    new XAttribute("Url", $"{job.TargetLibrary}/{folder}"),
                    new XElement(XName.Get("Folder", ns),
                        new XAttribute("Id", folderId),
                        new XAttribute("Url", folder),
                        new XAttribute("Name", folder.Split('/').Last()),
                        new XAttribute("ParentFolderId", listId))));
            }

            // 3. File objects
            foreach (var entry in entries)
            {
                var fileId = entry.ItemId.ToString("D");
                var parentFolderId = string.IsNullOrEmpty(entry.TargetFolder)
                    ? listId
                    : folderIds.TryGetValue(entry.TargetFolder, out var fid) ? fid : listId;

                var fileUrl = string.IsNullOrEmpty(entry.TargetFolder)
                    ? $"{job.TargetLibrary}/{entry.TargetFileName}"
                    : $"{job.TargetLibrary}/{entry.TargetFolder}/{entry.TargetFileName}";

                spObjects.Add(new XElement(XName.Get("SPObject", ns),
                    new XAttribute("Id", fileId),
                    new XAttribute("ObjectType", "SPFile"),
                    new XAttribute("ParentId", parentFolderId),
                    new XAttribute("ParentWebId", "00000000-0000-0000-0000-000000000000"),
                    new XAttribute("ParentWebUrl", "/"),
                    new XAttribute("Url", fileUrl),
                    new XElement(XName.Get("File", ns),
                        new XAttribute("Id", fileId),
                        new XAttribute("Url", fileUrl),
                        new XAttribute("Name", entry.TargetFileName),
                        new XAttribute("ListId", listId),
                        new XAttribute("WebId", "00000000-0000-0000-0000-000000000000"),
                        new XAttribute("ParentFolderId", parentFolderId),
                        new XAttribute("TimeCreated",
                            entry.CreatedOn.ToString("yyyy-MM-ddTHH:mm:ssZ")),
                        new XAttribute("TimeLastModified",
                            entry.LastModified.ToString("yyyy-MM-ddTHH:mm:ssZ")),
                        new XAttribute("Version", "1.0"),
                        new XAttribute("FileValue", entry.StagingBlobName),
                        new XAttribute("ContentTypeId",
                            GetContentTypeId(Path.GetExtension(entry.TargetFileName))),
                        new XElement(XName.Get("Properties", ns),
                            new XElement(XName.Get("Property", ns),
                                new XAttribute("Name", "ContentTypeId"),
                                new XAttribute("Value",
                                    GetContentTypeId(
                                        Path.GetExtension(entry.TargetFileName))))))));
            }

            var doc = new XDocument(
                new XDeclaration("1.0", "utf-8", "yes"),
                new XElement(XName.Get("SPObjects", ns),
                    new XAttribute("Count", spObjects.Count.ToString()),
                    spObjects));

            return doc.ToString();
        }

        private static string GetContentTypeId(string extension)
        {
            return extension.ToLowerInvariant() switch
            {
                ".pdf"  => "0x010100",  // Document
                ".csv"  => "0x010100",  // Document
                ".html" => "0x010100",  // Document
                ".htm"  => "0x010100",  // Document
                _       => "0x010100"   // Document (default)
            };
        }

        // ── Staging SAS ───────────────────────────────────────────────────────

        private string GenerateStagingSas(string containerName)
        {
            var expiresOn = DateTimeOffset.UtcNow
                .AddHours(_cfg.Staging.SasTokenValidityHours);

            var sasBuilder = new BlobSasBuilder
            {
                BlobContainerName = containerName,
                Resource = "c",   // container-level SAS
                ExpiresOn = expiresOn
            };
            sasBuilder.SetPermissions(
                BlobContainerSasPermissions.Read |
                BlobContainerSasPermissions.List);

            // Build SAS from connection string credentials
            var connStr = _cfg.Staging.ConnectionString
                ?? throw new InvalidOperationException(
                    "Staging ConnectionString required for SAS generation.");

            var creds = new BlobServiceClient(connStr).GetUserDelegationKeyAsync(
                DateTimeOffset.UtcNow, expiresOn)
                .GetAwaiter().GetResult();

            // For simplicity, use account key SAS (production should use user delegation key)
            var containerClient = _stagingService.GetBlobContainerClient(containerName);
            var sasUri = containerClient.GenerateSasUri(sasBuilder);
            return "?" + sasUri.Query.TrimStart('?');
        }

        // ── Helpers ───────────────────────────────────────────────────────────

        private static async Task UploadXmlAsync(
            BlobContainerClient container,
            string blobName,
            string content,
            CancellationToken ct)
        {
            var bytes = Encoding.UTF8.GetBytes(content);
            using var stream = new MemoryStream(bytes);
            await container.GetBlobClient(blobName)
                .UploadAsync(stream, overwrite: true, cancellationToken: ct);
        }

        private static async Task WaitForCopyAsync(
            BlobClient blob,
            CancellationToken ct,
            int maxWaitSeconds = 300)
        {
            var deadline = DateTime.UtcNow.AddSeconds(maxWaitSeconds);
            while (DateTime.UtcNow < deadline)
            {
                ct.ThrowIfCancellationRequested();
                var props = await blob.GetPropertiesAsync(cancellationToken: ct);
                var status = props.Value.CopyStatus;
                if (status == CopyStatus.Success) return;
                if (status == CopyStatus.Failed || status == CopyStatus.Aborted)
                    throw new InvalidOperationException(
                        $"Blob copy failed with status '{status}'.");
                await Task.Delay(2000, ct);
            }
            throw new TimeoutException("Blob copy timed out after waiting 5 minutes.");
        }

        private static string SanitiseForBlobName(string name)
        {
            // Replace characters not valid in blob names
            return string.Join("_",
                name.Split(Path.GetInvalidFileNameChars(),
                    StringSplitOptions.RemoveEmptyEntries));
        }

        private static BlobServiceClient BuildStagingClient(StagingStorageConfig cfg)
        {
            if (cfg.UseManagedIdentity)
            {
                var uri = new Uri($"https://{cfg.AccountName}.blob.core.windows.net");
                return new BlobServiceClient(uri, new Azure.Identity.DefaultAzureCredential());
            }
            if (!string.IsNullOrWhiteSpace(cfg.ConnectionString))
                return new BlobServiceClient(cfg.ConnectionString);

            throw new InvalidOperationException(
                "Staging storage requires either a ConnectionString or " +
                "UseManagedIdentity=true with AccountName.");
        }

        // ── Inner record ──────────────────────────────────────────────────────

        private record ManifestEntry(
            Guid ItemId,
            string StagingBlobName,
            string TargetFolder,
            string TargetFileName,
            long SizeBytes,
            string ContentType,
            DateTimeOffset CreatedOn,
            DateTimeOffset LastModified,
            string SourceBlobName);
    }
}