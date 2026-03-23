using System.ComponentModel.DataAnnotations;

namespace BlobToSharePointMigrator.Core.Configuration
{
    /// <summary>
    /// Root configuration object — bound from appsettings.json section "Migration".
    /// All secrets (connection strings, client secrets, certificates) should be
    /// supplied via Azure Key Vault references or environment variables in production.
    /// </summary>
    public class MigrationConfiguration
    {
        public const string SectionName = "Migration";

        // ── Azure Blob Storage Source ─────────────────────────────────────────

        [Required]
        public AzureBlobSourceConfig Source { get; set; } = new();

        // ── SharePoint Target ─────────────────────────────────────────────────

        [Required]
        public SharePointTargetConfig SharePoint { get; set; } = new();

        // ── SharePoint Auth (Azure AD App Registration) ───────────────────────

        [Required]
        public SharePointAuthConfig Auth { get; set; } = new();

        // ── Staging Storage (used by Migration API) ───────────────────────────

        [Required]
        public StagingStorageConfig Staging { get; set; } = new();

        // ── Path Mapping ──────────────────────────────────────────────────────

        [Required]
        public PathMappingConfig PathMapping { get; set; } = new();

        // ── Execution Behaviour ───────────────────────────────────────────────

        public ExecutionConfig Execution { get; set; } = new();
    }

    // ─────────────────────────────────────────────────────────────────────────

    public class AzureBlobSourceConfig
    {
        /// <summary>
        /// Azure Storage account connection string.
        /// For Managed Identity use "UseManagedIdentity": true and supply AccountName instead.
        /// </summary>
        public string? ConnectionString { get; set; }

        /// <summary>Storage account name (used with Managed Identity)</summary>
        public string? AccountName { get; set; }

        /// <summary>Whether to authenticate to blob storage via Managed Identity</summary>
        public bool UseManagedIdentity { get; set; } = false;

        [Required]
        public string ContainerName { get; set; } = string.Empty;

        /// <summary>
        /// Optional blob path prefix to scope the inventory scan.
        /// Leave empty to scan the entire container.
        /// </summary>
        public string? PathPrefix { get; set; }

        /// <summary>Supported file extensions (lower-case with dot)</summary>
        public string[] AllowedExtensions { get; set; } = { ".pdf", ".csv", ".html", ".htm" };
    }

    public class SharePointTargetConfig
    {
        [Required]
        public string SiteUrl { get; set; } = string.Empty;

        /// <summary>
        /// Tenant ID — used when resolving SharePoint REST endpoint.
        /// Example: "contoso.sharepoint.com"
        /// </summary>
        [Required]
        public string TenantId { get; set; } = string.Empty;
    }

    public class SharePointAuthConfig
    {
        /// <summary>Azure AD Application (client) ID</summary>
        [Required]
        public string ClientId { get; set; } = string.Empty;

        /// <summary>Client secret (use Key Vault reference in production)</summary>
        public string? ClientSecret { get; set; }

        /// <summary>Path to PFX certificate file (alternative to client secret)</summary>
        public string? CertificatePath { get; set; }

        /// <summary>PFX certificate password</summary>
        public string? CertificatePassword { get; set; }

        /// <summary>Azure Key Vault certificate name (alternative to local cert file)</summary>
        public string? KeyVaultCertificateName { get; set; }

        /// <summary>Key Vault URI, e.g. https://myvault.vault.azure.net/</summary>
        public string? KeyVaultUri { get; set; }

        /// <summary>
        /// Authentication method: "ClientSecret" | "Certificate" | "KeyVaultCertificate"
        /// </summary>
        public string AuthMethod { get; set; } = "ClientSecret";
    }

    public class StagingStorageConfig
    {
        /// <summary>
        /// Connection string for the staging storage account.
        /// This is the account SharePoint will pull migration packages FROM.
        /// Must be in the same Azure region as your SharePoint tenant for best performance.
        /// </summary>
        public string? ConnectionString { get; set; }

        public string? AccountName { get; set; }
        public bool UseManagedIdentity { get; set; } = false;

        /// <summary>
        /// Container name prefix for staging containers.
        /// Each migration job gets its own container named "{Prefix}-{JobId}".
        /// </summary>
        public string ContainerPrefix { get; set; } = "spmt-staging";

        /// <summary>SAS token validity in hours</summary>
        public int SasTokenValidityHours { get; set; } = 72;
    }

    public class PathMappingConfig
    {
        /// <summary>Path to the mapping rules CSV or JSON file</summary>
        [Required]
        public string MappingFilePath { get; set; } = "path-mapping.csv";

        /// <summary>File format: "csv" or "json"</summary>
        public string Format { get; set; } = "csv";
    }

    public class ExecutionConfig
    {
        /// <summary>Max number of blobs per migration API batch job</summary>
        public int BatchSize { get; set; } = 500;

        /// <summary>Max parallel item download/upload streams</summary>
        public int MaxParallelism { get; set; } = 4;

        /// <summary>
        /// When true, inventory and transform run but nothing is uploaded or submitted.
        /// </summary>
        public bool DryRun { get; set; } = false;

        /// <summary>How often (seconds) to poll the Migration API for job status</summary>
        public int PollingIntervalSeconds { get; set; } = 30;

        /// <summary>Maximum total wait time (minutes) for a single Migration API job</summary>
        public int JobTimeoutMinutes { get; set; } = 480;

        /// <summary>Number of Polly retry attempts for transient errors</summary>
        public int RetryCount { get; set; } = 3;

        /// <summary>
        /// Directory where delta state file and reports are written.
        /// Defaults to a "migration-output" folder next to the executable.
        /// </summary>
        public string OutputDirectory { get; set; } = "migration-output";

        /// <summary>
        /// Path to delta-load state JSON file.
        /// If relative, resolved against OutputDirectory.
        /// </summary>
        public string DeltaStateFile { get; set; } = "delta-state.json";

        /// <summary>
        /// Run label shown in reports. Auto-generated from timestamp if empty.
        /// </summary>
        public string? RunLabel { get; set; }

        /// <summary>
        /// When set, only blobs modified AFTER this timestamp are included.
        /// Overrides the delta state file for a one-off time-windowed load.
        /// </summary>
        public DateTimeOffset? IncrementalSince { get; set; }
    }
}