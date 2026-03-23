using Azure.Identity;
using Azure.Security.KeyVault.Certificates;
using BlobToSharePointMigrator.Core.Configuration;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.Identity.Client;
using System.Security.Cryptography.X509Certificates;

namespace BlobToSharePointMigrator.Infrastructure.SharePoint
{
    /// <summary>
    /// Provides OAuth 2.0 access tokens for SharePoint Online REST API calls
    /// using MSAL with either Client Secret or Certificate authentication.
    /// Tokens are cached and refreshed automatically.
    /// </summary>
    public sealed class SharePointAuthService
    {
        private readonly SharePointAuthConfig _authConfig;
        private readonly SharePointTargetConfig _spConfig;
        private readonly ILogger<SharePointAuthService> _logger;
        private IConfidentialClientApplication? _msalApp;
        private string[]? _scopes;

        public SharePointAuthService(
            IOptions<MigrationConfiguration> options,
            ILogger<SharePointAuthService> logger)
        {
            _authConfig = options.Value.Auth;
            _spConfig = options.Value.SharePoint;
            _logger = logger;
        }

        /// <summary>Acquires (or returns cached) access token for SharePoint.</summary>
        public async Task<string> GetAccessTokenAsync(CancellationToken ct = default)
        {
            if (_msalApp == null)
                await InitialiseAsync(ct);

            var result = await _msalApp!
                .AcquireTokenForClient(_scopes!)
                .ExecuteAsync(ct);

            return result.AccessToken;
        }

        private async Task InitialiseAsync(CancellationToken ct)
        {
            // Build the SharePoint resource scope
            // Format: https://{tenant}.sharepoint.com/.default
            var tenantId = _spConfig.TenantId;
            var siteUri = new Uri(_spConfig.SiteUrl);
            var spResource = $"https://{siteUri.Host}/.default";
            _scopes = new[] { spResource };

            _logger.LogInformation(
                "Initialising SharePoint auth. Method: {Method}, ClientId: {ClientId}",
                _authConfig.AuthMethod, _authConfig.ClientId);

            _msalApp = _authConfig.AuthMethod.ToLowerInvariant() switch
            {
                "clientsecret"         => BuildWithClientSecret(tenantId),
                "certificate"          => BuildWithCertificate(tenantId, await LoadLocalCertAsync()),
                "keyvaultcertificate"  => BuildWithCertificate(tenantId, await LoadKeyVaultCertAsync(ct)),
                _ => throw new InvalidOperationException(
                    $"Unknown AuthMethod: '{_authConfig.AuthMethod}'. " +
                    "Valid values: ClientSecret, Certificate, KeyVaultCertificate")
            };
        }

        private IConfidentialClientApplication BuildWithClientSecret(string tenantId)
        {
            if (string.IsNullOrWhiteSpace(_authConfig.ClientSecret))
                throw new InvalidOperationException(
                    "ClientSecret must be set when AuthMethod is 'ClientSecret'.");

            return ConfidentialClientApplicationBuilder
                .Create(_authConfig.ClientId)
                .WithClientSecret(_authConfig.ClientSecret)
                .WithAuthority(AzureCloudInstance.AzurePublic, tenantId)
                .Build();
        }

        private IConfidentialClientApplication BuildWithCertificate(
            string tenantId, X509Certificate2 cert)
        {
            return ConfidentialClientApplicationBuilder
                .Create(_authConfig.ClientId)
                .WithCertificate(cert)
                .WithAuthority(AzureCloudInstance.AzurePublic, tenantId)
                .Build();
        }

        private Task<X509Certificate2> LoadLocalCertAsync()
        {
            var path = _authConfig.CertificatePath
                ?? throw new InvalidOperationException(
                    "CertificatePath must be set when AuthMethod is 'Certificate'.");

            var cert = new X509Certificate2(path, _authConfig.CertificatePassword);
            _logger.LogInformation("Loaded certificate from {Path}", path);
            return Task.FromResult(cert);
        }

        private async Task<X509Certificate2> LoadKeyVaultCertAsync(CancellationToken ct)
        {
            var vaultUri = _authConfig.KeyVaultUri
                ?? throw new InvalidOperationException(
                    "KeyVaultUri must be set when AuthMethod is 'KeyVaultCertificate'.");
            var certName = _authConfig.KeyVaultCertificateName
                ?? throw new InvalidOperationException(
                    "KeyVaultCertificateName must be set when AuthMethod is 'KeyVaultCertificate'.");

            _logger.LogInformation(
                "Loading certificate '{CertName}' from Key Vault {Vault}", certName, vaultUri);

            var client = new CertificateClient(
                new Uri(vaultUri), new DefaultAzureCredential());

            var response = await client.DownloadCertificateAsync(certName, cancellationToken: ct);
            return response.Value;
        }
    }
}