using BlobToSharePointMigrator.Core.Configuration;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.SharePoint.Client;
using System.Net.Http.Headers;

namespace BlobToSharePointMigrator.Infrastructure.SharePoint
{
    /// <summary>
    /// Uses the SharePoint CSOM (ClientContext) to ensure document libraries
    /// and folder structures exist before migration packages are submitted.
    /// Creates any missing libraries or folders automatically.
    /// </summary>
    public sealed class SharePointProvisioningService
    {
        private readonly SharePointTargetConfig _spConfig;
        private readonly SharePointAuthService _authService;
        private readonly ILogger<SharePointProvisioningService> _logger;

        // Cache which libraries/folders we've already confirmed exist this run
        private readonly HashSet<string> _provisionedPaths = new(StringComparer.OrdinalIgnoreCase);

        public SharePointProvisioningService(
            IOptions<MigrationConfiguration> options,
            SharePointAuthService authService,
            ILogger<SharePointProvisioningService> logger)
        {
            _spConfig = options.Value.SharePoint;
            _authService = authService;
            _logger = logger;
        }

        // ── Public API ────────────────────────────────────────────────────────

        /// <summary>
        /// Ensures a document library exists. Creates it if it does not.
        /// </summary>
        public async Task EnsureLibraryAsync(
            string libraryTitle,
            CancellationToken ct = default)
        {
            var cacheKey = $"lib:{libraryTitle}";
            if (_provisionedPaths.Contains(cacheKey)) return;

            using var ctx = await BuildClientContextAsync(ct);

            var web = ctx.Web;
            ctx.Load(web, w => w.Lists);
            await ctx.ExecuteQueryRetryAsync(retryCount: 3);

            var existing = web.Lists
                .FirstOrDefault(l =>
                    string.Equals(l.Title, libraryTitle, StringComparison.OrdinalIgnoreCase));

            if (existing == null)
            {
                _logger.LogInformation(
                    "Creating document library: '{Library}'", libraryTitle);

                var listCreationInfo = new ListCreationInformation
                {
                    Title = libraryTitle,
                    TemplateType = (int)ListTemplateType.DocumentLibrary,
                    QuickLaunchOption = QuickLaunchOptions.On
                };

                var list = web.Lists.Add(listCreationInfo);
                list.EnableVersioning = true;
                list.Update();
                await ctx.ExecuteQueryRetryAsync(retryCount: 3);

                _logger.LogInformation("Library '{Library}' created.", libraryTitle);
            }
            else
            {
                _logger.LogDebug("Library '{Library}' already exists.", libraryTitle);
            }

            _provisionedPaths.Add(cacheKey);
        }

        /// <summary>
        /// Ensures a folder path exists within a document library.
        /// Creates intermediate folders as needed (recursive).
        /// </summary>
        public async Task EnsureFolderAsync(
            string libraryTitle,
            string folderPath,
            CancellationToken ct = default)
        {
            if (string.IsNullOrWhiteSpace(folderPath)) return;

            var cacheKey = $"folder:{libraryTitle}/{folderPath}";
            if (_provisionedPaths.Contains(cacheKey)) return;

            // Ensure library exists first
            await EnsureLibraryAsync(libraryTitle, ct);

            using var ctx = await BuildClientContextAsync(ct);
            var web = ctx.Web;

            var rootFolder = web.GetFolderByServerRelativeUrl(
                $"{GetSiteRelativePath()}/{EncodeLibraryTitle(libraryTitle)}");
            ctx.Load(rootFolder);
            await ctx.ExecuteQueryRetryAsync(retryCount: 3);

            var segments = folderPath.Split('/', StringSplitOptions.RemoveEmptyEntries);
            var current = rootFolder;

            foreach (var segment in segments)
            {
                var segKey = $"folder:{libraryTitle}/{string.Join("/", segments.TakeWhile(s => s != segment).Append(segment))}";
                if (_provisionedPaths.Contains(segKey))
                {
                    // Advance current to this folder
                    current = web.GetFolderByServerRelativeUrl(
                        current.ServerRelativeUrl + "/" + segment);
                    ctx.Load(current);
                    await ctx.ExecuteQueryRetryAsync(retryCount: 3);
                    continue;
                }

                ctx.Load(current, f => f.Folders);
                await ctx.ExecuteQueryRetryAsync(retryCount: 3);

                var existingFolder = current.Folders
                    .FirstOrDefault(f =>
                        string.Equals(f.Name, segment, StringComparison.OrdinalIgnoreCase));

                if (existingFolder == null)
                {
                    _logger.LogDebug(
                        "Creating folder '{Segment}' in '{Parent}'",
                        segment, current.ServerRelativeUrl);

                    existingFolder = current.Folders.Add(segment);
                    await ctx.ExecuteQueryRetryAsync(retryCount: 3);
                }

                _provisionedPaths.Add(segKey);
                current = existingFolder;
            }

            _provisionedPaths.Add(cacheKey);
        }

        /// <summary>
        /// Returns the full server-relative URL for a given library + folder path.
        /// </summary>
        public string BuildServerRelativePath(string libraryTitle, string folderPath)
        {
            var basePath = $"{GetSiteRelativePath()}/{EncodeLibraryTitle(libraryTitle)}";
            if (string.IsNullOrEmpty(folderPath)) return basePath;
            return $"{basePath}/{folderPath}";
        }

        // ── CSOM helpers ──────────────────────────────────────────────────────

        private async Task<ClientContext> BuildClientContextAsync(CancellationToken ct)
        {
            var token = await _authService.GetAccessTokenAsync(ct);
            var ctx = new ClientContext(_spConfig.SiteUrl);
            ctx.ExecutingWebRequest += (_, e) =>
            {
                e.WebRequestExecutor.RequestHeaders["Authorization"] =
                    "Bearer " + token;
            };
            return ctx;
        }

        private string GetSiteRelativePath()
        {
            var uri = new Uri(_spConfig.SiteUrl);
            return uri.AbsolutePath.TrimEnd('/');
        }

        private static string EncodeLibraryTitle(string title)
            => Uri.EscapeDataString(title).Replace("%20", "%20");
    }
}