using BlobToSharePointMigrator.Core.Configuration;
using BlobToSharePointMigrator.Core.Interfaces;
using BlobToSharePointMigrator.Core.Models;
using CsvHelper;
using CsvHelper.Configuration;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using System.Globalization;
using System.Text.Json;

namespace BlobToSharePointMigrator.Infrastructure.Mapping
{
    /// <summary>
    /// Loads path-mapping rules from a CSV or JSON file and applies them
    /// to each <see cref="BlobInventoryItem"/> to produce a SharePoint destination path.
    ///
    /// Matching is performed in priority order (ascending); the first matching
    /// rule wins. A rule with SourcePrefix="*" acts as a catch-all.
    ///
    /// Supported tokens in TargetFolder / FileRenamePattern:
    ///   {YEAR}     → 4-digit year from blob LastModified
    ///   {MONTH}    → 2-digit month
    ///   {DAY}      → 2-digit day
    ///   {EXT}      → extension without dot (e.g. "pdf")
    ///   {FILENAME} → original file name without extension
    ///   {SUBPATH}  → the portion of the blob path after the matched prefix
    /// </summary>
    public sealed class PathMappingEngine : IPathMappingEngine
    {
        private readonly PathMappingConfig _config;
        private readonly ILogger<PathMappingEngine> _logger;
        private List<PathMappingRule> _rules = new();

        public PathMappingEngine(
            IOptions<MigrationConfiguration> options,
            ILogger<PathMappingEngine> logger)
        {
            _config = options.Value.PathMapping;
            _logger = logger;
        }

        // ── IPathMappingEngine ────────────────────────────────────────────────

        public async Task LoadRulesAsync(CancellationToken cancellationToken = default)
        {
            var path = _config.MappingFilePath;
            if (!File.Exists(path))
                throw new FileNotFoundException(
                    $"Path mapping file not found: {path}");

            _rules = _config.Format.ToLowerInvariant() switch
            {
                "json" => await LoadFromJsonAsync(path, cancellationToken),
                "csv" => await LoadFromCsvAsync(path, cancellationToken),
                _ => throw new InvalidOperationException(
                    $"Unsupported mapping format '{_config.Format}'. Use 'csv' or 'json'.")
            };

            // Sort by priority ascending (lower number = higher precedence)
            _rules = _rules.OrderBy(r => r.Priority).ToList();

            _logger.LogInformation(
                "Loaded {Count} path mapping rules from {File}",
                _rules.Count, path);

            var warnings = ValidateRules();
            foreach (var w in warnings)
                _logger.LogWarning("Mapping rule warning: {Warning}", w);
        }

        public PathMappingRule? Transform(BlobInventoryItem item)
        {
            if (_rules.Count == 0)
                throw new InvalidOperationException(
                    "No mapping rules loaded. Call LoadRulesAsync() first.");

            foreach (var rule in _rules)
            {
                if (!MatchesRule(item.ContainerPath + "/" + item.FileName, rule))
                    continue;

                ApplyRule(item, rule);
                return rule;
            }

            _logger.LogWarning(
                "No mapping rule matched blob '{Blob}'. Item will be skipped.",
                item.BlobName);
            return null;
        }

        public IReadOnlyList<PathMappingRule> GetRules() => _rules.AsReadOnly();

        public IReadOnlyList<string> ValidateRules()
        {
            var issues = new List<string>();

            if (_rules.Count == 0)
            {
                issues.Add("No mapping rules are loaded.");
                return issues;
            }

            // Check for duplicate source prefixes at same priority
            var duplicates = _rules
                .GroupBy(r => (r.SourcePrefix.ToLowerInvariant(), r.Priority))
                .Where(g => g.Count() > 1);
            foreach (var dup in duplicates)
                issues.Add($"Duplicate rule for prefix '{dup.Key.Item1}' at priority {dup.Key.Priority}.");

            // Check for missing target library
            foreach (var rule in _rules.Where(r => string.IsNullOrWhiteSpace(r.TargetLibrary)))
                issues.Add($"Rule with prefix '{rule.SourcePrefix}' has no TargetLibrary.");

            // Check for catch-all not being last
            var catchAll = _rules.FirstOrDefault(r => r.SourcePrefix == "*");
            if (catchAll != null && _rules.IndexOf(catchAll) != _rules.Count - 1)
                issues.Add("Catch-all rule ('*') should have the highest priority value (evaluated last).");

            return issues;
        }

        // ── Rule matching ─────────────────────────────────────────────────────

        private static bool MatchesRule(string fullBlobPath, PathMappingRule rule)
        {
            if (rule.SourcePrefix == "*") return true;

            // Normalise separators and compare prefix
            var normalised = fullBlobPath.Replace('\\', '/').TrimStart('/');
            var prefix = rule.SourcePrefix.Replace('\\', '/').TrimStart('/');

            return normalised.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
        }

        // ── Path construction ─────────────────────────────────────────────────

        private static void ApplyRule(BlobInventoryItem item, PathMappingRule rule)
        {
            var tokens = BuildTokenDictionary(item, rule);

            // Resolve target folder
            var targetFolder = ApplyTokens(rule.TargetFolder, tokens);

            // Optionally append sub-path after matched prefix
            if (rule.PreserveSubPath && rule.SourcePrefix != "*")
            {
                var subPath = GetSubPath(item, rule.SourcePrefix);
                if (!string.IsNullOrEmpty(subPath))
                    targetFolder = CombinePath(targetFolder, subPath);
            }

            // Resolve file name
            var fileName = string.IsNullOrWhiteSpace(rule.FileRenamePattern)
                ? item.FileName
                : ApplyTokens(rule.FileRenamePattern, tokens);

            // Make SharePoint-safe (strip illegal characters)
            fileName = SanitiseFileName(fileName);
            targetFolder = SanitiseFolderPath(targetFolder);

            // Compose full destination path: Library/Folder/FileName
            var destinationPath = string.IsNullOrEmpty(targetFolder)
                ? $"{rule.TargetLibrary}/{fileName}"
                : $"{rule.TargetLibrary}/{targetFolder}/{fileName}";

            item.MappedSharePointPath = destinationPath.Replace("//", "/");
        }

        private static string GetSubPath(BlobInventoryItem item, string prefix)
        {
            var fullPath = item.ContainerPath;
            var normPrefix = prefix.Replace('\\', '/').TrimStart('/').TrimEnd('/');
            var normPath = fullPath.Replace('\\', '/').TrimStart('/');

            if (!normPath.StartsWith(normPrefix, StringComparison.OrdinalIgnoreCase))
                return string.Empty;

            var sub = normPath[normPrefix.Length..].TrimStart('/');
            return sub;
        }

        private static Dictionary<string, string> BuildTokenDictionary(
            BlobInventoryItem item, PathMappingRule rule)
        {
            var dt = item.LastModified;
            var fileNameNoExt = Path.GetFileNameWithoutExtension(item.FileName);
            var subPath = rule.SourcePrefix != "*"
                ? GetSubPath(item, rule.SourcePrefix)
                : item.ContainerPath;

            return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["{YEAR}"]     = dt.Year.ToString("D4"),
                ["{MONTH}"]    = dt.Month.ToString("D2"),
                ["{DAY}"]      = dt.Day.ToString("D2"),
                ["{EXT}"]      = item.Extension.TrimStart('.'),
                ["{FILENAME}"] = fileNameNoExt,
                ["{SUBPATH}"]  = subPath
            };
        }

        private static string ApplyTokens(string template, Dictionary<string, string> tokens)
        {
            if (string.IsNullOrEmpty(template)) return template;
            foreach (var (token, value) in tokens)
                template = template.Replace(token, value, StringComparison.OrdinalIgnoreCase);
            return template;
        }

        private static string CombinePath(string left, string right)
        {
            if (string.IsNullOrEmpty(left)) return right;
            if (string.IsNullOrEmpty(right)) return left;
            return $"{left.TrimEnd('/')}/{right.TrimStart('/')}";
        }

        // ── SharePoint path sanitisation ──────────────────────────────────────

        // Characters not allowed in SharePoint file/folder names
        private static readonly char[] _illegalChars =
            { '"', '*', ':', '<', '>', '?', '/', '\\', '|', '#', '%', '&', '{', '}' };

        private static string SanitiseFileName(string name)
        {
            foreach (var c in _illegalChars)
                name = name.Replace(c, '_');
            // Remove leading/trailing dots and spaces
            name = name.Trim('.', ' ');
            if (string.IsNullOrWhiteSpace(name)) name = "_unnamed_";
            // Truncate to 128 chars (SP limit is 260 for full path)
            if (name.Length > 128)
            {
                var ext = Path.GetExtension(name);
                name = name[..(128 - ext.Length)] + ext;
            }
            return name;
        }

        private static string SanitiseFolderPath(string path)
        {
            if (string.IsNullOrEmpty(path)) return path;
            // Split on '/', sanitise each segment, rejoin
            var segments = path.Split('/', StringSplitOptions.RemoveEmptyEntries)
                               .Select(s => SanitiseFolderSegment(s));
            return string.Join("/", segments);
        }

        private static string SanitiseFolderSegment(string seg)
        {
            static readonly char[] illegals = { '"', '*', ':', '<', '>', '?', '\\', '|', '#', '%' };
            foreach (var c in illegals) seg = seg.Replace(c, '_');
            return seg.Trim('.', ' ');
        }

        // ── Rule loaders ──────────────────────────────────────────────────────

        private static async Task<List<PathMappingRule>> LoadFromCsvAsync(
            string path, CancellationToken ct)
        {
            using var reader = new StreamReader(path);
            using var csv = new CsvReader(reader, new CsvConfiguration(CultureInfo.InvariantCulture)
            {
                HeaderValidated = null,
                MissingFieldFound = null
            });

            var records = new List<PathMappingRule>();
            await foreach (var record in csv.GetRecordsAsync<PathMappingRule>(ct))
                records.Add(record);
            return records;
        }

        private static async Task<List<PathMappingRule>> LoadFromJsonAsync(
            string path, CancellationToken ct)
        {
            await using var stream = File.OpenRead(path);
            var rules = await JsonSerializer.DeserializeAsync<List<PathMappingRule>>(
                stream,
                new JsonSerializerOptions { PropertyNameCaseInsensitive = true },
                ct);
            return rules ?? new List<PathMappingRule>();
        }
    }
}