using BlobToSharePointMigrator.Core.Models;

namespace BlobToSharePointMigrator.Core.Interfaces
{
    /// <summary>
    /// Transforms source blob paths into SharePoint destination paths
    /// according to the loaded mapping rules.
    /// </summary>
    public interface IPathMappingEngine
    {
        /// <summary>
        /// Loads mapping rules from the configured CSV / JSON file.
        /// Must be called once before <see cref="Transform"/> is invoked.
        /// </summary>
        Task LoadRulesAsync(CancellationToken cancellationToken = default);

        /// <summary>
        /// Applies mapping rules to a single inventory item,
        /// populating <see cref="BlobInventoryItem.MappedSharePointPath"/>.
        /// Returns the matched <see cref="PathMappingRule"/> or null if no rule matched.
        /// </summary>
        PathMappingRule? Transform(BlobInventoryItem item);

        /// <summary>
        /// Returns all currently loaded mapping rules (sorted by priority).
        /// </summary>
        IReadOnlyList<PathMappingRule> GetRules();

        /// <summary>
        /// Validates all rules for conflicts, missing targets, etc.
        /// Returns a list of warning/error messages (empty = valid).
        /// </summary>
        IReadOnlyList<string> ValidateRules();
    }
}