using BlobToSharePointMigrator.Core.Models;

namespace BlobToSharePointMigrator.Core.Interfaces
{
    /// <summary>
    /// Builds and persists the post-migration confirmation report.
    /// </summary>
    public interface IMigrationReportService
    {
        /// <summary>
        /// Compiles a <see cref="MigrationReport"/> from a completed run,
        /// writes an HTML report and a CSV failures list to the output directory,
        /// and returns the report model.
        /// </summary>
        Task<MigrationReport> GenerateAsync(
            MigrationRun run,
            CancellationToken cancellationToken = default);

        /// <summary>Serialises the report model to a JSON file alongside the HTML.</summary>
        Task SaveJsonAsync(
            MigrationReport report,
            string outputDirectory,
            CancellationToken cancellationToken = default);
    }
}