# BlobToSharePoint Migrator - Build Plan

## Phase 1: Solution Structure
- [x] Create workspace directory
- [ ] Scaffold .NET 8 Worker Service solution
- [ ] Create all project files (.csproj, solution)

## Phase 2: Core Models & Configuration
- [ ] AppSettings / configuration models
- [ ] Blob inventory models
- [ ] Migration job models
- [ ] Path mapping models
- [ ] Migration report models

## Phase 3: Azure Blob Storage Layer
- [ ] BlobInventoryService (list all files, metadata)
- [ ] BlobDownloadService (stream content)

## Phase 4: Path Transformation Engine
- [ ] PathMappingEngine (apply folder rename/merge rules)
- [ ] MappingTableLoader (CSV/JSON mapping table)

## Phase 5: SharePoint Migration API Layer
- [ ] SharePointAuthService (certificate / client secret auth)
- [ ] SpmtPackageBuilder (build Migration API import package)
- [ ] MigrationApiService (submit, poll, complete jobs)
- [ ] SharePointProvisioningService (ensure libraries/folders exist)

## Phase 6: Orchestration & Worker
- [ ] MigrationOrchestrator (coordinate full pipeline)
- [ ] MigrationWorker (BackgroundService, Azure App Service host)
- [ ] DeltaLoadTracker (state file for reruns)
- [ ] ProgressReporter (live console + App Insights)

## Phase 7: Reporting
- [ ] MigrationReportService (final HTML + CSV report)

## Phase 8: Infrastructure & Deployment
- [ ] appsettings.json + appsettings.Production.json
- [ ] Dockerfile
- [ ] Azure App Service ARM/Bicep template
- [ ] deploy.sh script
- [ ] README.md with setup instructions

## Phase 9: Sample Mapping Table & Validation
- [ ] Sample path-mapping CSV
- [ ] MappingValidator
- [ ] Integration test harness (dry-run mode)