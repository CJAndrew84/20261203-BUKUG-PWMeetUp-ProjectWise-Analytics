# ProjectWise Estate Analysis Toolkit

Production PowerShell 5.1 toolkit for ProjectWise Configuration Intelligence (PWCI) and
"Stop Building Bigger Templates" analysis.

## Scope and Safety

- Windows PowerShell 5.1 compatible.
- Strict runtime defaults:
  - `Set-StrictMode -Version Latest`
  - `$ErrorActionPreference = 'Stop'`
- ProjectWise access uses `pwps_dab`.
- SQL access is read-only and enforced through `Select-PWSQLDataTable` + SQL validation.
- Only `SELECT`/`WITH` statements are permitted.
- Source exports are read-only inputs.
- Expressions, SQL, CEL and embedded script text are treated as data.
- The toolkit never modifies ProjectWise configuration.
- Resume/restart support is provided via `Data/Staging/checkpoint.json`.
- Failures are always logged to `Data/Staging/Failures.csv` and the run log file.

## Structure

- `Config/PWCI.Settings.psd1`: datasources, paths, report options, mature baseline list.
- `Config/PWCI.ScoringRules.psd1`: weights, thresholds, priority bands.
- `Scripts/`: executable entry points for each analysis phase.
- `Modules/PWEstateAnalysis/`: reusable module and orchestrator.
- `Data/Input`: input CSV/XLSX exports.
- `Data/Staging`: intermediate normalised outputs and checkpoints.
- `Data/Output`: timestamped deliverables.
- `Logs`: run log files.
- `Tests`: Pester tests.

## Quick Start

1. Configure datasource and mature baseline settings in `Config/PWCI.Settings.psd1`.
2. Place source exports under `Data/Input`.
3. Run end-to-end analysis:

```powershell
Set-Location .\ProjectWiseEstateAnalysis\Scripts
.\Invoke-PWEstateAnalysis.ps1 -Resume
```

## Datasource Auto-Discovery Mode

You can seed datasource settings in a controlled read-only mode.

- On-prem / classic estates use `Get-PWDSConfigEntry` (`pwps_dab`).
- Cloud-hosted estates (for example `*-pw.bentley.com`) use `Get-PWDatasourceConfigEntry` (`pwps_cloud`).
- Configuration import is SQL-first and reads datasource metadata directly from ProjectWise system tables (for example `dms_env`, `dms_tabs`, and environment table schemas).

Example (runtime only, discovered entries disabled by default):

```powershell
.\Invoke-PWEstateAnalysis.ps1 -AutoDiscoverDatasources -DiscoveryServer 'sncl-us-pw.bentley.com'
```

Example (discover from multiple servers in one run):

```powershell
.\Invoke-PWEstateAnalysis.ps1 -AutoDiscoverDatasources -DiscoveryServer 'sncl-us-pw.bentley.com','sncl-eu-pw.bentley.com'
```

`-DiscoveryServer` also accepts a single comma- or semicolon-delimited string value.

Example (discover + enable discovered entries for the current run):

```powershell
.\Invoke-PWEstateAnalysis.ps1 -AutoDiscoverDatasources -EnableDiscoveredDatasources
```

Example (discover + persist merged datasource list back to settings file):

```powershell
.\Invoke-PWEstateAnalysis.ps1 -AutoDiscoverDatasources -PersistDiscoveredDatasources
```

Optional filters:

- `-IncludeDiscoveredDatasources` (matches `Name`, `InternalName`, or `FullName`)
- `-ExcludeDiscoveredDatasources` (same matching rules)

## Phase Scripts

- `Import-PWEnvironmentConfiguration.ps1`
- `Get-PWEnvironmentUtilisation.ps1`
- `Get-PWEnvironmentComplexity.ps1`
- `Get-PWAttributeDependencies.ps1`
- `Get-PWRevisionIntelligence.ps1`
- `Get-PWEnvironmentDuplicates.ps1`
- `Get-PWMatureEnvironmentComparison.ps1`
- `Get-PWRemediationPriorities.ps1`
- `Export-PWEstateAnalysis.ps1`

## Outputs

Core staging artifacts include:

- `ConfigurationRows.csv`
- `EnvironmentsExtract.csv`
- `EnvironmentAttributesExtract.csv`
- `EnvironmentUtilisation.csv`
- `EnvironmentComplexity.csv`
- `AttributeDependencies.csv`
- `RevisionIntelligence.csv`
- `EnvironmentDuplicates.csv`
- `MatureEnvironmentComparison.csv`
- `RemediationPriorities.csv`
- `Failures.csv`

Timestamped copies and a manifest are exported to `Data/Output`.
Each run also generates a timestamped HTML dashboard in `Data/Output` (`*.Dashboard.html`) summarising key metrics, top remediation priorities, and recent failures.

## Testing

Run from the toolkit root:

```powershell
Invoke-Pester .\Tests
```

## Assumptions

- Environment and attribute extraction from Excel relies on expected export sheet names such as
  `Environments` and `EnvironmentAttributes`.
- Document-level attribute usage in dynamic environment tables is not inferred via synthetic joins.
  This toolkit reports evidence-based utilisation and dependency indicators without declaring
  attributes unused by default.
- Datasources are read from `PWCI.Settings.psd1`; dynamic discovery can be added later if needed.
- Datasource auto-discovery is optional and read-only. It uses `Get-PWDSConfigEntry` and does not modify ProjectWise configuration.
