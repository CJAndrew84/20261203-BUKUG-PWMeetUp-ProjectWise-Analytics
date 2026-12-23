# Stop Building Bigger Templates

**ProjectWise estate analysis · BUKUG ProjectWise Meetup · 3 December 2026 · Chris Andrew**

Which parts of a ProjectWise template are used in production? Which attributes and workflows deserve a closer look? This session shows how to use configuration exports and Audit Trail evidence to answer those questions and decide what to test in UAT.

| Meetup resource | Use it to |
| --- | --- |
| [Slides (PDF)](Stop_Building_Bigger_Templates_Meetup.pdf) | Read the presentation in your browser. |
| [Slides (PowerPoint)](Stop_Building_Bigger_Templates_Meetup.pptx) | Download the original slide deck. |
| [PowerShell exporter](ATRL_CreateDeploymentExcel.ps1) | Collect configuration and usage evidence from the datasources registered on a ProjectWise host. |
| [Estate analysis prompt](ProjectWise_Estate_Analysis_Prompt.md) | Use GitHub Copilot or another approved AI assistant to review the evidence and propose a focused UAT test. |

## Collect evidence from a ProjectWise host

Run the exporter in **Windows PowerShell 5.1** (`powershell.exe`) with `ImportExcel`, `PWPS_DAB` and `PWPS_Cloud` installed. Use an authorised Bentley IMS account and a host you have permission to review. SQL-backed extracts require ProjectWise SQL API access.

Run the following from the repository root with your hostname and preferred output path.

```powershell
.\ATRL_CreateDeploymentExcel.ps1 -HostName 'projectwise.example.com' `
    -OutputPath '.\exports\ProjectWise-Host-Index.xlsx'
```

The exporter attempts every datasource registered on the host. It writes an index workbook with `DatasourceConfigEntries` and `ExportStatus`, plus individual datasource workbooks in a timestamped sibling folder. Review `ExportStatus` in the index and in the individual workbooks before using the extracts. The workbooks can include environments, attributes, workflows, folders, access control and Audit Trail entries.

| Optional parameter | Effect |
| --- | --- |
| `-FolderPathsOnly` | Keeps the folder hierarchy, access control and work area properties while collecting fewer folder properties. |
| `-AuditTrailMaxRows` | Sets the per-datasource export cap for the last 90 days of Audit Trail entries. The default is 2,000,000 rows. |
| `-IncludeEnvironmentUsage` | Aggregate-only SQL profiling: population, NULL/blank/default/dash counts and length/width utilisation for each environment backing table. Does not export individual environment records. |
| `-EnvironmentColumnBatchSize` | Physical columns per aggregate query (default 40). Reduce if query size or server load requires it. |
| `-EnvironmentNearCapacityPercent` / `-EnvironmentLowUtilisationPercent` | Width review thresholds (default 90% and 50%). |
| `-EnvironmentFixedDefaultsByDatasource` | Optional datasource-specific known fixed defaults. Key by full login name, then schema.table, then physical attribute name. |
| `-IncludeEnvironmentSqlLiteralDefaults` | Also classify safely recognised constant SQL default values. Does not evaluate expressions or discover contextual ProjectWise defaults. |
| `-IncludeEnvironmentData` | Separate opt-in: legacy environment table/column worksheets plus compressed JSON Lines containing raw attribute records. May be large and sensitive; not needed for aggregate analysis. |
| `-TestEnvironmentUsage` | Runs the embedded offline mock tests without login or ProjectWise/Excel modules. |

## Profile environment population and column widths

Use the integrated profiler for estate analysis without downloading each document's attribute values:

```powershell
.\ATRL_CreateDeploymentExcel.ps1 -HostName 'projectwise.example.com' `
    -OutputPath '.\exports\ProjectWise-Host-Index.xlsx' `
    -IncludeEnvironmentUsage `
    -EnvironmentColumnBatchSize 40 `
    -EnvironmentNearCapacityPercent 90 `
    -EnvironmentLowUtilisationPercent 50
```

Each datasource workbook may include:

| Worksheet | Evidence |
| --- | --- |
| EnvironmentSQLTables | Environment ID/name to physical SQL table mapping with extraction status. |
| EnvironmentTableSummary | One row per unique backing table: meaningful/empty/partial/full column counts and width review counts. |
| EnvironmentSQLColumnUsage | Per-column null, blank, dash and default counts, meaningful population and coverage, declared width/units, observed all-value and meaningful length/width, near/at-capacity rows, headroom and advisory width review. |

The profiler discovers column names and SQL types dynamically; it profiles shared backing tables once, and generates batched read-only `SELECT` aggregates. Counts cover physical rows (which can include historical or orphan attribute records), not deduplicated current documents. Key/identity/computed fields are excluded from attribute summary totals. Batches are separate queries, not a single snapshot; a changed row count or invalid result causes that table's profile to fail rather than publish partial figures. Review ExportStatus and mapping/table Status before interpreting missing or zero values. Schedule large runs outside peak usage.

Text width comparisons use SQL bytes for char/varchar and UTF-16 code units for nchar/nvarchar. Logical SQL LEN excludes trailing spaces; required-width figures account for stored bytes, retaining variable-length trailing spaces and trimming ordinary fixed-width padding. MAX and legacy text types do not receive a finite capacity percentage. The maximum including defaults/placeholders matters for evaluating truncation risk; default and placeholder matches do not establish provenance. Width recommendations are advisory and do not estimate storage savings.

Supply known fixed defaults only where authorised and verified. Keep the policy scoped to the correct datasource, table and attribute:

```powershell
$defaults = @{
    'projectwise.example.com:example' = @{
        'dbo.EXAMPLE_DOC' = @{
            EXAMPLE_CODE = @('XX', 'TBC')
            EXAMPLE_TRIGGER = @('0')
        }
    }
}
.\ATRL_CreateDeploymentExcel.ps1 -HostName 'projectwise.example.com' `
    -OutputPath '.\exports\ProjectWise-Host-Index.xlsx' `
    -IncludeEnvironmentUsage -EnvironmentFixedDefaultsByDatasource $defaults
```

Literal Default, whitespace and --- are recognised automatically for text; numeric zero is not automatically empty. The optional SQL literal default flag does not evaluate SQL/CEL expressions. Configuration definitions and fixed default metadata can still be sensitive; sanitise before sharing.

Run the offline mocked checks:

```powershell
.\ATRL_CreateDeploymentExcel.ps1 -TestEnvironmentUsage
```

The tests cover 425 attributes, shared/empty/failed table mappings, Unicode, fixed padding, MAX/legacy text, near-limit placeholder values, counts and width reconciliation. Validate on a DEV/test host before an estate rollout (the host exporter attempts every datasource registered on the selected host). SQL API availability depends on ProjectWise version/hosting; do not treat an unsupported or failed query as non-use.

## Analyse the exports

1. Start with one representative mature datasource and one busy workflow or template family. You can use existing exports if they cover the configuration and activity you want to investigate.
2. Fill in the context in the [analysis prompt](ProjectWise_Estate_Analysis_Prompt.md) and attach approved, sanitised exports. Remove secrets, personal data and sensitive identifiers while preserving the keys needed to relate records.
3. Use the prompt to identify gaps in the evidence and compare configuration complexity, dependencies, actual use and observed column width. Ask for the rationalisation and width optimisation register, including business purpose, consumer checks, conditional target widths, exclusions and UAT prerequisites. Check findings against source evidence; use telemetry or controlled tests to substantiate performance/storage claims.
4. Validate proposed changes in UAT before applying them in production.

These materials are shared for the BUKUG meetup. They have no official affiliation with or endorsement from AtkinsRéalis.
