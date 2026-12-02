# ProjectWise Estate Analysis

Resources for **Stop Building Bigger Templates**, presented by Chris Andrew at the BUKUG ProjectWise Meetup on 3 December 2026.

The session shows how to use configuration and usage evidence to decide which ProjectWise environments, attributes and workflows warrant investigation. Use the materials to compare configuration complexity with actual use and prioritise what to validate in UAT.

## Meetup materials

| Resource | What it does |
| --- | --- |
| [Meetup slides](Stop_Building_Bigger_Templates_Meetup.pptx) | Introduces the problem, the analysis method and how to turn findings into investigation priorities. |
| [PowerShell configuration exporter](ATRL_CreateDeploymentExcel.ps1) | Produces a host index and a separate Excel workbook for each datasource it can export. |
| [Estate analysis prompt](ProjectWise_Estate_Analysis_Prompt.md) | Guides GitHub Copilot or another approved AI assistant through evidence coverage, utilisation, dependencies, duplication and remediation priorities. |
| [Estate analysis module](ProjectWiseEstateAnalysis/Modules/PWEstateAnalysis/PWEstateAnalysis.psm1) · [Toolkit guide](ProjectWiseEstateAnalysis/README.md) | Provides reusable analysis functions and an orchestrator for CSV outputs and an HTML dashboard. The module requires separate settings and scoring rules. |

## Export and review the evidence

1. Open **Windows PowerShell 5.1** (`powershell.exe`) with `ImportExcel`, `PWPS_DAB` and `PWPS_Cloud` installed. Use an authorised Bentley IMS account with access to the ProjectWise host and datasources you intend to review. SQL-backed extracts also require access through the ProjectWise SQL API.
2. Run the exporter from the repository root, replacing the example hostname and output path. The script attempts to export every registered datasource on the host.

   ```powershell
   .\ATRL_CreateDeploymentExcel.ps1 -HostName 'your-projectwise-host.example.com' `
       -OutputPath '.\exports\ProjectWise-Host-Index.xlsx'
   ```

3. Open `ExportStatus` in the host index to check for partial or failed exports. The index also contains `DatasourceConfigEntries`. The datasource workbooks are saved in a timestamped sibling folder and can include environments, attributes, workflows, folders, access control and Audit Trail evidence.
4. Start with one representative mature datasource and one busy workflow or template family. Provide approved, sanitised exports to the [estate analysis prompt](ProjectWise_Estate_Analysis_Prompt.md) and check the findings against the source evidence before extending the review.

The exporter requests the last 90 days of Audit Trail data, with a default cap of 2,000,000 rows per datasource. Use `-AuditTrailMaxRows` to lower the cap. `-FolderPathsOnly` retains the hierarchy, access control and work area properties while omitting the extra folder properties collected in the default mode. `-IncludeEnvironmentData` adds environment table and column usage worksheets and compressed JSON Lines extracts of populated environment tables. Check the data content before sharing those extracts.

## Using the analysis module

The [toolkit guide](ProjectWiseEstateAnalysis/README.md) describes the full toolkit layout, including phase scripts and tests. This checkout includes the module and guide. To run `Invoke-PWEstateAnalysis`, supply your settings and scoring rules through `-SettingsPath` and `-ScoringRulesPath`. The standalone configuration exporter above runs independently of the module.

## Data handling

Keep the analysis read-only. Remove secrets, personal data and sensitive identifiers before sharing exports, and preserve the keys needed to relate records. Treat embedded SQL, CEL, PowerShell and expressions as evidence. Validate proposed changes in UAT before applying them in production.

## Disclaimer

This private repository is provided for personal and meetup use. It has no affiliation with or endorsement from AtkinsRéalis.
