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
| `-IncludeEnvironmentData` | Adds environment table and column usage worksheets plus compressed JSON Lines extracts of populated environment tables. These extracts can contain document attribute values. |

## Analyse the exports

1. Start with one representative mature datasource and one busy workflow or template family. You can use existing exports if they cover the configuration and activity you want to investigate.
2. Fill in the context in the [analysis prompt](ProjectWise_Estate_Analysis_Prompt.md) and attach approved, sanitised exports. Remove secrets, personal data and sensitive identifiers while preserving the keys needed to relate records.
3. Use the prompt to identify gaps in the evidence and compare configuration complexity, dependencies and actual use. Check the findings against the source evidence. Use telemetry or controlled tests to substantiate performance claims.
4. Validate proposed changes in UAT before applying them in production.

These materials are shared for the BUKUG meetup. They have no official affiliation with or endorsement from AtkinsRéalis.
