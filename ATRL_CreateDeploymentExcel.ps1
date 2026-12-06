<#
.SYNOPSIS
    Exports configuration workbooks for every datasource registered on a ProjectWise host.

.PARAMETER HostName
    ProjectWise Integration Server hostname. Each registered datasource receives its own configuration workbook.
    For compatibility, -DatasourceName and values in host:datasource format are also accepted.

.PARAMETER OutputPath
    Path to the host index workbook. Datasource workbooks are saved in a sibling run folder.

.PARAMETER FolderPathsOnly
    Uses PopulatePaths for folder inventory and still exports the full hierarchy, access control,
    and work area properties. Omit this switch to include the additional folder properties from Slow mode.

.PARAMETER IncludeEnvironmentData
    Exports all rows and columns from each populated environment SQL Server table as compressed JSON Lines.
    Adds EnvironmentTables and EnvironmentColumnUsage to each datasource workbook. Requires the ProjectWise SQL API.

.PARAMETER AuditTrailMaxRows
    Maximum number of audit-trail rows to export per datasource for the last 90 days.
    Default is 2000000 rows, split across multiple worksheets as needed.
#>
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', 'workflows', Justification = 'False positive from analyzer parsing; no variable named workflows is used in this script.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', 'lookupUsers', Justification = 'False positive from analyzer parsing; no variable named lookupUsers is used in this script.')]
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [Alias('DatasourceName')]
    [ValidatePattern('^[^:\s]+(?::[^:\s]+)?$')]
    [string]$HostName,

    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath,

    [switch]$FolderPathsOnly,

    [switch]$IncludeEnvironmentData,

    [ValidateRange(1, 2000000)]
    [int]$AuditTrailMaxRows = 2000000
)

# ---------------------------------------------
# Helper for consistent time-stamped progress output
# ---------------------------------------------
function Write-Step {
    param(
        [Parameter(Mandatory)]
        [string]$Message,

        [ValidateSet('INFO','OK','WARN','ERROR')]
        [string]$Level = 'INFO'
    )

    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $prefix = "[$ts][$Level]"

    $color = switch ($Level) {
        'INFO'  { 'Cyan' }
        'OK'    { 'Green' }
        'WARN'  { 'Yellow' }
        'ERROR' { 'Red' }
        default { 'White' }
    }

    Write-Host "$prefix $Message" -ForegroundColor $color
}

function New-DeploymentWorksheet {
    param($Package, [string]$Name, $SourceWorksheet, [string]$SourcePath, [string]$RecoveryDirectory)

    $Name = ($Name -replace '[\[\]:*?/\\]', '_').Trim("'")
    $BaseName = $Name.Substring(0, [math]::Min(31, $Name.Length))
    $Name = $BaseName
    $Number = 2
    while ($Package.Workbook.Worksheets[$Name]) {
        $Suffix = "_$Number"
        $Name = $BaseName.Substring(0, [math]::Min($BaseName.Length, 31 - $Suffix.Length)) + $Suffix
        $Number++
    }
    if ($SourceWorksheet) {
        # BUG FIX: Cross-package worksheet cloning can produce corrupted workbook/table XML.
        # Always import as value-only content to keep generated workbook valid in Excel.
        $null = New-Item -Path $RecoveryDirectory -ItemType Directory -Force -ErrorAction Stop
        $RecoveryPath = Join-Path $RecoveryDirectory (Split-Path -Path $SourcePath -Leaf)
        if (-not (Test-Path -LiteralPath $RecoveryPath)) {
            Copy-Item -LiteralPath $SourcePath -Destination $RecoveryPath -Force -ErrorAction Stop
        }

        if ($Package.Workbook.Worksheets[$Name]) {
            $Package.Workbook.Worksheets.Delete($Name)
        }

        $Worksheet = $Package.Workbook.Worksheets.Add($Name)
        if ($SourceWorksheet.Dimension) {
            foreach ($Cell in $SourceWorksheet.Cells[$SourceWorksheet.Dimension.Address]) {
                if ($null -eq $Cell.Value) { continue }

                $Worksheet.SetValue($Cell.Start.Row, $Cell.Start.Column, $Cell.Value)
                if ($null -ne $Cell.Style -and $null -ne $Cell.Style.Numberformat) {
                    $Worksheet.Cells[$Cell.Address].Style.Numberformat.Format = $Cell.Style.Numberformat.Format
                }
            }
        }

        return $Worksheet
    }
    $Package.Workbook.Worksheets.Add($Name)
}

function Add-DeploymentRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Package,
        [Parameter(Mandatory)][string]$WorksheetName,
        [Parameter(ValueFromPipeline)]$InputObject,
        [System.Collections.IDictionary]$Context = @{},
        [int]$LogEvery = 0,
        [switch]$ReplaceWorksheet
    )

    begin {
        $MaxExcelRows = 1048576
        $MaxCellCharacters = 32767
        $Columns = [ordered]@{}
        $Sheets = [System.Collections.Generic.List[object]]::new()
        $BaseWorksheet = $null
        $Worksheet = $null
        $Row = 2
        $Count = 0

        if ($ReplaceWorksheet) {
            $BaseWorksheet = $Package.Workbook.Worksheets[$WorksheetName]
            if ($null -ne $BaseWorksheet) {
                if ($BaseWorksheet.Tables.Count -gt 0) {
                    $TableNames = @($BaseWorksheet.Tables | ForEach-Object { $_.Name })
                    foreach ($TableName in $TableNames) {
                        $BaseWorksheet.Tables.Delete($TableName)
                    }
                }

                if ($BaseWorksheet.Dimension) {
                    $BaseWorksheet.Cells[$BaseWorksheet.Dimension.Address].Clear()
                }
            }
        }
    }
    process {
        $Records = if ($InputObject -is [System.Data.DataTable]) { $InputObject.Rows } else { $InputObject }
        foreach ($Record in $Records) {
            if ($null -eq $Record) { continue }

            if ($null -eq $Worksheet -or $Row -gt $MaxExcelRows) {
                if ($null -eq $Worksheet -and $ReplaceWorksheet -and $null -ne $BaseWorksheet) {
                    $Worksheet = $BaseWorksheet
                }
                else {
                    $Worksheet = New-DeploymentWorksheet -Package $Package -Name $WorksheetName
                }

                $Worksheet.Row(1).Style.Font.Bold = $true
                $Worksheet.View.FreezePanes(2, 1)
                $Worksheet.DefaultColWidth = 24
                $Sheets.Add($Worksheet)
                $Row = 2
                foreach ($Name in $Columns.Keys) {
                    $Worksheet.SetValue(1, $Columns[$Name], $Name)
                }
            }

            $Values = [ordered]@{}
            foreach ($Name in $Context.Keys) {
                $Values[$Name] = $Context[$Name]
            }
            if ($Record -is [System.Data.DataRow]) {
                foreach ($Column in $Record.Table.Columns) {
                    $Name = $Column.ColumnName
                    if ($Values.Contains($Name)) { $Name = "Entry.$Name" }
                    $Values[$Name] = $Record[$Column]
                }
            }
            elseif ($Record -is [string] -or $Record -is [ValueType]) {
                $Values['Value'] = $Record
            }
            else {
                foreach ($Property in $Record.PSObject.Properties) {
                    $Name = $Property.Name
                    if ($Values.Contains($Name)) { $Name = "Entry.$Name" }
                    $Values[$Name] = $Property.Value
                }
            }

            foreach ($Name in $Values.Keys) {
                if (-not $Columns.Contains($Name)) {
                    $Columns[$Name] = $Columns.Count + 1
                    foreach ($Sheet in $Sheets) {
                        $Sheet.SetValue(1, $Columns[$Name], $Name)
                    }
                }
                $Value = $Values[$Name]
                if ($null -eq $Value -or $Value -is [DBNull]) { continue }
                if ($Value -is [enum]) {
                    $Value = $Value.ToString()
                }
                elseif ($Value -isnot [string] -and $Value -isnot [ValueType]) {
                    $Value = ConvertTo-Json -InputObject $Value -Depth 20 -Compress -ErrorAction Stop -WarningAction Stop
                }
                if ($Value -is [string] -and $Value.Length -gt $MaxCellCharacters) {
                    throw "Field '$Name' in '$($Worksheet.Name)' at row $Row exceeds Excel's cell limit."
                }
                $Worksheet.SetValue($Row, $Columns[$Name], $Value)
            }

            $Row++
            $Count++
            if ($LogEvery -gt 0 -and $Count % $LogEvery -eq 0) {
                Write-Step ("{0} rows written to {1}." -f $Count, $WorksheetName) "INFO"
            }
        }
    }
    end {
        foreach ($Sheet in $Sheets) {
            $Sheet.Cells[$Sheet.Dimension.Address].AutoFilter = $true
        }
        "$Count rows"
    }
}

function Copy-DeploymentWorksheets {
    param($Package, [string]$SourcePath, [string]$Prefix = '', [string]$RecoveryDirectory)

    if (-not (Test-Path -LiteralPath $SourcePath -PathType Leaf)) {
        throw 'The ProjectWise exporter produced no workbook.'
    }

    $Source = Open-ExcelPackage -Path $SourcePath -ErrorAction Stop
    try {
        foreach ($Sheet in $Source.Workbook.Worksheets) {
            $Name = switch ($Sheet.Name) {
                'WorkflowStates' { 'State_order' }
                'lkp_dc_attributes' { 'LookupDocs' }
                'lkp_user1_attributes' { 'LookupUsers' }
                default { "$Prefix$($Sheet.Name)" }
            }
            $Destination = New-DeploymentWorksheet -Package $Package -Name $Name -SourceWorksheet $Sheet `
                -SourcePath $SourcePath -RecoveryDirectory $RecoveryDirectory
            $Destination.Name
        }
        if (Test-Path -LiteralPath (Join-Path $RecoveryDirectory (Split-Path -Path $SourcePath -Leaf))) {
            "Original ProjectWise workbook preserved in $(Split-Path -Path $RecoveryDirectory -Leaf)"
        }
    }
    finally {
        $Source.Dispose()
    }
}

function Test-DeploymentWorksheetHasData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Worksheet
    )

    if ($null -eq $Worksheet -or $null -eq $Worksheet.Dimension) {
        return $false
    }

    foreach ($Cell in $Worksheet.Cells[$Worksheet.Dimension.Address]) {
        if ($null -ne $Cell.Value -and "$($Cell.Value)".Trim() -ne '') {
            return $true
        }
    }

    $false
}

function Repair-DeploymentWorksheetNames {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Package
    )

    $Repairs = 0
    $Worksheets = @($Package.Workbook.Worksheets)
    $GroupedByBaseName = [ordered]@{}

    foreach ($Worksheet in $Worksheets) {
        if ($Worksheet.Name -match '^(?<Base>.+)_(?<Suffix>\d+)$') {
            $BaseName = $Matches['Base']
            if (-not $GroupedByBaseName.Contains($BaseName)) {
                $GroupedByBaseName[$BaseName] = [System.Collections.Generic.List[object]]::new()
            }
            $GroupedByBaseName[$BaseName].Add($Worksheet)
        }
    }

    foreach ($BaseName in $GroupedByBaseName.Keys) {
        $BaseSheet = $Package.Workbook.Worksheets[$BaseName]
        if ($null -eq $BaseSheet) {
            continue
        }

        if (Test-DeploymentWorksheetHasData -Worksheet $BaseSheet) {
            continue
        }

        $Candidates = @($GroupedByBaseName[$BaseName] | Sort-Object Name)
        $Promoted = $null
        foreach ($Candidate in $Candidates) {
            if (Test-DeploymentWorksheetHasData -Worksheet $Candidate) {
                $Promoted = $Candidate
                break
            }
        }

        if ($null -eq $Promoted) {
            continue
        }

        $Package.Workbook.Worksheets.Delete($BaseName)
        $Promoted.Name = $BaseName
        $Repairs++
    }

    $Repairs
}

function Invoke-DeploymentSection {
    param(
        [System.Collections.Generic.List[object]]$Status,
        [string]$Name,
        [scriptblock]$Action
    )

    Write-Step "Exporting $Name..." "INFO"
    try {
        $Details = @(& $Action) -join '; '
        $Status.Add([pscustomobject]@{ Section = $Name; Status = 'Complete'; Detail = $Details })
    }
    catch {
        $Message = $_.Exception.Message
        $CompatibilityError = $Message -match '(?i)projectwise\s+explorer.*2026\.5' -or
                      $Message -match '(?i)requires?.*2026\.5' -or
                      $Message -match '(?i)2026\.5\+' -or
                      ($Message -match '(?i)unable\s+to\s+find\s+an\s+entry\s+point\s+named\s+''aaapi_' -and
                       $Message -match '(?i)\bin\s+DLL\s+''dmscli\.dll''')

        if ($CompatibilityError) {
            $Status.Add([pscustomobject]@{ Section = $Name; Status = 'Skipped'; Detail = $Message })
            Write-Step "Export of '$Name' skipped. $Message" "WARN"
            return
        }

        $Status.Add([pscustomobject]@{ Section = $Name; Status = 'Failed'; Detail = $Message })
        Write-Step "Export of '$Name' failed. $Message" "WARN"
    }
}

function Export-EnvironmentTableData {
    param(
        [Parameter(Mandatory)][System.Data.DataTable]$Table,
        [Parameter(Mandatory)][string]$TableName,
        [Parameter(Mandatory)][string]$Path
    )

    $Columns = $Table.Columns
    $Populated = [int[]]::new($Columns.Count)
    $FirstValues = [object[]]::new($Columns.Count)
    $Varies = [bool[]]::new($Columns.Count)
    if ($Table.Rows.Count -gt 0) {
        $Encoding = [System.Text.UTF8Encoding]::new($false)
        $TempPath = "$Path.tmp"
        try {
            $File = [System.IO.File]::Open($TempPath, [System.IO.FileMode]::CreateNew)
            try {
                $Compressed = [System.IO.Compression.GZipStream]::new($File, [System.IO.Compression.CompressionLevel]::Optimal, $true)
                try {
                    $Writer = [System.IO.StreamWriter]::new($Compressed, $Encoding, 65536, $true)
                    try {
                        $RowsWritten = 0
                        foreach ($Row in $Table.Rows) {
                            $Record = [System.Collections.Specialized.OrderedDictionary]::new([System.StringComparer]::Ordinal)
                            for ($Index = 0; $Index -lt $Columns.Count; $Index++) {
                                $Column = $Columns[$Index]
                                $Value = $Row[$Index]
                                if ($Value -is [DBNull]) { $Value = $null }
                                if ($Value -is [byte[]]) { $Value = [Convert]::ToBase64String($Value) }
                                $Record.Add($Column.ColumnName, $Value)
                                if ($null -eq $Value -or ($Value -is [string] -and [string]::IsNullOrWhiteSpace($Value))) { continue }

                                if ($Populated[$Index] -eq 0) {
                                    $FirstValues[$Index] = $Value
                                }
                                elseif (-not $Varies[$Index] -and -not [object]::Equals($FirstValues[$Index], $Value)) {
                                    $Varies[$Index] = $true
                                }
                                $Populated[$Index]++
                            }

                            $Writer.WriteLine((ConvertTo-Json -InputObject $Record -Depth 20 -Compress -ErrorAction Stop -WarningAction Stop))
                            $RowsWritten++
                            if ($RowsWritten % 10000 -eq 0) {
                                Write-Step ("{0}/{1} environment rows written for '{2}'." -f $RowsWritten, $Table.Rows.Count, $TableName) "INFO"
                            }
                        }
                    }
                    finally { $Writer.Dispose() }
                }
                finally { $Compressed.Dispose() }
            }
            finally { $File.Dispose() }

            Move-Item -LiteralPath $TempPath -Destination $Path -ErrorAction Stop
        }
        finally {
            if (Test-Path -LiteralPath $TempPath) { Remove-Item -LiteralPath $TempPath -ErrorAction SilentlyContinue }
        }
    }

    $RowCount = $Table.Rows.Count
    for ($Index = 0; $Index -lt $Columns.Count; $Index++) {
        $Column = $Columns[$Index]
        $Classification = if ($RowCount -eq 0) { 'NoRows' }
                          elseif ($Populated[$Index] -eq 0) { 'Empty' }
                          elseif ($Varies[$Index]) { 'Varying' }
                          else { 'Constant' }
        $CoveragePercent = if ($RowCount) { [math]::Round(100.0 * $Populated[$Index] / $RowCount, 2) } else { 0 }
        [pscustomobject]@{
            TableName       = $TableName
            ColumnName      = $Column.ColumnName
            ColumnType      = $Column.DataType.FullName
            ProjectWiseKey  = $Column.ColumnName -in @('o_projectno', 'o_itemno', 'o_attrno')
            Rows            = $RowCount
            PopulatedRows   = $Populated[$Index]
            BlankRows       = $RowCount - $Populated[$Index]
            CoveragePercent = $CoveragePercent
            Usage           = $Classification
        }
    }
}

function Get-DeploymentEnvironmentsViaSql {
    [CmdletBinding()]
    param()

    $Sql = @"
SELECT
    e.o_envno AS EnvironmentId,
    e.o_envname AS Name,
    e.o_envdesc AS Description,
    t.o_tabno AS TableId,
    t.o_tabname AS TableName
FROM dms_env e
LEFT JOIN dms_tabs t ON e.o_tabno = t.o_tabno
"@

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Get-DeploymentUsersViaSql {
    [CmdletBinding()]
    param()

    $Sql = @"
SELECT
    u.o_userno AS UserId,
    u.o_username AS Name,
    u.o_userdesc AS Description,
    u.o_email AS Email
FROM dms_user u
WHERE u.o_username IS NOT NULL AND u.o_username <> ''
"@

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Export-EnvironmentUsage {
    param($Package, [string]$WorkbookPath)

    $DirectoryName = [System.IO.Path]::GetFileNameWithoutExtension($WorkbookPath) + '-environment-data'
    $Directory = Join-Path (Split-Path -Path $WorkbookPath -Parent) $DirectoryName
    $Environments = @()
    try {
        Write-Step "Reading environments via SQL (dms_env + dms_tabs)..." "INFO"
        $EnvironmentTable = Get-DeploymentEnvironmentsViaSql
        if ($EnvironmentTable -is [System.Data.DataTable] -and $EnvironmentTable.Rows.Count -gt 0) {
            $SqlEnvironmentRows = [System.Collections.Generic.List[object]]::new()
            foreach ($Row in $EnvironmentTable.Rows) {
                $Name = if ($Row['Name'] -is [DBNull]) { '' } else { [string]$Row['Name'] }
                $TableName = if ($Row['TableName'] -is [DBNull]) { '' } else { [string]$Row['TableName'] }
                if ([string]::IsNullOrWhiteSpace($Name) -or [string]::IsNullOrWhiteSpace($TableName)) {
                    continue
                }
                $SqlEnvironmentRows.Add([pscustomobject]@{
                    Name      = $Name
                    TableName = $TableName
                })
            }
            $Environments = @($SqlEnvironmentRows)
        }
    }
    catch {
        Write-Step "SQL environment discovery failed. Falling back to Get-PWEnvironments. $($_.Exception.Message)" "WARN"
    }

    if ($Environments.Count -eq 0) {
        $Environments = @(PWPS_DAB\Get-PWEnvironments -ErrorAction Stop)
    }

    if ($Environments.Count -eq 0) { return 'No environments returned' }

    $null = New-Item -Path $Directory -ItemType Directory -ErrorAction Stop
    $Tables = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::Ordinal)
    $Mappings = [System.Collections.Generic.List[object]]::new()
    $Coverage = [System.Collections.Generic.List[object]]::new()
    foreach ($Environment in $Environments) {
        $TableName = [string]$Environment.TableName
        if (-not $Tables.ContainsKey($TableName)) {
            $Result = [pscustomobject]@{ Status = 'Complete'; Rows = $null; DataFile = ''; Detail = '' }
            $Tables.Add($TableName, $Result)
            try {
                if ($TableName -notmatch '^[\p{L}_][\p{L}\p{N}_]*(?:\.[\p{L}_][\p{L}\p{N}_]*)?$') {
                    throw 'The backing table name is missing or is not a supported SQL Server identifier.'
                }
                $SqlTable = (($TableName -split '\.') | ForEach-Object { "[$_]" }) -join '.'
                $FileName = '{0:D3}-{1}.jsonl.gz' -f $Tables.Count, $TableName
                Write-Step "Reading environment table '$TableName' ($($Tables.Count))..." "INFO"
                $Data = PWPS_DAB\Select-PWSQL -SQLSelectStatement "SELECT * FROM $SqlTable" -ErrorAction Stop
                if ($Data -isnot [System.Data.DataTable] -or $Data.Columns.Count -eq 0) {
                    throw 'The ProjectWise SQL API did not return a table with a column schema.'
                }
                $Result.Rows = $Data.Rows.Count
                Write-Step ("Writing {0} rows from '{1}'..." -f $Result.Rows, $TableName) "INFO"
                Export-EnvironmentTableData -Table $Data -TableName $TableName -Path (Join-Path $Directory $FileName) |
                    ForEach-Object { $Coverage.Add($_) }
                if ($Result.Rows) { $Result.DataFile = Join-Path $DirectoryName $FileName }
            }
            catch {
                $Result.Status = 'Failed'
                $Result.Detail = $_.Exception.Message
                Write-Step "Environment table '$TableName' failed. $($Result.Detail)" "WARN"
            }
            finally {
                $Data = $null
            }
        }
        $Result = $Tables[$TableName]
        $Mappings.Add([pscustomobject]@{
            Environment = $Environment.Name
            TableName   = $TableName
            Rows        = $Result.Rows
            Status      = $Result.Status
            DataFile    = $Result.DataFile
            Detail      = $Result.Detail
        })
    }

    $null = $Mappings | Add-DeploymentRows -Package $Package -WorksheetName 'EnvironmentTables'
    $null = $Coverage | Add-DeploymentRows -Package $Package -WorksheetName 'EnvironmentColumnUsage'
    $Failed = @($Tables.Values | Where-Object Status -eq 'Failed').Count
    if ($Failed) { throw "$Failed of $($Tables.Count) tables could not be exported. See EnvironmentTables for details." }
    "$($Tables.Count) tables exported"
}

function Get-DeploymentFoldersViaSql {
    [CmdletBinding()]
    param()

    # Keep SQL simple for broad datasource compatibility; derive hierarchy in PowerShell.
    $Sql = 'SELECT * FROM dms_proj'

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Convert-DeploymentFolderRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Data.DataTable]$FolderTable
    )

    $Rows = @($FolderTable.Rows)
    if ($Rows.Count -eq 0) {
        return @()
    }

    $FolderById = @{}
    foreach ($Row in $Rows) {
        $Id = [int]$Row['o_projectno']
        $FolderById[$Id] = $Row
    }

    $PathById = @{}
    $DepthById = @{}
    $VisitState = @{}

    function Resolve-FolderPath {
        param([int]$ProjectNo)

        if ($PathById.ContainsKey($ProjectNo)) {
            return $PathById[$ProjectNo]
        }

        if ($VisitState[$ProjectNo] -eq 1) {
            $PathById[$ProjectNo] = '\\'
            $DepthById[$ProjectNo] = 0
            return $PathById[$ProjectNo]
        }

        $Current = $FolderById[$ProjectNo]
        if ($null -eq $Current) {
            $PathById[$ProjectNo] = '\\'
            $DepthById[$ProjectNo] = 0
            return $PathById[$ProjectNo]
        }

        $VisitState[$ProjectNo] = 1

        $Name = [string]$Current['o_name']
        if ([string]::IsNullOrWhiteSpace($Name)) {
            $Name = [string]$ProjectNo
        }

        $ParentNo = $null
        if ($Current['o_parentno'] -isnot [DBNull]) {
            $ParentNo = [int]$Current['o_parentno']
        }

        $IsRoot = ($null -eq $ParentNo) -or ($ParentNo -eq 0) -or ($ParentNo -eq $ProjectNo) -or (-not $FolderById.ContainsKey($ParentNo))
        if ($IsRoot) {
            $Path = "\\$Name"
            $Depth = 0
        }
        else {
            $ParentPath = Resolve-FolderPath -ProjectNo $ParentNo
            $Path = if ($ParentPath -eq '\\') { "\\$Name" } else { "$ParentPath\\$Name" }
            $Depth = ([int]$DepthById[$ParentNo]) + 1
        }

        $VisitState[$ProjectNo] = 2
        $PathById[$ProjectNo] = $Path
        $DepthById[$ProjectNo] = $Depth
        return $Path
    }

    foreach ($Id in @($FolderById.Keys)) {
        $null = Resolve-FolderPath -ProjectNo ([int]$Id)
    }

    $Output = [System.Collections.Generic.List[object]]::new()
    foreach ($Row in $Rows) {
        $Id = [int]$Row['o_projectno']
        $ParentNo = $null
        if ($Row['o_parentno'] -isnot [DBNull]) {
            $ParentNo = [int]$Row['o_parentno']
        }
        $IsRoot = ($null -eq $ParentNo) -or ($ParentNo -eq 0) -or ($ParentNo -eq $Id) -or (-not $FolderById.ContainsKey($ParentNo))

        $Object = [ordered]@{}
        foreach ($Column in $FolderTable.Columns) {
            $ColumnName = $Column.ColumnName
            $Value = $Row[$ColumnName]
            if ($Value -is [DBNull]) { $Value = $null }
            $Object[$ColumnName] = $Value
        }
        $Object['FullPath'] = [string]$PathById[$Id]
        $Object['ItemPath'] = [string]$PathById[$Id]
        $Object['PathDepth'] = [int]$DepthById[$Id]
        $Object['IsRoot'] = $IsRoot

        $Output.Add([pscustomobject]$Object)
    }

    $Output
}

function Convert-DeploymentAclMaskToString {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][uint32]$Mask
    )

    if ($Mask -eq 0) {
        return 'None'
    }

    $Flags = [System.Collections.Generic.List[string]]::new()
    if (($Mask -band ([uint32]1)) -ne ([uint32]0)) { $Flags.Add('Control') }
    if (($Mask -band ([uint32]2)) -ne ([uint32]0)) { $Flags.Add('Write') }
    if (($Mask -band ([uint32]4)) -ne ([uint32]0)) { $Flags.Add('Read') }
    if (($Mask -band ([uint32]8)) -ne ([uint32]0)) { $Flags.Add('FileWrite') }
    if (($Mask -band ([uint32]16)) -ne ([uint32]0)) { $Flags.Add('FileRead') }
    if (($Mask -band ([uint32]32)) -ne ([uint32]0)) { $Flags.Add('Create') }
    if (($Mask -band ([uint32]64)) -ne ([uint32]0)) { $Flags.Add('Delete') }
    if (($Mask -band ([uint32]128)) -ne ([uint32]0)) { $Flags.Add('Free') }
    if (($Mask -band ([uint32]256)) -ne ([uint32]0)) { $Flags.Add('ChangeWorkflowState') }

    if ($Flags.Count -eq 0) {
        return [string]$Mask
    }

    [string]::Join(', ', $Flags)
}

function Get-DeploymentAccessControlViaSql {
    [CmdletBinding()]
    param()

    $Sql = @"
SELECT
    p.o_projectno AS FolderID,
    p.o_parentno AS ParentFolderID,
    p.o_aclno AS CurrentACL,
    parent.o_aclno AS ParentACL,
    A.o_objtype AS AclType,
    A.o_memtype AS AclMemberType,
    w.o_workflowname AS AclWorkflow,
    s.o_statename AS AclState,
    COALESCE(
        U.o_username,
        UL.o_name,
        G.o_groupname,
        CASE WHEN A.o_memtype IN (4, 5) THEN 'Everyone' END
    ) AS AclMemberName,
    A.o_mask AS AclMask
FROM dms_proj p
LEFT JOIN dms_proj parent ON parent.o_projectno = p.o_parentno
LEFT JOIN dms_acce A ON A.o_aclno = p.o_aclno
LEFT JOIN dms_work w ON A.o_workflowno = w.o_workflowno
LEFT JOIN dms_stat s ON A.o_stateno = s.o_stateno
LEFT JOIN dms_user U ON A.o_memtype = 1 AND A.o_memberno = U.o_userno
LEFT JOIN dms_ulst UL ON A.o_memtype = 3 AND A.o_memberno = UL.o_usrlstno
LEFT JOIN dms_grp G ON A.o_memtype = 2 AND A.o_memberno = G.o_groupno
"@

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Get-DeploymentAuditTrail90DaysViaSql {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][int]$MaxRows
    )

    $Cutoff = (Get-Date).AddDays(-90).ToString('yyyy-MM-dd HH:mm:ss')
    $Sql = @"
SELECT TOP ($MaxRows)
    *
FROM dms_audt
WHERE o_acttime >= '$Cutoff'
ORDER BY o_acttime DESC
"@

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Get-DeploymentWorkAreasViaSql {
    [CmdletBinding()]
    param()

    $Sql = @"
SELECT
    p.*
FROM dms_proj p
WHERE p.o_type = '2'
"@

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Get-DeploymentProjectResourcesViaSql {
    [CmdletBinding()]
    param()

    $Sql = @"
SELECT
    proj.o_projectno AS ProjectID,
    proj.o_projectname AS ProjectName,
    proj.o_projectdesc AS ProjectDescription,
    proj.o_type AS ProjectTypeId,
    proj.o_classid AS WorkAreaTypeId,
    pr.o_restype AS ResourceTypeId,
    pr.o_resid AS ResourceId,
    pr.o_flags AS ResourceFlags,
    appl.o_applname AS ApplicationName,
    env.o_envname AS EnvironmentName,
    stor.o_storname AS StorageAreaName,
    vw.o_name AS ViewName,
    wf.o_workflowname AS WorkflowName,
    wsp.o_workspaceprofilename AS WorkspaceProfileName,
    COALESCE(
        wf.o_workflowname,
        env.o_envname,
        stor.o_storname,
        vw.o_name,
        appl.o_applname,
        wsp.o_workspaceprofilename,
        CAST(pr.o_resid AS VARCHAR(64))
    ) AS ResourceName
FROM dms_projectresources pr
INNER JOIN dms_proj proj ON proj.o_projectno = pr.o_projectno
LEFT JOIN dms_appl appl ON pr.o_restype = 1 AND appl.o_applno = pr.o_resid
LEFT JOIN dms_env env ON pr.o_restype = 3 AND env.o_envno = pr.o_resid
LEFT JOIN dms_stor stor ON pr.o_restype = 4 AND stor.o_storno = pr.o_resid
LEFT JOIN dms_view vw ON pr.o_restype = 5 AND vw.o_viewno = pr.o_resid
LEFT JOIN dms_work wf ON pr.o_restype = 6 AND wf.o_workflowno = pr.o_resid
LEFT JOIN dms_workspaceprof wsp ON pr.o_restype = 7 AND wsp.o_workspaceprofileno = pr.o_resid
WHERE proj.o_type = '2'
"@

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Get-DeploymentMatchingColumnName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Data.DataTable]$Table,
        [Parameter(Mandatory)][string[]]$PreferredNames
    )

    foreach ($PreferredName in $PreferredNames) {
        foreach ($Column in $Table.Columns) {
            if ([string]::Equals([string]$Column.ColumnName, [string]$PreferredName, [System.StringComparison]::OrdinalIgnoreCase)) {
                return [string]$Column.ColumnName
            }
        }
    }

    $null
}

function Convert-DeploymentProjectResourceTypeName {
    [CmdletBinding()]
    param(
        [AllowNull()]$TypeId
    )

    if ($null -eq $TypeId -or $TypeId -is [DBNull]) {
        return ''
    }

    try {
        $TypeIdInt = [int]$TypeId
    }
    catch {
        return ''
    }

    switch ($TypeIdInt) {
        1 { 'Application' }
        2 { 'Department' }
        3 { 'Environment' }
        4 { 'StorageArea' }
        5 { 'View' }
        6 { 'Workflow' }
        7 { 'WorkspaceProfile' }
        default { '' }
    }
}

function Convert-DeploymentProjectResourceFlags {
    [CmdletBinding()]
    param(
        [AllowNull()]$Flags
    )

    if ($null -eq $Flags -or $Flags -is [DBNull]) {
        return [pscustomobject]@{
            FlagsValue       = $null
            IsInherited      = $null
            HasNoAssociation = $null
        }
    }

    try {
        $FlagValue = [int]$Flags
    }
    catch {
        return [pscustomobject]@{
            FlagsValue       = $null
            IsInherited      = $null
            HasNoAssociation = $null
        }
    }

    [pscustomobject]@{
        FlagsValue       = $FlagValue
        IsInherited      = ($FlagValue -band 1) -ne 0
        HasNoAssociation = ($FlagValue -band 2) -ne 0
    }
}

function Get-DeploymentAccessMembershipViaSql {
    [CmdletBinding()]
    param()

    $Sql = @"
SELECT
    'Group' AS ParentType,
    g.o_groupname AS ParentName,
    CAST(g.o_groupno AS VARCHAR(64)) AS ParentId,
    'User' AS MemberType,
    u.o_username AS MemberName,
    CAST(u.o_userno AS VARCHAR(64)) AS MemberId
FROM dms_grpm gm
INNER JOIN dms_grp g ON gm.o_groupno = g.o_groupno
LEFT JOIN dms_user u ON gm.o_userno = u.o_userno

UNION ALL

SELECT
    'UserList' AS ParentType,
    ul.o_name AS ParentName,
    CAST(ul.o_usrlstno AS VARCHAR(64)) AS ParentId,
    CASE ulsm.o_memtype
        WHEN 1 THEN 'User'
        WHEN 2 THEN 'Group'
        WHEN 3 THEN 'UserList'
        ELSE 'Other'
    END AS MemberType,
    COALESCE(
        u.o_username,
        g.o_groupname,
        ul2.o_name,
        CAST(ulsm.o_memberno AS VARCHAR(64))
    ) AS MemberName,
    CAST(ulsm.o_memberno AS VARCHAR(64)) AS MemberId
FROM dms_ulsm ulsm
INNER JOIN dms_ulst ul ON ulsm.o_usrlstno = ul.o_usrlstno
LEFT JOIN dms_user u ON ulsm.o_memtype = 1 AND ulsm.o_memberno = u.o_userno
LEFT JOIN dms_grp g ON ulsm.o_memtype = 2 AND ulsm.o_memberno = g.o_groupno
LEFT JOIN dms_ulst ul2 ON ulsm.o_memtype = 3 AND ulsm.o_memberno = ul2.o_usrlstno
"@

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Get-DeploymentSimpleTableViaSql {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$TableName
    )

    if ($TableName -notmatch '^[A-Za-z_][A-Za-z0-9_]*$') {
        throw "Unsupported SQL table name '$TableName'."
    }

    $Sql = "SELECT * FROM $TableName"
    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Get-DeploymentApplicationsViaSql {
    [CmdletBinding()]
    param()

    Get-DeploymentSimpleTableViaSql -TableName 'dms_appl'
}

function Get-DeploymentAuditTrailSettingsViaSql {
    [CmdletBinding()]
    param()

    Get-DeploymentSimpleTableViaSql -TableName 'dms_acfg'
}

function Get-DeploymentStorageAreasViaSql {
    [CmdletBinding()]
    param()

    Get-DeploymentSimpleTableViaSql -TableName 'dms_stor'
}

function Get-DeploymentManagedWorkspaceBlocksViaSql {
    [CmdletBinding()]
    param()

    Get-DeploymentSimpleTableViaSql -TableName 'workspace_mgt_block'
}

function Get-DeploymentGroupsViaSql {
    [CmdletBinding()]
    param()

    Get-DeploymentSimpleTableViaSql -TableName 'dms_grp'
}

function Get-DeploymentRenditionProfilesViaSql {
    [CmdletBinding()]
    param()

    $Sql = @"
SELECT
    rp.*,
    po.o_name AS DefaultPrintStyleName,
    rf.o_fmtTyp AS DefaultRenditionFormatType,
    fo.o_name AS DefaultFileNameOptionName,
    doo.o_name AS DefaultDestinationOptionName
FROM rendsvc_prof rp
LEFT JOIN rendsvc_prsnopt po ON rp.o_dfPrsnID = po.o_prsnID
LEFT JOIN rendsvc_rndnfmt rf ON rp.o_dfRndnID = rf.o_rndnID
LEFT JOIN rendsvc_fnamopt fo ON rp.o_dfFnamID = fo.o_fnamID
LEFT JOIN rendsvc_dstnopt doo ON rp.o_dfDstnID = doo.o_dstnID
"@

    PWPS_DAB\Select-PWSQL -SQLSelectStatement $Sql -ErrorAction Stop
}

function Get-DeploymentUserListsViaSql {
    [CmdletBinding()]
    param()

    $UserListTable = Get-DeploymentSimpleTableViaSql -TableName 'dms_ulst'
    if ($UserListTable -isnot [System.Data.DataTable] -or $UserListTable.Rows.Count -eq 0) {
        return @()
    }

    $MemberSql = @"
SELECT
    ulsm.o_usrlstno AS UserListId,
    ulsm.o_memtype AS MemberTypeId,
    COALESCE(
        u.o_username,
        g.o_groupname,
        ul2.o_name,
        CAST(ulsm.o_memberno AS VARCHAR(64))
    ) AS MemberName
FROM dms_ulsm ulsm
LEFT JOIN dms_user u ON ulsm.o_memtype = 1 AND ulsm.o_memberno = u.o_userno
LEFT JOIN dms_grp g ON ulsm.o_memtype = 2 AND ulsm.o_memberno = g.o_groupno
LEFT JOIN dms_ulst ul2 ON ulsm.o_memtype = 3 AND ulsm.o_memberno = ul2.o_usrlstno
"@

    $MemberTable = PWPS_DAB\Select-PWSQL -SQLSelectStatement $MemberSql -ErrorAction Stop
    $MembersByList = @{}
    if ($MemberTable -is [System.Data.DataTable] -and $MemberTable.Rows.Count -gt 0) {
        foreach ($Row in $MemberTable.Rows) {
            if ($Row['UserListId'] -is [DBNull]) { continue }

            $UserListId = [int]$Row['UserListId']
            if (-not $MembersByList.ContainsKey($UserListId)) {
                $MembersByList[$UserListId] = [ordered]@{
                    UserMembers     = [System.Collections.Generic.List[string]]::new()
                    GroupMembers    = [System.Collections.Generic.List[string]]::new()
                    UserListMembers = [System.Collections.Generic.List[string]]::new()
                }
            }

            $MemberName = if ($Row['MemberName'] -is [DBNull]) { '' } else { [string]$Row['MemberName'] }
            if ([string]::IsNullOrWhiteSpace($MemberName)) { continue }

            $MemberTypeId = if ($Row['MemberTypeId'] -is [DBNull]) { 0 } else { [int]$Row['MemberTypeId'] }
            switch ($MemberTypeId) {
                1 { $MembersByList[$UserListId].UserMembers.Add($MemberName) }
                2 { $MembersByList[$UserListId].GroupMembers.Add($MemberName) }
                3 { $MembersByList[$UserListId].UserListMembers.Add($MemberName) }
            }
        }
    }

    $Output = [System.Collections.Generic.List[object]]::new()
    foreach ($Row in $UserListTable.Rows) {
        $UserListId = if ($Row['o_usrlstno'] -is [DBNull]) { $null } else { [int]$Row['o_usrlstno'] }
        $Members = if ($null -ne $UserListId -and $MembersByList.ContainsKey($UserListId)) { $MembersByList[$UserListId] } else { $null }

        $Object = [ordered]@{}
        foreach ($Column in $UserListTable.Columns) {
            $ColumnName = $Column.ColumnName
            $Value = $Row[$ColumnName]
            if ($Value -is [DBNull]) { $Value = $null }
            $Object[$ColumnName] = $Value
        }

        $UserMembers = if ($null -ne $Members) { [string]::Join('; ', $Members.UserMembers) } else { '' }
        $GroupMembers = if ($null -ne $Members) { [string]::Join('; ', $Members.GroupMembers) } else { '' }
        $UserListMembers = if ($null -ne $Members) { [string]::Join('; ', $Members.UserListMembers) } else { '' }

        $Object['UserMembers'] = $UserMembers
        $Object['GroupMembers'] = $GroupMembers
        $Object['UserListMembers'] = $UserListMembers
        $Object['MemberCount'] = @(
            if ($null -ne $Members) { $Members.UserMembers.Count + $Members.GroupMembers.Count + $Members.UserListMembers.Count } else { 0 }
        )[0]

        $Output.Add([pscustomobject]$Object)
    }

    $Output
}

function Export-DeploymentDatasource {
    param([string]$LoginName, [string]$WorkbookPath, [string]$ScratchPath, [string]$ServerName, $ConfigEntry, [switch]$FolderPathsOnly)

    $ErrorActionPreference = 'Stop'
    $Status = [System.Collections.Generic.List[object]]::new()
    $Package = Open-ExcelPackage -Path $WorkbookPath -Create -ErrorAction Stop
    try {
        $null = $ConfigEntry | Add-DeploymentRows -Package $Package -WorksheetName 'DatasourceConfigEntries' -Context @{ QueriedHostName = $ServerName }
        $DabLoggedIn = $false
        try {
            $DabLoggedIn = (PWPS_DAB\New-PWLogin -BentleyIMS -DatasourceName $LoginName -DoNotCreateWorkingDirectory -NonAdminLogin -ErrorAction Stop) -eq $true
            if (-not $DabLoggedIn) { throw "PWPS_DAB could not log into $LoginName." }
        }
        catch {
            $Status.Add([pscustomobject]@{ Section = 'PWPS_DAB login'; Status = 'Failed'; Detail = $_.Exception.Message })
        }

        if ($DabLoggedIn) {
            try {
                $WorkbookExports = [ordered]@{
                    'Environments' = { PWPS_DAB\Export-PWEnvironments -OutputFileName $PartPath }
                    'Workflows' = { PWPS_DAB\Export-PWWorkflows -OutputFileName $PartPath }
                    'GlobalViews' = { PWPS_DAB\Export-PWViews -OutputFileName $PartPath }
                    'UserViews' = { PWPS_DAB\Export-PWViews -OutputFileName $PartPath -ViewUsers $Users }
                    'AttributeExchange' = { PWPS_DAB\Export-PWTagMappings -OutputFile $PartPath }
                    'WorkAreaTypes' = { PWPS_DAB\Export-PWRichProjectDefinitions -OutputFileName $PartPath }
                    'SQLLookups' = { PWPS_DAB\Export-PWLookupTablesToXLSX -OutputFile $PartPath }
                    'WorkflowRules' = { PWPS_DAB\Export-PWWREWorkbook -OutputFileName $PartPath }
                }

                foreach ($Section in $WorkbookExports.Keys) {
                    Invoke-DeploymentSection -Status $Status -Name $Section -Action {
                        if ($Section -eq 'UserViews') {
                            $Users = @()
                            try {
                                Write-Step "Reading users via SQL (dms_user) for UserViews export..." "INFO"
                                $UserTable = Get-DeploymentUsersViaSql
                                if ($UserTable -is [System.Data.DataTable] -and $UserTable.Rows.Count -gt 0) {
                                    $Users = @(
                                        $UserTable.Rows |
                                            ForEach-Object {
                                                if ($_['Name'] -is [DBNull]) { return $null }
                                                [string]$_['Name']
                                            } |
                                            Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
                                    )
                                }
                            }
                            catch {
                                Write-Step "SQL user discovery failed. Falling back to Get-PWUsersByMatch. $($_.Exception.Message)" "WARN"
                            }
                            if ($Users.Count -eq 0) {
                                $Users = @(PWPS_DAB\Get-PWUsersByMatch -UserName '*')
                            }
                            if ($Users.Count -eq 0) { return 'No users returned' }
                        }
                        $PartPath = Join-Path $ScratchPath "$Section.xlsx"
                        $null = & $WorkbookExports[$Section]
                        $Prefix = if ($Section -eq 'UserViews') { 'User_' } else { '' }
                        $RecoveryDirectory = Join-Path (Split-Path -Path $WorkbookPath -Parent) ([IO.Path]::GetFileNameWithoutExtension($WorkbookPath) + '-native')
                        Copy-DeploymentWorksheets -Package $Package -SourcePath $PartPath -Prefix $Prefix -RecoveryDirectory $RecoveryDirectory
                    }
                }

                Invoke-DeploymentSection -Status $Status -Name 'Applications' -Action {
                    Write-Step "Reading Applications via SQL (dms_appl)..." "INFO"
                    try {
                        $Table = Get-DeploymentApplicationsViaSql
                        if ($Table -is [System.Data.DataTable] -and $Table.Rows.Count -gt 0) {
                            $null = $Table | Add-DeploymentRows -Package $Package -WorksheetName 'Applications' -LogEvery 5000 -ReplaceWorksheet
                            "SQL Applications export returned $($Table.Rows.Count) rows"
                            return
                        }
                        Write-Step "SQL Applications query returned no rows. Falling back to Get-PWApplications." "WARN"
                    }
                    catch {
                        Write-Step "SQL Applications export failed. Falling back to Get-PWApplications. $($_.Exception.Message)" "WARN"
                    }

                    PWPS_DAB\Get-PWApplications -ReturnAllProperties |
                        Add-DeploymentRows -Package $Package -WorksheetName 'Applications' -ReplaceWorksheet
                }

                Invoke-DeploymentSection -Status $Status -Name 'AuditTrailSettings' -Action {
                    Write-Step "Reading audit trail settings via SQL (dms_acfg)..." "INFO"
                    try {
                        $Table = Get-DeploymentAuditTrailSettingsViaSql
                        if ($Table -is [System.Data.DataTable] -and $Table.Rows.Count -gt 0) {
                            $null = $Table | Add-DeploymentRows -Package $Package -WorksheetName 'AuditTrailSettings' -LogEvery 5000 -ReplaceWorksheet
                            "SQL AuditTrailSettings export returned $($Table.Rows.Count) rows"
                            return
                        }
                        Write-Step "SQL AuditTrailSettings query returned no rows. Falling back to Get-PWAuditTrailSettings." "WARN"
                    }
                    catch {
                        Write-Step "SQL AuditTrailSettings export failed. Falling back to Get-PWAuditTrailSettings. $($_.Exception.Message)" "WARN"
                    }

                    PWPS_DAB\Get-PWAuditTrailSettings |
                        Add-DeploymentRows -Package $Package -WorksheetName 'AuditTrailSettings' -ReplaceWorksheet
                }

                Invoke-DeploymentSection -Status $Status -Name 'StorageAreas' -Action {
                    Write-Step "Reading storage areas via SQL (dms_stor)..." "INFO"
                    try {
                        $Table = Get-DeploymentStorageAreasViaSql
                        if ($Table -is [System.Data.DataTable] -and $Table.Rows.Count -gt 0) {
                            $null = $Table | Add-DeploymentRows -Package $Package -WorksheetName 'StorageAreas' -LogEvery 5000 -ReplaceWorksheet
                            "SQL StorageAreas export returned $($Table.Rows.Count) rows"
                            return
                        }
                        Write-Step "SQL StorageAreas query returned no rows. Falling back to Get-PWStorageAreaList." "WARN"
                    }
                    catch {
                        Write-Step "SQL StorageAreas export failed. Falling back to Get-PWStorageAreaList. $($_.Exception.Message)" "WARN"
                    }

                    PWPS_DAB\Get-PWStorageAreaList |
                        Add-DeploymentRows -Package $Package -WorksheetName 'StorageAreas' -ReplaceWorksheet
                }

                Invoke-DeploymentSection -Status $Status -Name 'RenditionProfiles' -Action {
                    Write-Step "Reading rendition profiles via SQL (rendsvc_prof)..." "INFO"
                    try {
                        $Table = Get-DeploymentRenditionProfilesViaSql
                        if ($Table -is [System.Data.DataTable] -and $Table.Rows.Count -gt 0) {
                            $null = $Table | Add-DeploymentRows -Package $Package -WorksheetName 'RenditionProfiles' -LogEvery 5000 -ReplaceWorksheet
                            "SQL RenditionProfiles export returned $($Table.Rows.Count) rows"
                            return
                        }
                        Write-Step "SQL RenditionProfiles query returned no rows. Falling back to Get-PWRenditionProfiles." "WARN"
                    }
                    catch {
                        Write-Step "SQL RenditionProfiles export failed. Falling back to Get-PWRenditionProfiles. $($_.Exception.Message)" "WARN"
                    }

                    PWPS_DAB\Get-PWRenditionProfiles |
                        Add-DeploymentRows -Package $Package -WorksheetName 'RenditionProfiles' -ReplaceWorksheet
                }

                Invoke-DeploymentSection -Status $Status -Name 'ManagedWorkspaceBlocks' -Action {
                    Write-Step "Reading managed workspace blocks via SQL (workspace_mgt_block)..." "INFO"
                    try {
                        $Table = Get-DeploymentManagedWorkspaceBlocksViaSql
                        if ($Table -is [System.Data.DataTable] -and $Table.Rows.Count -gt 0) {
                            $null = $Table | Add-DeploymentRows -Package $Package -WorksheetName 'ManagedWorkspaceBlocks' -LogEvery 5000 -ReplaceWorksheet
                            "SQL ManagedWorkspaceBlocks export returned $($Table.Rows.Count) rows"
                            return
                        }
                        Write-Step "SQL ManagedWorkspaceBlocks query returned no rows. Falling back to Get-PWManagedWorkspaceConfigBlocks." "WARN"
                    }
                    catch {
                        Write-Step "SQL ManagedWorkspaceBlocks export failed. Falling back to Get-PWManagedWorkspaceConfigBlocks. $($_.Exception.Message)" "WARN"
                    }

                    PWPS_DAB\Get-PWManagedWorkspaceConfigBlocks -WorkspaceLevel All |
                        Add-DeploymentRows -Package $Package -WorksheetName 'ManagedWorkspaceBlocks' -ReplaceWorksheet
                }

                Invoke-DeploymentSection -Status $Status -Name 'Groups' -Action {
                    Write-Step "Reading groups via SQL (dms_grp)..." "INFO"
                    try {
                        $Table = Get-DeploymentGroupsViaSql
                        if ($Table -is [System.Data.DataTable] -and $Table.Rows.Count -gt 0) {
                            $null = $Table | Add-DeploymentRows -Package $Package -WorksheetName 'Groups' -LogEvery 5000 -ReplaceWorksheet
                            "SQL Groups export returned $($Table.Rows.Count) rows"
                            return
                        }
                        Write-Step "SQL Groups query returned no rows. Falling back to Get-PWGroups." "WARN"
                    }
                    catch {
                        Write-Step "SQL Groups export failed. Falling back to Get-PWGroups. $($_.Exception.Message)" "WARN"
                    }

                    PWPS_DAB\Get-PWGroups |
                        Add-DeploymentRows -Package $Package -WorksheetName 'Groups' -ReplaceWorksheet
                }

                Invoke-DeploymentSection -Status $Status -Name 'UserLists' -Action {
                    Write-Step "Reading user lists via SQL (dms_ulst + dms_ulsm)..." "INFO"
                    try {
                        $Rows = @(Get-DeploymentUserListsViaSql)
                        if ($Rows.Count -gt 0) {
                            $null = $Rows | Add-DeploymentRows -Package $Package -WorksheetName 'UserLists' -LogEvery 5000 -ReplaceWorksheet
                            "SQL UserLists export returned $($Rows.Count) rows"
                            return
                        }
                        Write-Step "SQL UserLists query returned no rows. Falling back to Get-PWUserLists." "WARN"
                    }
                    catch {
                        Write-Step "SQL UserLists export failed. Falling back to Get-PWUserLists. $($_.Exception.Message)" "WARN"
                    }

                    PWPS_DAB\Get-PWUserLists |
                        Add-DeploymentRows -Package $Package -WorksheetName 'UserLists' -ReplaceWorksheet
                }

                $FolderRowsCache = $null
                function Get-FolderRowsCached {
                    if ($null -eq $FolderRowsCache) {
                        $FolderTable = Get-DeploymentFoldersViaSql
                        if ($FolderTable -isnot [System.Data.DataTable]) {
                            throw 'SQL folder query did not return a DataTable.'
                        }
                        if ($FolderTable.Rows.Count -eq 0) {
                            throw 'SQL folder query returned no rows.'
                        }
                        $FolderRowsCache = @(Convert-DeploymentFolderRows -FolderTable $FolderTable)
                        if ($FolderRowsCache.Count -eq 0) {
                            throw 'Folder conversion produced no rows.'
                        }
                    }
                    $FolderRowsCache
                }

                Invoke-DeploymentSection -Status $Status -Name 'Folders' -Action {
                    Write-Step "Reading folder hierarchy from SQL (dms_proj) with computed paths..." "INFO"
                    $FolderRows = @(Get-FolderRowsCached)
                    $null = $FolderRows | Add-DeploymentRows -Package $Package -WorksheetName 'Folders' -LogEvery 5000 -ReplaceWorksheet
                    "SQL folder export returned $($FolderRows.Count) rows"
                }
                Invoke-DeploymentSection -Status $Status -Name 'AccessControl' -Action {
                    Write-Step "Reading access control via SQL (dms_proj + dms_acce)..." "INFO"
                    $FolderRows = @(Get-FolderRowsCached)
                    if ($FolderRows.Count -eq 0) {
                        throw 'No folder rows are available for access control path resolution.'
                    }

                    $FolderById = @{}
                    foreach ($FolderRow in $FolderRows) {
                        $FolderById[[int]$FolderRow.o_projectno] = $FolderRow
                    }

                    $AclTable = Get-DeploymentAccessControlViaSql
                    if ($AclTable -isnot [System.Data.DataTable]) {
                        throw 'ACL SQL query did not return a DataTable.'
                    }

                    $AccessRows = [System.Collections.Generic.List[object]]::new()
                    foreach ($Row in $AclTable.Rows) {
                        $FolderId = if ($Row['FolderID'] -is [DBNull]) { 0 } else { [int]$Row['FolderID'] }
                        if (-not $FolderById.ContainsKey($FolderId)) {
                            continue
                        }

                        $Folder = $FolderById[$FolderId]
                        $ParentFolderId = if ($Row['ParentFolderID'] -is [DBNull]) { $null } else { [int]$Row['ParentFolderID'] }
                        $CurrentAcl = if ($Row['CurrentACL'] -is [DBNull]) { $null } else { [int]$Row['CurrentACL'] }
                        $ParentAcl = if ($Row['ParentACL'] -is [DBNull]) { $null } else { [int]$Row['ParentACL'] }
                        $AclTypeVal = if ($Row['AclType'] -is [DBNull]) { 0 } else { [int]$Row['AclType'] }
                        $AclMemberTypeVal = if ($Row['AclMemberType'] -is [DBNull]) { 0 } else { [int]$Row['AclMemberType'] }
                        $AclMaskVal = if ($Row['AclMask'] -is [DBNull]) { [uint32]0 } else { [uint32]$Row['AclMask'] }

                        $AclTypeName = switch ($AclTypeVal) {
                            1 { 'Environment_Project' }
                            2 { 'Project' }
                            3 { 'Environment_Document' }
                            4 { 'Document' }
                            default { 'Other' }
                        }
                        $SecurityType = if ($AclTypeName -like '*Project*') { 'Project' } else { 'Document' }
                        $MemberType = switch ($AclMemberTypeVal) {
                            1 { 'User' }
                            2 { 'Group' }
                            3 { 'UserList' }
                            4 { 'Everyone' }
                            5 { 'Everyone' }
                            default { 'Other' }
                        }

                        $InheritingFrom = ''
                        if ($null -ne $ParentAcl -and $null -ne $CurrentAcl -and $CurrentAcl -eq $ParentAcl -and $null -ne $ParentFolderId -and $FolderById.ContainsKey($ParentFolderId)) {
                            $InheritingFrom = [string]$FolderById[$ParentFolderId].FullPath
                        }

                        $AccessRows.Add([pscustomobject]@{
                            FolderID                 = $FolderId
                            ProjectName              = [string]$Folder.o_name
                            SecurityType             = $SecurityType
                            Type                     = $MemberType
                            Name                     = if ($Row['AclMemberName'] -is [DBNull]) { '' } else { [string]$Row['AclMemberName'] }
                            Access_Control_Settings  = Convert-DeploymentAclMaskToString -Mask $AclMaskVal
                            Workflow                 = if ($Row['AclWorkflow'] -is [DBNull]) { '' } else { [string]$Row['AclWorkflow'] }
                            State                    = if ($Row['AclState'] -is [DBNull]) { '' } else { [string]$Row['AclState'] }
                            InheritingFrom           = $InheritingFrom
                            FullPath                 = [string]$Folder.FullPath
                            CurrentACL               = $CurrentAcl
                            ParentACL                = $ParentAcl
                        })
                    }

                    if ($AccessRows.Count -eq 0) {
                        throw 'ACL SQL query returned no rows after transformation.'
                    }

                    $null = $AccessRows | Add-DeploymentRows -Package $Package -WorksheetName 'AccessControl' -LogEvery 5000 -ReplaceWorksheet
                    "SQL access control export returned $($AccessRows.Count) rows"
                }
                Invoke-DeploymentSection -Status $Status -Name 'WorkAreas' -Action {
                    Write-Step "Reading WorkAreas via SQL (RichProjects / upgraded folders)..." "INFO"
                    try {
                        $FolderRows = @(Get-FolderRowsCached)
                        $FolderById = @{}
                        foreach ($FolderRow in $FolderRows) {
                            $FolderById[[int]$FolderRow.o_projectno] = $FolderRow
                        }

                        $WorkAreaTable = Get-DeploymentWorkAreasViaSql
                        if ($WorkAreaTable -is [System.Data.DataTable] -and $WorkAreaTable.Rows.Count -gt 0) {
                            $WorkAreaRows = [System.Collections.Generic.List[object]]::new()
                            foreach ($Row in $WorkAreaTable.Rows) {
                                $ProjectId = [int]$Row['o_projectno']
                                $Path = if ($FolderById.ContainsKey($ProjectId)) { [string]$FolderById[$ProjectId].FullPath } else { '' }

                                $Object = [ordered]@{}
                                foreach ($Column in $WorkAreaTable.Columns) {
                                    $ColumnName = $Column.ColumnName
                                    $Value = $Row[$ColumnName]
                                    if ($Value -is [DBNull]) { $Value = $null }
                                    $Object[$ColumnName] = $Value
                                }
                                $Object['FullPath'] = $Path
                                $Object['WorkAreaPath'] = $Path
                                $WorkAreaRows.Add([pscustomobject]$Object)
                            }

                            $null = $WorkAreaRows | Add-DeploymentRows -Package $Package -WorksheetName 'WorkAreas' -LogEvery 5000 -ReplaceWorksheet
                            "SQL WorkAreas export returned $($WorkAreaRows.Count) rows"
                            return
                        }
                        Write-Step "SQL WorkAreas query returned no rows. Falling back to Get-PWRichProjects." "WARN"
                    }
                    catch {
                        Write-Step "SQL WorkAreas export failed. Falling back to Get-PWRichProjects. $($_.Exception.Message)" "WARN"
                    }

                    PWPS_DAB\Get-PWRichProjects -PopulatePaths -PopulateProjectProperties |
                        Add-DeploymentRows -Package $Package -WorksheetName 'WorkAreas' -ReplaceWorksheet
                }
                Invoke-DeploymentSection -Status $Status -Name 'ProjectResources' -Action {
                    Write-Step "Reading ProjectResources via SQL for RichProjects (SDK: AADMS_PROJECT_TYPE_RICH=2)..." "INFO"
                    try {
                        $FolderRows = @(Get-FolderRowsCached)
                        $FolderById = @{}
                        foreach ($FolderRow in $FolderRows) {
                            $FolderById[[int]$FolderRow.o_projectno] = $FolderRow
                        }

                        $ProjectResourceTable = Get-DeploymentProjectResourcesViaSql
                        if ($ProjectResourceTable -is [System.Data.DataTable] -and $ProjectResourceTable.Rows.Count -gt 0) {
                            $ResourceTypeColumnName = Get-DeploymentMatchingColumnName -Table $ProjectResourceTable -PreferredNames @(
                                'ResourceTypeId',
                                'ResourceType',
                                'ResourceTypeID',
                                'o_resourcetype',
                                'o_restype',
                                'resourcetype',
                                'restype',
                                'TypeId'
                            )
                            $ResourceFlagsColumnName = Get-DeploymentMatchingColumnName -Table $ProjectResourceTable -PreferredNames @(
                                'ResourceFlags',
                                'ResourceFlag',
                                'ResourceAssociationFlags',
                                'Flags',
                                'o_flags',
                                'o_flag',
                                'assocflags',
                                'resflags'
                            )

                            $ProjectResourceRows = [System.Collections.Generic.List[object]]::new()
                            foreach ($Row in $ProjectResourceTable.Rows) {
                                $ProjectId = if ($Row['ProjectID'] -is [DBNull]) { 0 } else { [int]$Row['ProjectID'] }
                                $Path = if ($FolderById.ContainsKey($ProjectId)) { [string]$FolderById[$ProjectId].FullPath } else { '' }

                                $TextValue = if ($Row['o_valueText'] -is [DBNull]) { $null } else { [string]$Row['o_valueText'] }
                                $IntValue = if ($Row['o_valueInt'] -is [DBNull]) { $null } else { $Row['o_valueInt'] }
                                $DoubleValue = if ($Row['o_valueDouble'] -is [DBNull]) { $null } else { $Row['o_valueDouble'] }

                                $ResourceValue = if ($null -ne $TextValue -and $TextValue.Trim().Length -gt 0) {
                                    $TextValue
                                }
                                elseif ($null -ne $IntValue) {
                                    $IntValue
                                }
                                else {
                                    $DoubleValue
                                }

                                $Object = [ordered]@{}
                                foreach ($Column in $ProjectResourceTable.Columns) {
                                    $ColumnName = $Column.ColumnName
                                    $Value = $Row[$ColumnName]
                                    if ($Value -is [DBNull]) { $Value = $null }
                                    $Object[$ColumnName] = $Value
                                }

                                if (-not [string]::IsNullOrWhiteSpace($ResourceTypeColumnName)) {
                                    $RawResourceTypeId = if ($Row[$ResourceTypeColumnName] -is [DBNull]) { $null } else { $Row[$ResourceTypeColumnName] }
                                    if ($null -ne $RawResourceTypeId) {
                                        try {
                                            $Object['ResourceTypeId'] = [int]$RawResourceTypeId
                                        }
                                        catch {
                                            $Object['ResourceTypeId'] = $RawResourceTypeId
                                        }
                                    }
                                    $Object['ResourceTypeName'] = Convert-DeploymentProjectResourceTypeName -TypeId $RawResourceTypeId
                                }

                                if (-not [string]::IsNullOrWhiteSpace($ResourceFlagsColumnName)) {
                                    $RawResourceFlags = if ($Row[$ResourceFlagsColumnName] -is [DBNull]) { $null } else { $Row[$ResourceFlagsColumnName] }
                                    $FlagInfo = Convert-DeploymentProjectResourceFlags -Flags $RawResourceFlags
                                    $Object['ProjectResourceFlags'] = $FlagInfo.FlagsValue
                                    $Object['ProjectResourceIsInherited'] = $FlagInfo.IsInherited
                                    $Object['ProjectResourceHasNoAssociation'] = $FlagInfo.HasNoAssociation
                                }

                                $Object['ProjectTypeName'] = 'RichProject'
                                $Object['ResourceValue'] = $ResourceValue
                                $Object['WorkAreaPath'] = $Path
                                $ProjectResourceRows.Add([pscustomobject]$Object)
                            }

                            $null = $ProjectResourceRows | Add-DeploymentRows -Package $Package -WorksheetName 'ProjectResources' -LogEvery 5000 -ReplaceWorksheet
                            "SQL ProjectResources export returned $($ProjectResourceRows.Count) rows"
                            return
                        }
                        return 'SQL ProjectResources query returned no rows.'
                    }
                    catch {
                        return "SQL ProjectResources export failed. $($_.Exception.Message)"
                    }
                }
                Invoke-DeploymentSection -Status $Status -Name 'AccessMembership' -Action {
                    Write-Step "Reading access membership via SQL (dms_grpm + dms_ulsm)..." "INFO"
                    try {
                        $MembershipTable = Get-DeploymentAccessMembershipViaSql
                        if ($MembershipTable -is [System.Data.DataTable] -and $MembershipTable.Rows.Count -gt 0) {
                            $MembershipRows = [System.Collections.Generic.List[object]]::new()
                            foreach ($Row in $MembershipTable.Rows) {
                                $ParentType = if ($Row['ParentType'] -is [DBNull]) { '' } else { [string]$Row['ParentType'] }
                                $ParentName = if ($Row['ParentName'] -is [DBNull]) { '' } else { [string]$Row['ParentName'] }

                                $Object = [ordered]@{}
                                foreach ($Column in $MembershipTable.Columns) {
                                    $ColumnName = $Column.ColumnName
                                    $Value = $Row[$ColumnName]
                                    if ($Value -is [DBNull]) { $Value = $null }
                                    $Object[$ColumnName] = $Value
                                }

                                if ([string]::Equals($ParentType, 'Group', [System.StringComparison]::OrdinalIgnoreCase)) {
                                    $Object['ParentGroup'] = $ParentName
                                    $Object['ParentUserList'] = ''
                                }
                                elseif ([string]::Equals($ParentType, 'UserList', [System.StringComparison]::OrdinalIgnoreCase)) {
                                    $Object['ParentGroup'] = ''
                                    $Object['ParentUserList'] = $ParentName
                                }

                                $MembershipRows.Add([pscustomobject]$Object)
                            }

                            $null = $MembershipRows | Add-DeploymentRows -Package $Package -WorksheetName 'AccessMembership' -LogEvery 5000 -ReplaceWorksheet
                            "SQL AccessMembership export returned $($MembershipRows.Count) rows"
                            return
                        }
                        Write-Step "SQL AccessMembership query returned no rows. Falling back to Get-PWMembers." "WARN"
                    }
                    catch {
                        Write-Step "SQL AccessMembership export failed. Falling back to Get-PWMembers. $($_.Exception.Message)" "WARN"
                    }

                    & {
                        foreach ($Group in (PWPS_DAB\Get-PWGroups)) {
                            PWPS_DAB\Get-PWMembers -Type Group -Name $Group.Name |
                                Select-Object *, @{Name = 'ParentGroup'; Expression = { $Group.Name }}
                        }
                        foreach ($UserList in (PWPS_DAB\Get-PWUserLists)) {
                            PWPS_DAB\Get-PWMembers -Type UserList -Name $UserList.Name |
                                Select-Object *, @{Name = 'ParentUserList'; Expression = { $UserList.Name }}
                        }
                    } | Add-DeploymentRows -Package $Package -WorksheetName 'AccessMembership' -ReplaceWorksheet
                }
                Invoke-DeploymentSection -Status $Status -Name 'AuditTrail90Days' -Action {
                    Write-Step ("Reading up to {0} audit-trail rows for the last 90 days..." -f $AuditTrailMaxRows) "INFO"
                    $AuditTable = Get-DeploymentAuditTrail90DaysViaSql -MaxRows $AuditTrailMaxRows
                    if ($AuditTable -isnot [System.Data.DataTable]) {
                        throw 'Audit trail query did not return a DataTable.'
                    }
                    if ($AuditTable.Rows.Count -eq 0) {
                        return 'No audit-trail rows returned for the last 90 days.'
                    }
                    $null = $AuditTable | Add-DeploymentRows -Package $Package -WorksheetName 'AuditTrail90Days' -LogEvery 10000 -ReplaceWorksheet
                    "AuditTrail90Days export returned $($AuditTable.Rows.Count) rows"
                }
            }
            finally {
                try {
                    PWPS_DAB\Undo-PWLogin -ErrorAction Stop | Out-Null
                }
                catch {
                    $Status.Add([pscustomobject]@{ Section = 'PWPS_DAB logout'; Status = 'Failed'; Detail = $_.Exception.Message })
                }
            }
        }

        $CloudLoggedIn = $false
        try {
            $CloudLoggedIn = (PWPS_Cloud\New-PWLogin -BentleyIMS -DatasourceName $LoginName -NonAdminLogin -ErrorAction Stop) -eq $true
            if (-not $CloudLoggedIn) { throw "PWPS_Cloud could not log into $LoginName." }
        }
        catch {
            $Status.Add([pscustomobject]@{ Section = 'PWPS_Cloud login'; Status = 'Failed'; Detail = $_.Exception.Message })
        }

        if ($CloudLoggedIn) {
            try {
                Invoke-DeploymentSection -Status $Status -Name 'DatasourceSettings' -Action {
                    PWPS_Cloud\Get-PWDatasourceSetting | Add-DeploymentRows -Package $Package -WorksheetName 'DatasourceSettings'
                }
                Invoke-DeploymentSection -Status $Status -Name 'CEL expressions' -Action {
                    & {
                        foreach ($Expression in (PWPS_Cloud\Get-PWCelLibraryExpression)) {
                            [pscustomobject]@{
                                Name = $Expression.Name
                                Description = $Expression.Description
                                Expression = PWPS_Cloud\Get-PWCelLibraryExpression -Name $Expression.Name -Raw
                            }
                        }
                    } | Add-DeploymentRows -Package $Package -WorksheetName 'CELExpressions'
                }
                Invoke-DeploymentSection -Status $Status -Name 'LookupRegistrations' -Action {
                    & {
                        foreach ($Lookup in (PWPS_Cloud\Get-PWLookup)) {
                            PWPS_Cloud\Get-PWLookup -LookupName $Lookup.Name
                        }
                    } | Add-DeploymentRows -Package $Package -WorksheetName 'LookupRegistrations'
                }
                Invoke-DeploymentSection -Status $Status -Name 'Registered lookup data' -Action {
                    foreach ($Lookup in (PWPS_Cloud\Get-PWLookup -StandardLookupTable)) {
                        $LookupName = $Lookup.Name
                        PWPS_Cloud\Get-PWLookupData -LookupName $LookupName |
                            Add-DeploymentRows -Package $Package -WorksheetName "CEL_$LookupName" -Context @{ LookupRegistration = $LookupName }
                    }
                }
            }
            finally {
                try {
                    PWPS_Cloud\Undo-PWLogin -ErrorAction Stop | Out-Null
                }
                catch {
                    $Status.Add([pscustomobject]@{ Section = 'PWPS_Cloud logout'; Status = 'Failed'; Detail = $_.Exception.Message })
                }
            }
        }

        $null = $Status | Add-DeploymentRows -Package $Package -WorksheetName 'ExportStatus' -ReplaceWorksheet
        $Package.Save()
    }
    finally {
        $Package.Dispose()
    }

    $Status
}

#region Export all datasources registered on the selected ProjectWise host
if ($PSVersionTable.PSEdition -ne 'Desktop' -or $PSVersionTable.PSVersion.Major -ne 5 -or $PSVersionTable.PSVersion.Minor -ne 1) {
    throw "This script requires Windows PowerShell 5.1 (powershell.exe). Current host is $($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)."
}

Import-Module -Name ImportExcel, PWPS_DAB, PWPS_Cloud -ErrorAction Stop
$ConfigServerName = ($HostName -split ':', 2)[0]
Write-Step "Reading datasource configuration entries from $ConfigServerName..." "INFO"
$DatasourceConfigEntries = @(PWPS_DAB\Get-PWDSConfigEntry -Server $ConfigServerName -ErrorAction Stop)
if ($DatasourceConfigEntries.Count -eq 0) {
    throw "PWPS_Cloud returned no datasource configuration entries for '$ConfigServerName'."
}

$IndexPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
$OutputDirectory = Split-Path -Path $IndexPath -Parent
$RunName = '{0}-datasources-{1:yyyyMMdd-HHmmssfff}' -f [IO.Path]::GetFileNameWithoutExtension($IndexPath), (Get-Date)
$RunDirectory = Join-Path $OutputDirectory $RunName
$null = New-Item -Path $RunDirectory -ItemType Directory -ErrorAction Stop
$Summary = [System.Collections.Generic.List[object]]::new()

for ($Index = 0; $Index -lt $DatasourceConfigEntries.Count; $Index++) {
    $Entry = $DatasourceConfigEntries[$Index]
    $Name = if ($Entry.Name) { $Entry.Name } else { $Entry.DBID }
    $LoginName = "${ConfigServerName}:$Name"
    $FileName = '{0:D3}-{1}.xlsx' -f ($Index + 1), ($Name -replace '[<>:"/\\|?*\x00-\x1F]', '_')
    $WorkbookPath = Join-Path $RunDirectory $FileName
    $ScratchPath = Join-Path $RunDirectory ('~parts-{0:D3}' -f ($Index + 1))
    $SummaryRow = [pscustomobject]@{
        Datasource = $LoginName
        DBID = $Entry.DBID
        Status = 'Complete'
        FailedSections = ''
        Workbook = ''
    }

    Write-Step ("Datasource {0}/{1} - {2}" -f ($Index + 1), $DatasourceConfigEntries.Count, $LoginName)
    try {
        if ([string]::IsNullOrWhiteSpace($Name)) { throw 'The configuration entry has no datasource name or DBID.' }
        $null = New-Item -Path $ScratchPath -ItemType Directory -ErrorAction Stop
        $Sections = @(Export-DeploymentDatasource -LoginName $LoginName -WorkbookPath $WorkbookPath -ScratchPath $ScratchPath -ServerName $ConfigServerName -ConfigEntry $Entry -FolderPathsOnly:$FolderPathsOnly)
        $SummaryRow.Workbook = Join-Path $RunName $FileName
        $FailedSections = @($Sections | Where-Object Status -eq 'Failed')
        if ($FailedSections.Count) {
            $SummaryRow.Status = 'Partial'
            $SummaryRow.FailedSections = $FailedSections.Section -join ', '
        }
        if ('PWPS_DAB login' -in $FailedSections.Section -and 'PWPS_Cloud login' -in $FailedSections.Section) {
            $SummaryRow.Status = 'Failed'
        }
    }
    catch {
        $SummaryRow.Status = 'Failed'
        $SummaryRow.FailedSections = $_.Exception.Message
        Write-Step "Datasource export failed for $LoginName. $($_.Exception.Message)" "WARN"
    }
    finally {
        if (Test-Path -LiteralPath $ScratchPath) {
            Remove-Item -LiteralPath $ScratchPath -Recurse -Force -ErrorAction SilentlyContinue
        }
        $Summary.Add($SummaryRow)
    }
}

$IndexScratchPath = Join-Path $RunDirectory '~index.xlsx'
$IndexPackage = Open-ExcelPackage -Path $IndexScratchPath -Create -ErrorAction Stop
try {
    $null = $DatasourceConfigEntries | Add-DeploymentRows -Package $IndexPackage -WorksheetName 'DatasourceConfigEntries' -Context @{ QueriedHostName = $ConfigServerName }
    $null = $Summary | Add-DeploymentRows -Package $IndexPackage -WorksheetName 'ExportStatus'
    $IndexPackage.Save()
}
finally {
    $IndexPackage.Dispose()
}
Move-Item -LiteralPath $IndexScratchPath -Destination $IndexPath -Force -ErrorAction Stop
Write-Step "Host index created at $IndexPath" "OK"
if (@($Summary | Where-Object Status -ne 'Complete').Count) {
    Write-Warning 'Some datasource exports were incomplete. See ExportStatus in the host index and in each datasource workbook.'
}
#endregion
