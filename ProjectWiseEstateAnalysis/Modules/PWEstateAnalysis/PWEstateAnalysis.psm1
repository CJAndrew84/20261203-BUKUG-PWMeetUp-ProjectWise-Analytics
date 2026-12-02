Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-PWEAProjectRoot {
    [CmdletBinding()]
    param()

    return (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
}

function Resolve-PWEAPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if ([System.IO.Path]::IsPathRooted($Path)) {
        return $Path
    }

    return (Join-Path (Get-PWEAProjectRoot) $Path)
}

function Test-PWEACloudHostedDatasource {
    [CmdletBinding()]
    param(
        [pscustomobject]$Datasource
    )

    if ($null -eq $Datasource) {
        return $false
    }

    $hostName = [string]$Datasource.HostName
    $fullName = [string]$Datasource.FullName
    return ($hostName -match '-pw\.bentley\.com$' -or $fullName -match '-pw\.bentley\.com')
}

function Get-PWEAObjectPropertyValue {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [psobject]$InputObject,

        [Parameter(Mandatory = $true)]
        [string[]]$Candidates
    )

    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($candidate in $Candidates) {
            if ($InputObject.Contains($candidate) -and $null -ne $InputObject[$candidate] -and -not [string]::IsNullOrWhiteSpace([string]$InputObject[$candidate])) {
                return [string]$InputObject[$candidate]
            }
        }
    }

    foreach ($candidate in $Candidates) {
        foreach ($property in $InputObject.PSObject.Properties) {
            if ($property.Name -ieq $candidate -and $null -ne $property.Value -and -not [string]::IsNullOrWhiteSpace([string]$property.Value)) {
                return [string]$property.Value
            }
        }
    }

    return ''
}

function ConvertTo-PWEAServerList {
    [CmdletBinding()]
    param(
        [string[]]$Server
    )

    $servers = [System.Collections.Generic.List[string]]::new()
    foreach ($entry in @($Server)) {
        if ([string]::IsNullOrWhiteSpace([string]$entry)) {
            continue
        }

        $parts = @([string]$entry -split '[,;]')
        foreach ($part in $parts) {
            $trimmed = [string]$part
            if ([string]::IsNullOrWhiteSpace($trimmed)) {
                continue
            }

            $trimmed = $trimmed.Trim()
            if ($trimmed -notin $servers) {
                $servers.Add($trimmed) | Out-Null
            }
        }
    }

    return @($servers)
}

function Get-PWEAIdentifierTokens {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return @()
    }

    $tokens = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $trimmed = $Value.Trim()
    [void]$tokens.Add($trimmed)

    $firstSpace = $trimmed.Split(' ')[0]
    if (-not [string]::IsNullOrWhiteSpace($firstSpace)) {
        [void]$tokens.Add($firstSpace)
    }

    if ($trimmed -match '\s+:\s+') {
        $left = ($trimmed -split '\s+:\s+')[0].Trim()
        if (-not [string]::IsNullOrWhiteSpace($left)) {
            [void]$tokens.Add($left)
        }
    }

    if ($trimmed -like '*:*') {
        $right = ($trimmed -split ':')[-1].Trim()
        if (-not [string]::IsNullOrWhiteSpace($right)) {
            [void]$tokens.Add($right)

            $rightFirstSpace = $right.Split(' ')[0]
            if (-not [string]::IsNullOrWhiteSpace($rightFirstSpace)) {
                [void]$tokens.Add($rightFirstSpace)
            }
        }
    }

    return @($tokens)
}

function Test-PWEAIdentifierMatch {
    [CmdletBinding()]
    param(
        [string[]]$Candidates,
        [string[]]$Names
    )

    if (-not $Names -or @($Names).Count -eq 0) {
        return $false
    }

    $nameTokens = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($name in @($Names)) {
        foreach ($token in @(Get-PWEAIdentifierTokens -Value ([string]$name))) {
            [void]$nameTokens.Add($token)
        }
    }

    if ($nameTokens.Count -eq 0) {
        return $false
    }

    foreach ($candidate in @($Candidates)) {
        foreach ($candidateToken in @(Get-PWEAIdentifierTokens -Value ([string]$candidate))) {
            if ($nameTokens.Contains($candidateToken)) {
                return $true
            }
        }
    }

    return $false
}

function Write-PWEALog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [ValidateSet('INFO', 'OK', 'WARN', 'ERROR')]
        [string]$Level = 'INFO',

        [string]$LogPath
    )

    $timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $prefix = "[$timestamp][$Level]"
    $line = "$prefix $Message"

    $colour = switch ($Level) {
        'INFO' { 'Cyan' }
        'OK' { 'Green' }
        'WARN' { 'Yellow' }
        'ERROR' { 'Red' }
        default { 'White' }
    }

    Write-Host $line -ForegroundColor $colour

    if (-not [string]::IsNullOrWhiteSpace($LogPath)) {
        $resolvedLogPath = Resolve-PWEAPath -Path $LogPath
        $logDir = Split-Path -Path $resolvedLogPath -Parent
        if (-not (Test-Path -Path $logDir)) {
            New-Item -ItemType Directory -Path $logDir -Force | Out-Null
        }

        $wroteLog = $false
        for ($attempt = 1; $attempt -le 5 -and -not $wroteLog; $attempt++) {
            try {
                Add-Content -Path $resolvedLogPath -Value $line
                $wroteLog = $true
            }
            catch {
                if ($attempt -lt 5 -and $_.Exception.Message -match 'being used by another process') {
                    Start-Sleep -Milliseconds 100
                    continue
                }

                Write-Warning "Failed to append to log file '$resolvedLogPath': $($_.Exception.Message)"
                break
            }
        }
    }
}

function Get-PWEASettings {
    [CmdletBinding()]
    param(
        [string]$SettingsPath = 'Config\\PWCI.Settings.psd1'
    )

    $resolvedPath = Resolve-PWEAPath -Path $SettingsPath
    if (-not (Test-Path -Path $resolvedPath)) {
        throw "Settings file not found: $resolvedPath"
    }

    return (Import-PowerShellDataFile -Path $resolvedPath)
}

function ConvertTo-PWEAPsLiteral {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [object]$Value,

        [int]$Indent = 0
    )

    $pad = (' ' * (4 * $Indent))
    $innerPad = (' ' * (4 * ($Indent + 1)))

    if ($null -eq $Value) {
        return '$null'
    }

    if ($Value -is [string]) {
        return "'" + $Value.Replace("'", "''") + "'"
    }

    if ($Value -is [bool]) {
        if ($Value) { return '$true' }
        return '$false'
    }

    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal]) {
        return $Value.ToString([System.Globalization.CultureInfo]::InvariantCulture)
    }

    if ($Value -is [hashtable] -or $Value -is [System.Collections.IDictionary]) {
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add('@{') | Out-Null
        foreach ($key in $Value.Keys) {
            $literal = ConvertTo-PWEAPsLiteral -Value $Value[$key] -Indent ($Indent + 1)
            $lines.Add($innerPad + [string]$key + ' = ' + $literal) | Out-Null
        }
        $lines.Add("$pad}") | Out-Null
        return ($lines -join "`n")
    }

    if ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [string])) {
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add('@(') | Out-Null
        foreach ($item in $Value) {
            $literal = ConvertTo-PWEAPsLiteral -Value $item -Indent ($Indent + 1)
            $lines.Add($innerPad + $literal) | Out-Null
        }
        $lines.Add("$pad)") | Out-Null
        return ($lines -join "`n")
    }

    return "'" + ([string]$Value).Replace("'", "''") + "'"
}

function Save-PWEASettings {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Settings,

        [string]$SettingsPath = 'Config\\PWCI.Settings.psd1'
    )

    $resolvedPath = Resolve-PWEAPath -Path $SettingsPath
    $directory = Split-Path -Path $resolvedPath -Parent
    if (-not (Test-Path -Path $directory)) {
        New-Item -Path $directory -ItemType Directory -Force | Out-Null
    }

    $content = ConvertTo-PWEAPsLiteral -Value $Settings -Indent 0
    Set-Content -Path $resolvedPath -Value $content -Encoding UTF8
    return $resolvedPath
}

function Merge-PWEADatasources {
    [CmdletBinding()]
    param(
        [object[]]$ExistingDatasources,
        [object[]]$DiscoveredDatasources
    )

    $merged = [System.Collections.Generic.List[hashtable]]::new()
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($existing in @($ExistingDatasources)) {
        if ($null -eq $existing) { continue }
        $row = @{}
        if ($existing -is [System.Collections.IDictionary]) {
            foreach ($key in $existing.Keys) {
                $row[[string]$key] = $existing[$key]
            }
        }
        else {
            foreach ($property in $existing.PSObject.Properties) {
                $row[$property.Name] = $property.Value
            }
        }
        $existingFullName = ''
        if ($row.ContainsKey('FullName')) {
            $existingFullName = [string]$row['FullName']
        }
        if (-not [string]::IsNullOrWhiteSpace($existingFullName)) {
            [void]$seen.Add($existingFullName)
        }
        $merged.Add($row) | Out-Null
    }

    foreach ($discovered in @($DiscoveredDatasources)) {
        if ($null -eq $discovered) { continue }
        $fullName = [string]$discovered.FullName
        if ([string]::IsNullOrWhiteSpace($fullName)) { continue }
        if ($seen.Contains($fullName)) { continue }

        $row = @{}
        if ($discovered -is [System.Collections.IDictionary]) {
            foreach ($key in $discovered.Keys) {
                $row[[string]$key] = $discovered[$key]
            }
        }
        else {
            foreach ($property in $discovered.PSObject.Properties) {
                $row[$property.Name] = $property.Value
            }
        }

        $merged.Add($row) | Out-Null
        [void]$seen.Add($fullName)
    }

    return @($merged)
}

function Get-PWEAAutoDiscoveredDatasources {
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [string[]]$IncludeNames,
        [string[]]$ExcludeNames,
        [object[]]$SeedDatasources,
        [switch]$CloudHosted,
        [switch]$EnableDiscoveredDatasources
    )

    Import-PWEARequiredModules -CloudHosted:$CloudHosted
    $normalizedServers = ConvertTo-PWEAServerList -Server $Server
    $normalizedIncludeNames = ConvertTo-PWEAServerList -Server $IncludeNames
    $normalizedExcludeNames = ConvertTo-PWEAServerList -Server $ExcludeNames

    $dsEntries = @()
    if ($CloudHosted) {
        $hostNames = [System.Collections.Generic.List[string]]::new()
        foreach ($serverName in @($normalizedServers)) {
            if (-not [string]::IsNullOrWhiteSpace([string]$serverName) -and $serverName -notin $hostNames) {
                $hostNames.Add([string]$serverName) | Out-Null
            }
        }
        if ($hostNames.Count -eq 0) {
            foreach ($seed in @($SeedDatasources)) {
                if ($null -eq $seed) { continue }
                $seedHost = [string]$seed.HostName
                if (-not [string]::IsNullOrWhiteSpace($seedHost) -and $seedHost -match '-pw\.bentley\.com$' -and $seedHost -notin $hostNames) {
                    $hostNames.Add($seedHost) | Out-Null
                }
            }
        }

        if ($hostNames.Count -eq 0) {
            throw 'Cloud-hosted datasource discovery requires -DiscoveryServer or a cloud HostName in existing settings.'
        }

        foreach ($hostName in $hostNames) {
            $entriesForHost = @()
            try {
                $entriesForHost = @(Get-PWDatasourceConfigEntry -HostName $hostName)
            }
            catch {
                if ($_.Exception.Message -match 'Administrator privileges') {
                    $entriesForHost = @()
                }
                else {
                    throw
                }
            }

            if ($entriesForHost.Count -eq 0) {
                $cloudDatasources = @()
                try {
                    $cloudDatasources = @(Get-PWDatasource)
                }
                catch {
                    $cloudDatasources = @()
                }

                if ($cloudDatasources.Count -gt 0) {
                    $entriesForHost = @($cloudDatasources | Where-Object {
                            $candidateHost = Get-PWEAObjectPropertyValue -InputObject $_ -Candidates @('HostName', 'Server')
                            $candidateHost -ieq $hostName
                        })
                }

                if ($entriesForHost.Count -eq 0) {
                    $entriesForHost = @($SeedDatasources | Where-Object {
                            $candidateHost = Get-PWEAObjectPropertyValue -InputObject $_ -Candidates @('HostName', 'Server')
                            $candidateHost -ieq $hostName
                        })
                }

                if ($entriesForHost.Count -eq 0) {
                    Write-Warning "Cloud auto-discovery for host '$hostName' returned no datasource entries via Get-PWDatasourceConfigEntry, Get-PWDatasource, or settings fallback."
                    continue
                }
            }

            $dsEntries += $entriesForHost
        }
    }
    else {
        $servers = @($normalizedServers)
        if ($servers.Count -eq 0) {
            $dsEntries = @(Get-PWDSConfigEntry)
        }
        else {
            foreach ($serverName in $servers) {
                $dsEntries += @(Get-PWDSConfigEntry -Server $serverName)
            }
        }
    }

    $results = [System.Collections.Generic.List[hashtable]]::new()
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($ds in @($dsEntries)) {
        if ($null -eq $ds) { continue }

        $name = Get-PWEAObjectPropertyValue -InputObject $ds -Candidates @('Name', 'DatasourceName', 'DBID', 'InternalName')
        $fullName = Get-PWEAObjectPropertyValue -InputObject $ds -Candidates @('FullName', 'DatasourceFullName')
        $internalName = Get-PWEAObjectPropertyValue -InputObject $ds -Candidates @('InternalName', 'DBID', 'DatasourceName')
        $hostName = Get-PWEAObjectPropertyValue -InputObject $ds -Candidates @('HostName', 'Server')

        if ([string]::IsNullOrWhiteSpace($fullName)) {
            if (-not [string]::IsNullOrWhiteSpace($hostName) -and -not [string]::IsNullOrWhiteSpace($internalName)) {
                $fullName = '{0}:{1}' -f $hostName, $internalName
            }
            elseif (-not [string]::IsNullOrWhiteSpace($hostName) -and -not [string]::IsNullOrWhiteSpace($name)) {
                $fullName = '{0}:{1}' -f $hostName, $name
            }
            else {
                $fullName = $name
            }
        }

        if ($normalizedIncludeNames -and $normalizedIncludeNames.Count -gt 0) {
            if (-not (Test-PWEAIdentifierMatch -Candidates @($name, $internalName, $fullName) -Names $normalizedIncludeNames)) {
                continue
            }
        }

        if ($normalizedExcludeNames -and $normalizedExcludeNames.Count -gt 0) {
            if (Test-PWEAIdentifierMatch -Candidates @($name, $internalName, $fullName) -Names $normalizedExcludeNames) {
                continue
            }
        }

        if ($seen.Contains($fullName)) {
            continue
        }

        $results.Add(@{
            Name = $name
            FullName = $fullName
            HostName = $hostName
            InternalName = $internalName
            Enabled = [bool]$EnableDiscoveredDatasources
            NonAdminLogin = $true
        }) | Out-Null

        [void]$seen.Add($fullName)
    }

    if ($CloudHosted -and @($results).Count -eq 0 -and $normalizedIncludeNames -and $normalizedIncludeNames.Count -gt 0) {
        $defaultHost = if (@($normalizedServers).Count -gt 0) { [string]$normalizedServers[0] } else { '' }

        foreach ($includeName in @($normalizedIncludeNames)) {
            if ([string]::IsNullOrWhiteSpace([string]$includeName)) {
                continue
            }

            $includeValue = [string]$includeName
            $resolvedHost = $defaultHost
            $resolvedInternal = $includeValue
            $resolvedName = $includeValue
            $resolvedFullName = $includeValue

            if ($includeValue -match ':') {
                $parts = $includeValue -split ':', 2
                $resolvedHost = $parts[0].Trim()
                $resolvedInternal = $parts[1].Trim()
                $resolvedName = $resolvedInternal
                $resolvedFullName = "$resolvedHost`:$resolvedInternal"
            }
            elseif (-not [string]::IsNullOrWhiteSpace($resolvedHost)) {
                $resolvedFullName = "$resolvedHost`:$resolvedInternal"
            }

            if ($seen.Contains($resolvedFullName)) {
                continue
            }

            $results.Add(@{
                Name = $resolvedName
                FullName = $resolvedFullName
                HostName = $resolvedHost
                InternalName = $resolvedInternal
                Enabled = [bool]$EnableDiscoveredDatasources
                NonAdminLogin = $true
            }) | Out-Null

            [void]$seen.Add($resolvedFullName)
        }

        if (@($results).Count -gt 0) {
            Write-Warning "Cloud discovery returned no datasource metadata; synthesized datasource entries from include list to continue processing."
        }
    }

    return @($results)
}

function Get-PWEAScoringRules {
    [CmdletBinding()]
    param(
        [string]$ScoringRulesPath = 'Config\\PWCI.ScoringRules.psd1'
    )

    $resolvedPath = Resolve-PWEAPath -Path $ScoringRulesPath
    if (-not (Test-Path -Path $resolvedPath)) {
        throw "Scoring rules file not found: $resolvedPath"
    }

    return (Import-PowerShellDataFile -Path $resolvedPath)
}

function Get-PWEAStatePaths {
    [CmdletBinding()]
    param(
        [hashtable]$Settings
    )

    $paths = $Settings.Paths
    return [pscustomobject]@{
        Input = Resolve-PWEAPath -Path $paths.Input
        Staging = Resolve-PWEAPath -Path $paths.Staging
        Output = Resolve-PWEAPath -Path $paths.Output
        Logs = Resolve-PWEAPath -Path $paths.Logs
        Checkpoint = Join-Path (Resolve-PWEAPath -Path $paths.Staging) 'checkpoint.json'
        FailureLog = Join-Path (Resolve-PWEAPath -Path $paths.Staging) 'Failures.csv'
    }
}

function Initialize-PWEAWorkspace {
    [CmdletBinding()]
    param(
        [hashtable]$Settings
    )

    $statePaths = Get-PWEAStatePaths -Settings $Settings
    foreach ($path in @($statePaths.Input, $statePaths.Staging, $statePaths.Output, $statePaths.Logs)) {
        if (-not (Test-Path -Path $path)) {
            New-Item -Path $path -ItemType Directory -Force | Out-Null
        }
    }

    return $statePaths
}

function Import-PWEARequiredModule {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name,

        [switch]$Optional
    )

    $available = @(Get-Module -ListAvailable -Name $Name)
    if ($available.Count -eq 0) {
        if ($Optional) {
            return $false
        }

        throw "Required module '$Name' is not installed."
    }

    if (-not (Get-Module -Name $Name)) {
        $strictModeVersion = $null
        try {
            $strictModeVersion = $PSStrictModeVersion
        }
        catch {
            $strictModeVersion = $null
        }

        Set-StrictMode -Off
        try {
            Import-Module -Name $Name -ErrorAction Stop
        }
        finally {
            if ($null -ne $strictModeVersion) {
                Set-StrictMode -Version $strictModeVersion
            }
        }
    }

    return $true
}

function Import-PWEARequiredModules {
    [CmdletBinding()]
    param(
        [switch]$IncludeImportExcel,
        [switch]$CloudHosted
    )

    if ($null -eq $env:SuppressPSOutput) {
        $env:SuppressPSOutput = ''
    }

    if ($CloudHosted) {
        Import-PWEARequiredModule -Name 'pwps_cloud' | Out-Null
    }
    else {
        Import-PWEARequiredModule -Name 'pwps_dab' | Out-Null
    }

    if ($IncludeImportExcel) {
        Import-PWEARequiredModule -Name 'ImportExcel' -Optional | Out-Null
    }
}

function Assert-PWEASelectQuery {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Query
    )

    $trimmed = $Query.Trim()
    if ([string]::IsNullOrWhiteSpace($trimmed)) {
        throw 'SQL query cannot be empty.'
    }

    if ($trimmed -notmatch '^(SELECT|WITH)\b') {
        throw 'Only SELECT statements are permitted.'
    }

    if ($trimmed -match '\b(INSERT|UPDATE|DELETE|MERGE|DROP|ALTER|TRUNCATE|EXEC|EXECUTE|CREATE)\b') {
        throw 'Disallowed SQL operation detected. Only read-only SELECT statements are allowed.'
    }
}

function Invoke-PWEASelectQuery {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Query
    )

    Assert-PWEASelectQuery -Query $Query
    return (Select-PWSQLDataTable -SQLSelectStatement $Query)
}

function ConvertTo-PWEAQueryRows {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [object]$QueryResult
    )

    if ($null -eq $QueryResult) {
        return @()
    }

    if ($QueryResult.PSObject.Properties['Rows'] -and $null -ne $QueryResult.Rows) {
        return @($QueryResult.Rows)
    }

    if ($QueryResult.PSObject.Properties['Tables'] -and $null -ne $QueryResult.Tables -and $QueryResult.Tables.Count -gt 0) {
        $firstTable = $QueryResult.Tables[0]
        if ($firstTable -and $firstTable.PSObject.Properties['Rows']) {
            return @($firstTable.Rows)
        }
    }

    if ($QueryResult -is [System.Collections.IEnumerable] -and -not ($QueryResult -is [string])) {
        return @($QueryResult)
    }

    return @($QueryResult)
}

function Open-PWEADatasourceSession {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Datasource,

        [Parameter(Mandatory = $true)]
        [scriptblock]$ScriptBlock
    )

    $isCloudHosted = Test-PWEACloudHostedDatasource -Datasource $Datasource
    Import-PWEARequiredModules -CloudHosted:$isCloudHosted

    $loginSplat = @{
        DatasourceName = $Datasource.FullName
        ErrorAction = 'Stop'
        WarningAction = 'SilentlyContinue'
    }

    $loginCommand = Get-Command -Name New-PWLogin -ErrorAction Stop
    if ($loginCommand.Parameters.ContainsKey('DoNotCreateWorkingDirectory')) {
        $loginSplat.DoNotCreateWorkingDirectory = $true
    }

    if ($Datasource.PSObject.Properties['HostName'] -and [string]$Datasource.HostName -match '-pw\.bentley\.com$') {
        $loginSplat.BentleyIMS = $true
    }

    if ($Datasource.PSObject.Properties['NonAdminLogin'] -and $Datasource.NonAdminLogin) {
        if ($loginCommand.Parameters.ContainsKey('NonAdminLogin')) {
            $loginSplat.NonAdminLogin = $true
        }
    }

    try {
        New-PWLogin @loginSplat | Out-Null
        & $ScriptBlock
    }
    finally {
        if (Get-Command -Name Undo-PWLogin -ErrorAction SilentlyContinue) {
            Undo-PWLogin -ErrorAction SilentlyContinue | Out-Null
        }
    }
}

function ConvertTo-PWEACsvValue {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [object]$Value
    )

    if ($null -eq $Value) {
        return ''
    }

    $text = [string]$Value
    $escaped = $text.Replace('"', '""')
    return '"' + $escaped + '"'
}

function Write-PWEACsvRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Rows,

        [string[]]$Columns
    )

    if ($Rows.Count -eq 0) {
        return
    }

    $resolvedPath = Resolve-PWEAPath -Path $Path
    $directory = Split-Path -Path $resolvedPath -Parent
    if (-not (Test-Path -Path $directory)) {
        New-Item -Path $directory -ItemType Directory -Force | Out-Null
    }

    if (-not $Columns -or $Columns.Count -eq 0) {
        $Columns = @($Rows[0].PSObject.Properties.Name)
    }

    $writeHeader = -not (Test-Path -Path $resolvedPath)
    $writer = New-Object System.IO.StreamWriter($resolvedPath, $true, [System.Text.Encoding]::UTF8)
    try {
        if ($writeHeader) {
            $writer.WriteLine(($Columns | ForEach-Object { ConvertTo-PWEACsvValue -Value $_ }) -join ',')
        }

        foreach ($row in $Rows) {
            $line = ($Columns | ForEach-Object {
                $columnName = $_
                $value = $null
                if ($row.PSObject.Properties[$columnName]) {
                    $value = $row.$columnName
                }
                ConvertTo-PWEACsvValue -Value $value
            }) -join ','
            $writer.WriteLine($line)
        }
    }
    finally {
        $writer.Dispose()
    }
}

function ConvertTo-PWEAHashtable {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [object]$Value
    )

    if ($null -eq $Value) {
        return $null
    }

    if ($Value -is [System.Collections.IDictionary]) {
        $table = @{}
        foreach ($key in $Value.Keys) {
            $table[[string]$key] = ConvertTo-PWEAHashtable -Value $Value[$key]
        }
        return $table
    }

    if ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [string])) {
        $items = @()
        foreach ($item in $Value) {
            $items += ,(ConvertTo-PWEAHashtable -Value $item)
        }
        return $items
    }

    if ($Value -is [pscustomobject] -or ($Value -is [psobject] -and -not ($Value -is [string]))) {
        $properties = @($Value.PSObject.Properties)
        $table = @{}
        foreach ($property in $properties) {
            $table[$property.Name] = ConvertTo-PWEAHashtable -Value $property.Value
        }
        return $table
    }

    return $Value
}

function Get-PWEACheckpoint {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$CheckpointPath
    )

    $resolvedPath = Resolve-PWEAPath -Path $CheckpointPath
    if (-not (Test-Path -Path $resolvedPath)) {
        return @{ Datasources = @{}; Global = @{} }
    }

    $raw = Get-Content -Path $resolvedPath -Raw
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return @{ Datasources = @{}; Global = @{} }
    }

    $convertFromJsonCommand = Get-Command -Name ConvertFrom-Json -ErrorAction Stop
    $supportsAsHashtable = $convertFromJsonCommand.Parameters.ContainsKey('AsHashtable')

    if ($supportsAsHashtable) {
        $parsed = ConvertFrom-Json -InputObject $raw -AsHashtable
    }
    else {
        $parsedObject = ConvertFrom-Json -InputObject $raw
        $parsed = ConvertTo-PWEAHashtable -Value $parsedObject
    }

    if ($null -eq $parsed -or -not ($parsed -is [hashtable])) {
        $parsed = @{}
    }

    if (-not $parsed.ContainsKey('Datasources')) {
        $parsed.Datasources = @{}
    }
    if (-not $parsed.ContainsKey('Global')) {
        $parsed.Global = @{}
    }
    return $parsed
}

function Save-PWEACheckpoint {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$CheckpointPath,

        [Parameter(Mandatory = $true)]
        [hashtable]$Checkpoint
    )

    $resolvedPath = Resolve-PWEAPath -Path $CheckpointPath
    $directory = Split-Path -Path $resolvedPath -Parent
    if (-not (Test-Path -Path $directory)) {
        New-Item -Path $directory -ItemType Directory -Force | Out-Null
    }

    $json = ConvertTo-Json -InputObject $Checkpoint -Depth 12

    $lastError = $null
    for ($attempt = 1; $attempt -le 5; $attempt++) {
        try {
            Set-Content -Path $resolvedPath -Value $json -Encoding UTF8
            return
        }
        catch {
            $lastError = $_
            if ($attempt -lt 5 -and $_.Exception.Message -match 'being used by another process') {
                Start-Sleep -Milliseconds 250
                continue
            }
            throw
        }
    }

    if ($null -ne $lastError) {
        throw $lastError
    }
}

function Set-PWEACheckpointStep {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Checkpoint,

        [string]$DatasourceName,

        [Parameter(Mandatory = $true)]
        [string]$Step,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Completed', 'Failed', 'Skipped', 'Started')]
        [string]$Status,

        [string]$ErrorMessage
    )

    if ([string]::IsNullOrWhiteSpace($DatasourceName)) {
        if (-not $Checkpoint.Global.ContainsKey($Step)) {
            $Checkpoint.Global[$Step] = @{}
        }
        $Checkpoint.Global[$Step] = @{
            Status = $Status
            UpdatedUtc = (Get-Date).ToUniversalTime().ToString('o')
            Error = $ErrorMessage
        }
        return
    }

    if (-not $Checkpoint.Datasources.ContainsKey($DatasourceName)) {
        $Checkpoint.Datasources[$DatasourceName] = @{}
    }

    $Checkpoint.Datasources[$DatasourceName][$Step] = @{
        Status = $Status
        UpdatedUtc = (Get-Date).ToUniversalTime().ToString('o')
        Error = $ErrorMessage
    }
}

function Test-PWEAStepCompleted {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Checkpoint,

        [string]$DatasourceName,

        [Parameter(Mandatory = $true)]
        [string]$Step
    )

    if ([string]::IsNullOrWhiteSpace($DatasourceName)) {
        if ($Checkpoint.Global.ContainsKey($Step)) {
            return ($Checkpoint.Global[$Step].Status -eq 'Completed')
        }
        return $false
    }

    if (-not $Checkpoint.Datasources.ContainsKey($DatasourceName)) {
        return $false
    }

    if (-not $Checkpoint.Datasources[$DatasourceName].ContainsKey($Step)) {
        return $false
    }

    return ($Checkpoint.Datasources[$DatasourceName][$Step].Status -eq 'Completed')
}

function Add-PWEAFailureRecord {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FailureLogPath,

        [string]$DatasourceName,

        [Parameter(Mandatory = $true)]
        [string]$Step,

        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    $row = [pscustomobject]@{
        TimestampUtc = (Get-Date).ToUniversalTime().ToString('o')
        Datasource = $DatasourceName
        Step = $Step
        Message = $Message
    }

    for ($attempt = 1; $attempt -le 5; $attempt++) {
        try {
            Write-PWEACsvRows -Path $FailureLogPath -Rows @($row) -Columns @('TimestampUtc', 'Datasource', 'Step', 'Message')
            return
        }
        catch {
            if ($attempt -lt 5 -and $_.Exception.Message -match 'being used by another process') {
                Start-Sleep -Milliseconds 150
                continue
            }

            Write-Warning "Failed to write failure record for step '$Step' datasource '$DatasourceName': $($_.Exception.Message)"
            return
        }
    }
}

function Get-PWEAFieldValue {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [psobject]$Row,

        [Parameter(Mandatory = $true)]
        [string[]]$Candidates
    )

    foreach ($candidate in $Candidates) {
        foreach ($property in $Row.PSObject.Properties) {
            if ($property.Name -ieq $candidate -and $null -ne $property.Value -and -not [string]::IsNullOrWhiteSpace([string]$property.Value)) {
                return [string]$property.Value
            }
        }
    }

    return ''
}

function ConvertTo-PWEARecordObject {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [object]$Record
    )

    if ($null -eq $Record) {
        return $null
    }

    if ($Record -is [System.Data.DataRow]) {
        $item = [ordered]@{}
        foreach ($column in $Record.Table.Columns) {
            $value = $Record[$column.ColumnName]
            if ($value -is [DBNull]) { $value = $null }
            $item[$column.ColumnName] = $value
        }
        return [pscustomobject]$item
    }

    return $Record
}

function Import-PWEnvironmentConfiguration {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$DatasourceName,

        [pscustomobject]$Datasource,

        [Parameter(Mandatory = $true)]
        [string]$InputFolder,

        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [string]$LogPath
    )

    $resolvedInput = Resolve-PWEAPath -Path $InputFolder
    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    if (-not (Test-Path -Path $resolvedStaging)) {
        New-Item -Path $resolvedStaging -ItemType Directory -Force | Out-Null
    }

    $rowsImported = 0
    $sectionsProcessed = 0

    $configRowsPath = Join-Path $resolvedStaging 'ConfigurationRows.csv'
    $envExtractPath = Join-Path $resolvedStaging 'EnvironmentsExtract.csv'
    $attrExtractPath = Join-Path $resolvedStaging 'EnvironmentAttributesExtract.csv'

    if ($null -eq $Datasource) {
        $hostName = ''
        if ($DatasourceName -like '*:*') {
            $hostName = ($DatasourceName -split ':', 2)[0]
        }

        $Datasource = [pscustomobject]@{
            Name = $DatasourceName
            FullName = $DatasourceName
            HostName = $hostName
            NonAdminLogin = $true
        }
    }

    Write-PWEALog -Message "Collecting datasource configuration directly from ProjectWise SQL for '$DatasourceName'." -Level INFO -LogPath $LogPath

    $querySections = @(
        [pscustomobject]@{
            Name = 'Environments'
            Query = @"
SELECT
    e.o_envname AS Name,
    e.o_envdesc AS Description,
    t.o_tabname AS TableName,
    e.o_autocreate AS AutoCreateRecords
FROM dms_env AS e
LEFT JOIN dms_tabs AS t ON t.o_tabno = e.o_tabno
"@
            BuildEnvironmentExtract = $true
            BuildAttributeExtract = $false
        },
        [pscustomobject]@{
            Name = 'EnvironmentAttributes'
            Query = @"
SELECT
    e.o_envname AS EnvironmentName,
    e.o_envdesc AS EnvironmentDescription,
    t.o_tabname AS EnvironmentTableName,
    c.COLUMN_NAME AS ColumnName,
    c.DATA_TYPE AS DataType,
    c.CHARACTER_MAXIMUM_LENGTH AS Length,
    c.NUMERIC_SCALE AS Scale,
    c.ORDINAL_POSITION AS OrdinalPosition
FROM dms_env AS e
LEFT JOIN dms_tabs AS t ON t.o_tabno = e.o_tabno
LEFT JOIN INFORMATION_SCHEMA.COLUMNS AS c ON c.TABLE_NAME = t.o_tabname
WHERE t.o_tabname IS NOT NULL
"@
            BuildEnvironmentExtract = $false
            BuildAttributeExtract = $true
        },
        [pscustomobject]@{ Name = 'Workflows'; Query = 'SELECT * FROM dms_work'; BuildEnvironmentExtract = $false; BuildAttributeExtract = $false },
        [pscustomobject]@{ Name = 'States'; Query = 'SELECT * FROM dms_stat'; BuildEnvironmentExtract = $false; BuildAttributeExtract = $false },
        [pscustomobject]@{ Name = 'Views'; Query = 'SELECT * FROM dms_view'; BuildEnvironmentExtract = $false; BuildAttributeExtract = $false },
        [pscustomobject]@{ Name = 'Folders'; Query = 'SELECT * FROM dms_proj'; BuildEnvironmentExtract = $false; BuildAttributeExtract = $false },
        [pscustomobject]@{ Name = 'AccessControl'; Query = 'SELECT * FROM dms_acce'; BuildEnvironmentExtract = $false; BuildAttributeExtract = $false },
        [pscustomobject]@{ Name = 'ProjectResources'; Query = 'SELECT * FROM dms_projectresources'; BuildEnvironmentExtract = $false; BuildAttributeExtract = $false },
        [pscustomobject]@{ Name = 'UserLists'; Query = 'SELECT * FROM dms_ulst'; BuildEnvironmentExtract = $false; BuildAttributeExtract = $false }
    )

    Open-PWEADatasourceSession -Datasource $Datasource -ScriptBlock {
        foreach ($section in $querySections) {
            try {
                $data = Invoke-PWEASelectQuery -Query $section.Query
                $rows = @(ConvertTo-PWEAQueryRows -QueryResult $data)
                $rowIndex = 0

                foreach ($rawRow in $rows) {
                    $row = ConvertTo-PWEARecordObject -Record $rawRow
                    $rowIndex++

                    $configRow = [pscustomobject]@{
                        Datasource = $DatasourceName
                        SourceFile = 'ProjectWise SQL'
                        SourceType = 'SQL'
                        SheetName = $section.Name
                        RowNumber = $rowIndex
                        PayloadJson = (ConvertTo-Json -InputObject $row -Depth 12 -Compress)
                    }
                    Write-PWEACsvRows -Path $configRowsPath -Rows @($configRow) -Columns @('Datasource', 'SourceFile', 'SourceType', 'SheetName', 'RowNumber', 'PayloadJson')
                    $rowsImported++

                    if ($section.BuildEnvironmentExtract) {
                        $envRow = [pscustomobject]@{
                            Datasource = $DatasourceName
                            EnvironmentName = Get-PWEAFieldValue -Row $row -Candidates @('Environment', 'EnvironmentName', 'Name', 'o_name', 'o_envname')
                            EnvironmentTableName = Get-PWEAFieldValue -Row $row -Candidates @('EnvironmentTableName', 'TableName', 'PhysicalTableName', 'o_tblname', 'o_tabname')
                            RawJson = (ConvertTo-Json -InputObject $row -Depth 12 -Compress)
                        }
                        if (-not [string]::IsNullOrWhiteSpace($envRow.EnvironmentName) -or -not [string]::IsNullOrWhiteSpace($envRow.EnvironmentTableName)) {
                            Write-PWEACsvRows -Path $envExtractPath -Rows @($envRow) -Columns @('Datasource', 'EnvironmentName', 'EnvironmentTableName', 'RawJson')
                        }
                    }

                    if ($section.BuildAttributeExtract) {
                        $attrRow = [pscustomobject]@{
                            Datasource = $DatasourceName
                            EnvironmentName = Get-PWEAFieldValue -Row $row -Candidates @('Environment', 'EnvironmentName', 'EnvName', 'o_envname')
                            AttributeName = Get-PWEAFieldValue -Row $row -Candidates @('Attribute', 'AttributeName', 'DisplayName', 'Caption', 'o_name')
                            PhysicalColumnName = Get-PWEAFieldValue -Row $row -Candidates @('ColumnName', 'PhysicalColumnName', 'DBColumn', 'o_colname', 'COLUMN_NAME')
                            AttributeType = Get-PWEAFieldValue -Row $row -Candidates @('Type', 'AttributeType', 'DataType', 'o_type', 'DATA_TYPE')
                            RawJson = (ConvertTo-Json -InputObject $row -Depth 12 -Compress)
                        }
                        if (-not [string]::IsNullOrWhiteSpace($attrRow.EnvironmentName) -and -not [string]::IsNullOrWhiteSpace($attrRow.PhysicalColumnName)) {
                            Write-PWEACsvRows -Path $attrExtractPath -Rows @($attrRow) -Columns @('Datasource', 'EnvironmentName', 'AttributeName', 'PhysicalColumnName', 'AttributeType', 'RawJson')
                        }
                    }
                }

                $sectionsProcessed++
                Write-PWEALog -Message "Collected $rowIndex row(s) from SQL section '$($section.Name)' for '$DatasourceName'." -Level INFO -LogPath $LogPath
            }
            catch {
                Write-PWEALog -Message "SQL section '$($section.Name)' failed for '$DatasourceName': $($_.Exception.Message)" -Level WARN -LogPath $LogPath
            }
        }
    }

    Write-PWEALog -Message "Imported configuration rows for datasource '$DatasourceName': $rowsImported row(s) from $sectionsProcessed SQL section(s)." -Level OK -LogPath $LogPath

    return [pscustomobject]@{
        Datasource = $DatasourceName
        FilesProcessed = $sectionsProcessed
        RowsImported = $rowsImported
    }
}

function Get-PWEnvironmentUtilisation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Datasource,

        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [int]$QueryWindowDays = 180,

        [string]$LogPath
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $outputPath = Join-Path $resolvedStaging 'EnvironmentUtilisation.csv'
    $evidencePath = Join-Path $resolvedStaging 'EnvironmentUtilisationEvidence.csv'

    $utilisationRows = @()

    Open-PWEADatasourceSession -Datasource $Datasource -ScriptBlock {
        $query = @"
SELECT
    env.o_name AS EnvironmentName,
    env.o_tblname AS EnvironmentTableName,
    COUNT_BIG(*) AS DocumentCount,
    SUM(CASE WHEN doc.o_dmsdate >= DATEADD(day, -$QueryWindowDays, GETDATE()) THEN 1 ELSE 0 END) AS DocumentsInWindow,
    MAX(doc.o_dmsdate) AS LastDocumentDate
FROM dms_doc AS doc
LEFT JOIN dms_env AS env ON doc.o_envno = env.o_envno
GROUP BY env.o_name, env.o_tblname
"@
        $data = Invoke-PWEASelectQuery -Query $query

        foreach ($row in (ConvertTo-PWEAQueryRows -QueryResult $data)) {
            $utilisationRows += [pscustomobject]@{
                Datasource = $Datasource.Name
                EnvironmentName = [string]$row.EnvironmentName
                EnvironmentTableName = [string]$row.EnvironmentTableName
                DocumentCount = [int64]$row.DocumentCount
                DocumentsInWindow = [int64]$row.DocumentsInWindow
                LastDocumentDate = [string]$row.LastDocumentDate
            }
        }

        $evidenceRow = [pscustomobject]@{
            Datasource = $Datasource.Name
            ExtractedUtc = (Get-Date).ToUniversalTime().ToString('o')
            QueryWindowDays = $QueryWindowDays
            QueryText = $query.Trim()
        }
        Write-PWEACsvRows -Path $evidencePath -Rows @($evidenceRow) -Columns @('Datasource', 'ExtractedUtc', 'QueryWindowDays', 'QueryText')
    }

    if ($utilisationRows.Count -gt 0) {
        Write-PWEACsvRows -Path $outputPath -Rows $utilisationRows -Columns @('Datasource', 'EnvironmentName', 'EnvironmentTableName', 'DocumentCount', 'DocumentsInWindow', 'LastDocumentDate')
    }
    Write-PWEALog -Message "Environment utilisation captured for datasource '$($Datasource.Name)': $($utilisationRows.Count) row(s)." -Level OK -LogPath $LogPath

    return $utilisationRows
}

function Get-PWEnvironmentComplexity {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [string]$LogPath
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $attrPath = Join-Path $resolvedStaging 'EnvironmentAttributesExtract.csv'
    $utilPath = Join-Path $resolvedStaging 'EnvironmentUtilisation.csv'
    $outPath = Join-Path $resolvedStaging 'EnvironmentComplexity.csv'

    if (-not (Test-Path -Path $attrPath)) {
        Write-PWEALog -Message 'Environment attributes extract is missing; complexity analysis cannot run.' -Level WARN -LogPath $LogPath
        return @()
    }

    $attrs = @(Import-Csv -Path $attrPath)
    $util = @()
    if (Test-Path -Path $utilPath) {
        $util = @(Import-Csv -Path $utilPath)
    }

    $resultRows = @()
    $groups = $attrs | Group-Object Datasource, EnvironmentName
    foreach ($group in $groups) {
        $first = $group.Group | Select-Object -First 1
        $distinctColumns = @($group.Group | Where-Object { -not [string]::IsNullOrWhiteSpace($_.PhysicalColumnName) } | Select-Object -ExpandProperty PhysicalColumnName -Unique)
        $matchingUtil = @($util | Where-Object {
            $_.Datasource -eq $first.Datasource -and $_.EnvironmentName -eq $first.EnvironmentName
        } | Select-Object -First 1)

        $documentsInWindow = 0
        if ($matchingUtil.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($matchingUtil[0].DocumentsInWindow)) {
            $documentsInWindow = [int64]$matchingUtil[0].DocumentsInWindow
        }

        $resultRows += [pscustomobject]@{
            Datasource = $first.Datasource
            EnvironmentName = $first.EnvironmentName
            AttributeCount = $group.Count
            DistinctPhysicalColumnCount = $distinctColumns.Count
            DocumentsInWindow = $documentsInWindow
            ComplexityIndex = [math]::Round(($group.Count + ($distinctColumns.Count * 0.5)), 2)
        }
    }

    Write-PWEACsvRows -Path $outPath -Rows $resultRows -Columns @('Datasource', 'EnvironmentName', 'AttributeCount', 'DistinctPhysicalColumnCount', 'DocumentsInWindow', 'ComplexityIndex')
    Write-PWEALog -Message "Complexity analysis completed: $($resultRows.Count) environment row(s)." -Level OK -LogPath $LogPath

    return $resultRows
}

function Resolve-PWEADependencyTokens {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string]$Text,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$KnownAttributeNames,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$KnownColumnNames
    )

    $tokens = [System.Collections.Generic.List[pscustomobject]]::new()
    if ([string]::IsNullOrWhiteSpace($Text)) {
        return @()
    }

    $nameSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $columnSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($item in $KnownAttributeNames) {
        if (-not [string]::IsNullOrWhiteSpace($item)) { [void]$nameSet.Add($item) }
    }
    foreach ($item in $KnownColumnNames) {
        if (-not [string]::IsNullOrWhiteSpace($item)) { [void]$columnSet.Add($item) }
    }

    $tokenHits = [regex]::Matches($Text, '[A-Za-z_][A-Za-z0-9_]{1,127}')
    foreach ($tokenHit in $tokenHits) {
        $value = [string]$tokenHit.Value
        if ($nameSet.Contains($value)) {
            $tokens.Add([pscustomobject]@{ Reference = $value; ReferenceType = 'AttributeName' }) | Out-Null
            continue
        }
        if ($columnSet.Contains($value)) {
            $tokens.Add([pscustomobject]@{ Reference = $value; ReferenceType = 'PhysicalColumnName' }) | Out-Null
        }
    }

    if ($tokens.Count -eq 0) {
        return @()
    }

    return @($tokens | Sort-Object Reference, ReferenceType -Unique)
}

function Get-PWAttributeDependencies {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [string]$LogPath
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $configPath = Join-Path $resolvedStaging 'ConfigurationRows.csv'
    $attrPath = Join-Path $resolvedStaging 'EnvironmentAttributesExtract.csv'
    $outPath = Join-Path $resolvedStaging 'AttributeDependencies.csv'

    if (-not (Test-Path -Path $configPath) -or -not (Test-Path -Path $attrPath)) {
        Write-PWEALog -Message 'Configuration rows or attribute extract missing; dependency analysis skipped.' -Level WARN -LogPath $LogPath
        return @()
    }

    $configRows = @(Import-Csv -Path $configPath)
    $attrs = @(Import-Csv -Path $attrPath)
    $knownAttributeNames = @($attrs | Select-Object -ExpandProperty AttributeName -Unique | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    $knownColumnNames = @($attrs | Select-Object -ExpandProperty PhysicalColumnName -Unique | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })

    $resultRows = @()
    foreach ($row in $configRows) {
        $sourceText = [string]$row.PayloadJson
        $tokens = Resolve-PWEADependencyTokens -Text $sourceText -KnownAttributeNames $knownAttributeNames -KnownColumnNames $knownColumnNames
        foreach ($token in $tokens) {
            $resultRows += [pscustomobject]@{
                Datasource = $row.Datasource
                SourceFile = $row.SourceFile
                SheetName = $row.SheetName
                RowNumber = $row.RowNumber
                Reference = $token.Reference
                ReferenceType = $token.ReferenceType
                SourceExpression = $sourceText
            }
        }
    }

    if ($resultRows.Count -gt 0) {
        Write-PWEACsvRows -Path $outPath -Rows $resultRows -Columns @('Datasource', 'SourceFile', 'SheetName', 'RowNumber', 'Reference', 'ReferenceType', 'SourceExpression')
    }
    Write-PWEALog -Message "Dependency analysis completed: $($resultRows.Count) dependency reference(s)." -Level OK -LogPath $LogPath

    return $resultRows
}

function Get-PWRevisionIntelligence {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Datasource,

        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [string]$LogPath
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $outPath = Join-Path $resolvedStaging 'RevisionIntelligence.csv'
    $rows = @()

    Open-PWEADatasourceSession -Datasource $Datasource -ScriptBlock {
        $query = @"
SELECT
    env.o_name AS EnvironmentName,
    env.o_tblname AS EnvironmentTableName,
    COUNT_BIG(*) AS VersionRows,
    COUNT(DISTINCT doc.o_masterguid) AS DistinctMasterDocuments,
    SUM(CASE WHEN doc.o_dmsstatus = 'FR' THEN 1 ELSE 0 END) AS FreeStatusRows,
    SUM(CASE WHEN doc.o_dmsstatus = 'CO' THEN 1 ELSE 0 END) AS CheckedOutRows
FROM dms_doc AS doc
LEFT JOIN dms_env AS env ON doc.o_envno = env.o_envno
GROUP BY env.o_name, env.o_tblname
"@

        $data = Invoke-PWEASelectQuery -Query $query
        foreach ($row in (ConvertTo-PWEAQueryRows -QueryResult $data)) {
            $rows += [pscustomobject]@{
                Datasource = $Datasource.Name
                EnvironmentName = [string]$row.EnvironmentName
                EnvironmentTableName = [string]$row.EnvironmentTableName
                VersionRows = [int64]$row.VersionRows
                DistinctMasterDocuments = [int64]$row.DistinctMasterDocuments
                FreeStatusRows = [int64]$row.FreeStatusRows
                CheckedOutRows = [int64]$row.CheckedOutRows
            }
        }
    }

    if ($rows.Count -gt 0) {
        Write-PWEACsvRows -Path $outPath -Rows $rows -Columns @('Datasource', 'EnvironmentName', 'EnvironmentTableName', 'VersionRows', 'DistinctMasterDocuments', 'FreeStatusRows', 'CheckedOutRows')
    }
    Write-PWEALog -Message "Revision intelligence captured for datasource '$($Datasource.Name)': $($rows.Count) row(s)." -Level OK -LogPath $LogPath

    return $rows
}

function Get-PWEnvironmentDuplicates {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [string]$LogPath
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $attrPath = Join-Path $resolvedStaging 'EnvironmentAttributesExtract.csv'
    $outPath = Join-Path $resolvedStaging 'EnvironmentDuplicates.csv'

    if (-not (Test-Path -Path $attrPath)) {
        Write-PWEALog -Message 'EnvironmentAttributesExtract.csv not found; duplicate analysis skipped.' -Level WARN -LogPath $LogPath
        return @()
    }

    $attrs = @(Import-Csv -Path $attrPath)

    $fingerprintRows = @()
    $groups = $attrs | Group-Object Datasource, EnvironmentName
    foreach ($group in $groups) {
        $first = $group.Group | Select-Object -First 1
        $columns = @($group.Group | Where-Object { -not [string]::IsNullOrWhiteSpace($_.PhysicalColumnName) } | Select-Object -ExpandProperty PhysicalColumnName -Unique | Sort-Object)
        $fingerprint = ($columns -join '|')

        $fingerprintRows += [pscustomobject]@{
            Datasource = $first.Datasource
            EnvironmentName = $first.EnvironmentName
            Fingerprint = $fingerprint
            ColumnCount = $columns.Count
        }
    }

    $resultRows = @()
    $dupGroups = $fingerprintRows | Group-Object Fingerprint | Where-Object { $_.Count -gt 1 -and -not [string]::IsNullOrWhiteSpace($_.Name) }
    foreach ($dupGroup in $dupGroups) {
        foreach ($row in $dupGroup.Group) {
            $resultRows += [pscustomobject]@{
                Datasource = $row.Datasource
                EnvironmentName = $row.EnvironmentName
                DuplicateGroupSize = $dupGroup.Count
                Fingerprint = $row.Fingerprint
                ColumnCount = $row.ColumnCount
            }
        }
    }

    Write-PWEACsvRows -Path $outPath -Rows $resultRows -Columns @('Datasource', 'EnvironmentName', 'DuplicateGroupSize', 'Fingerprint', 'ColumnCount')
    Write-PWEALog -Message "Duplicate analysis completed: $($resultRows.Count) environment(s) in duplicate groups." -Level OK -LogPath $LogPath

    return $resultRows
}

function Get-PWMatureEnvironmentComparison {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [string[]]$MatureEnvironmentNames,

        [string]$LogPath
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $complexityPath = Join-Path $resolvedStaging 'EnvironmentComplexity.csv'
    $outPath = Join-Path $resolvedStaging 'MatureEnvironmentComparison.csv'

    if (-not (Test-Path -Path $complexityPath)) {
        Write-PWEALog -Message 'EnvironmentComplexity.csv not found; maturity comparison skipped.' -Level WARN -LogPath $LogPath
        return @()
    }

    $rows = @(Import-Csv -Path $complexityPath)
    $matureRows = @($rows | Where-Object { $_.EnvironmentName -in $MatureEnvironmentNames })
    if ($matureRows.Count -eq 0) {
        Write-PWEALog -Message 'No mature environments found in complexity data; maturity comparison will be marked as review required.' -Level WARN -LogPath $LogPath
    }

    $baselineComplexity = 0.0
    $baselineAttributes = 0.0
    if ($matureRows.Count -gt 0) {
        $baselineComplexity = (($matureRows | Measure-Object -Property ComplexityIndex -Average).Average)
        $baselineAttributes = (($matureRows | Measure-Object -Property AttributeCount -Average).Average)
    }

    $resultRows = @()
    foreach ($row in $rows) {
        $complexity = [double]$row.ComplexityIndex
        $attributes = [double]$row.AttributeCount

        $complexityGapPercent = 0.0
        if ($baselineComplexity -gt 0) {
            $complexityGapPercent = [math]::Round((($complexity - $baselineComplexity) / $baselineComplexity) * 100.0, 2)
        }

        $attributeGapPercent = 0.0
        if ($baselineAttributes -gt 0) {
            $attributeGapPercent = [math]::Round((($attributes - $baselineAttributes) / $baselineAttributes) * 100.0, 2)
        }

        $resultRows += [pscustomobject]@{
            Datasource = $row.Datasource
            EnvironmentName = $row.EnvironmentName
            BaselineComplexityIndex = [math]::Round($baselineComplexity, 2)
            BaselineAttributeCount = [math]::Round($baselineAttributes, 2)
            ComplexityIndex = [math]::Round($complexity, 2)
            AttributeCount = [int]$row.AttributeCount
            ComplexityGapPercent = $complexityGapPercent
            AttributeGapPercent = $attributeGapPercent
            BaselineState = if ($matureRows.Count -eq 0) { 'NoMatureBaselineConfigured' } else { 'Compared' }
        }
    }

    Write-PWEACsvRows -Path $outPath -Rows $resultRows -Columns @('Datasource', 'EnvironmentName', 'BaselineComplexityIndex', 'BaselineAttributeCount', 'ComplexityIndex', 'AttributeCount', 'ComplexityGapPercent', 'AttributeGapPercent', 'BaselineState')
    Write-PWEALog -Message "Maturity comparison completed: $($resultRows.Count) environment row(s)." -Level OK -LogPath $LogPath

    return $resultRows
}

function Get-PWRemediationPriorities {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [Parameter(Mandatory = $true)]
        [hashtable]$ScoringRules,

        [string]$LogPath
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $complexityPath = Join-Path $resolvedStaging 'EnvironmentComplexity.csv'
    $dependencyPath = Join-Path $resolvedStaging 'AttributeDependencies.csv'
    $duplicatePath = Join-Path $resolvedStaging 'EnvironmentDuplicates.csv'
    $maturityPath = Join-Path $resolvedStaging 'MatureEnvironmentComparison.csv'
    $utilPath = Join-Path $resolvedStaging 'EnvironmentUtilisation.csv'
    $outPath = Join-Path $resolvedStaging 'RemediationPriorities.csv'

    if (-not (Test-Path -Path $complexityPath)) {
        Write-PWEALog -Message 'EnvironmentComplexity.csv missing; remediation priorities cannot be calculated.' -Level WARN -LogPath $LogPath
        return @()
    }

    $complexityRows = @(Import-Csv -Path $complexityPath)
    $dependencyRows = @()
    $duplicateRows = @()
    $maturityRows = @()
    $utilRows = @()

    if (Test-Path -Path $dependencyPath) { $dependencyRows = @(Import-Csv -Path $dependencyPath) }
    if (Test-Path -Path $duplicatePath) { $duplicateRows = @(Import-Csv -Path $duplicatePath) }
    if (Test-Path -Path $maturityPath) { $maturityRows = @(Import-Csv -Path $maturityPath) }
    if (Test-Path -Path $utilPath) { $utilRows = @(Import-Csv -Path $utilPath) }

    $weights = $ScoringRules.Weights
    $thresholds = $ScoringRules.Thresholds

    $resultRows = @()

    foreach ($row in $complexityRows) {
        $ds = $row.Datasource
        $env = $row.EnvironmentName

        $attributeCount = [double]$row.AttributeCount

        $util = @($utilRows | Where-Object { $_.Datasource -eq $ds -and $_.EnvironmentName -eq $env } | Select-Object -First 1)
        $docCount = 0.0
        if ($util.Count -gt 0) {
            $docCount = [double]$util[0].DocumentsInWindow
        }

        $deps = @($dependencyRows | Where-Object { $_.Datasource -eq $ds -and $_.ReferenceType -eq 'AttributeName' -and $_.Reference -and $_.Reference -in @($dependencyRows.Reference) })
        $depCount = @($deps).Count

        $dup = @($duplicateRows | Where-Object { $_.Datasource -eq $ds -and $_.EnvironmentName -eq $env } | Select-Object -First 1)
        $dupSize = 1
        if ($dup.Count -gt 0) {
            $dupSize = [int]$dup[0].DuplicateGroupSize
        }

        $maturity = @($maturityRows | Where-Object { $_.Datasource -eq $ds -and $_.EnvironmentName -eq $env } | Select-Object -First 1)
        $maturityGap = 0.0
        if ($maturity.Count -gt 0) {
            $maturityGap = [math]::Abs([double]$maturity[0].ComplexityGapPercent)
        }

        $complexityRisk = [math]::Min(100.0, ($attributeCount / [double]$thresholds.HighComplexityAttributeCount) * 100.0)
        $utilisationRisk = if ($docCount -le 0) { 100.0 } else { [math]::Min(100.0, ([double]$thresholds.LowUtilisationDocumentCount / [math]::Max($docCount, 1)) * 100.0) }
        $dependencyRisk = [math]::Min(100.0, ($depCount / [double]$thresholds.HighDependencyCount) * 100.0)
        $duplicateRisk = if ($dupSize -le 1) { 0.0 } else { [math]::Min(100.0, ($dupSize / [double]$thresholds.HighDuplicateGroupSize) * 100.0) }
        $maturityRisk = [math]::Min(100.0, ($maturityGap / [double]$thresholds.HighMaturityGapPercent) * 100.0)

        $weightedScore =
            ($complexityRisk * [double]$weights.Complexity) +
            ($utilisationRisk * [double]$weights.Utilisation) +
            ($dependencyRisk * [double]$weights.DependencyRisk) +
            ($duplicateRisk * [double]$weights.DuplicateRisk) +
            ($maturityRisk * [double]$weights.MaturityGap)

        $priority = 'Low'
        foreach ($band in $ScoringRules.PriorityBands | Sort-Object MinimumScore -Descending) {
            if ($weightedScore -ge [double]$band.MinimumScore) {
                $priority = [string]$band.Name
                break
            }
        }

        $guidance = 'Review with template governance board; retain all environments/attributes until document-level evidence confirms safe change.'

        $resultRows += [pscustomobject]@{
            Datasource = $ds
            EnvironmentName = $env
            PriorityScore = [math]::Round($weightedScore, 2)
            PriorityBand = $priority
            ComplexityRisk = [math]::Round($complexityRisk, 2)
            UtilisationRisk = [math]::Round($utilisationRisk, 2)
            DependencyRisk = [math]::Round($dependencyRisk, 2)
            DuplicateRisk = [math]::Round($duplicateRisk, 2)
            MaturityRisk = [math]::Round($maturityRisk, 2)
            RecommendedAction = $guidance
        }
    }

    $ordered = @($resultRows | Sort-Object PriorityScore -Descending)
    Write-PWEACsvRows -Path $outPath -Rows $ordered -Columns @('Datasource', 'EnvironmentName', 'PriorityScore', 'PriorityBand', 'ComplexityRisk', 'UtilisationRisk', 'DependencyRisk', 'DuplicateRisk', 'MaturityRisk', 'RecommendedAction')
    Write-PWEALog -Message "Remediation priorities calculated: $($ordered.Count) environment(s)." -Level OK -LogPath $LogPath

    return $ordered
}

function ConvertTo-PWEAHtmlValue {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [object]$Value
    )

    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function ConvertTo-PWEAHtmlTable {
    [CmdletBinding()]
    param(
        [string]$Title,
        [object[]]$Rows,
        [string[]]$Columns
    )

    if (-not $Rows -or $Rows.Count -eq 0 -or -not $Columns -or $Columns.Count -eq 0) {
        return "<section><h2>$(ConvertTo-PWEAHtmlValue -Value $Title)</h2><p class='muted'>No data available.</p></section>"
    }

    $builder = New-Object System.Text.StringBuilder
    [void]$builder.Append("<section><h2>$(ConvertTo-PWEAHtmlValue -Value $Title)</h2><table><thead><tr>")
    foreach ($column in $Columns) {
        [void]$builder.Append("<th>$(ConvertTo-PWEAHtmlValue -Value $column)</th>")
    }
    [void]$builder.Append('</tr></thead><tbody>')

    foreach ($row in $Rows) {
        [void]$builder.Append('<tr>')
        foreach ($column in $Columns) {
            $value = ''
            if ($row -is [System.Collections.IDictionary]) {
                if ($row.Contains($column)) { $value = $row[$column] }
            }
            elseif ($row.PSObject.Properties[$column]) {
                $value = $row.$column
            }

            [void]$builder.Append("<td>$(ConvertTo-PWEAHtmlValue -Value $value)</td>")
        }
        [void]$builder.Append('</tr>')
    }

    [void]$builder.Append('</tbody></table></section>')
    return $builder.ToString()
}

function New-PWEAHtmlDashboard {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [Parameter(Mandatory = $true)]
        [string]$ReportPrefix,

        [Parameter(Mandatory = $true)]
        [string]$RunStamp
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $resolvedOutput = Resolve-PWEAPath -Path $OutputPath

    $readRows = {
        param([string]$FileName)
        $path = Join-Path $resolvedStaging $FileName
        if (Test-Path -Path $path) {
            return @(Import-Csv -Path $path)
        }
        return @()
    }

    $complexityRows = & $readRows 'EnvironmentComplexity.csv'
    $dependencyRows = & $readRows 'AttributeDependencies.csv'
    $duplicateRows = & $readRows 'EnvironmentDuplicates.csv'
    $maturityRows = & $readRows 'MatureEnvironmentComparison.csv'
    $priorityRows = & $readRows 'RemediationPriorities.csv'
    $failureRows = & $readRows 'Failures.csv'

    $summaryRows = @(
        [pscustomobject]@{ Metric = 'Environments Profiled'; Value = @($complexityRows).Count },
        [pscustomobject]@{ Metric = 'Dependency References'; Value = @($dependencyRows).Count },
        [pscustomobject]@{ Metric = 'Duplicate Environment Groups'; Value = @($duplicateRows).Count },
        [pscustomobject]@{ Metric = 'Maturity Comparison Rows'; Value = @($maturityRows).Count },
        [pscustomobject]@{ Metric = 'Remediation Priority Rows'; Value = @($priorityRows).Count },
        [pscustomobject]@{ Metric = 'Failure Records'; Value = @($failureRows).Count }
    )

    $topPriorities = @($priorityRows | Sort-Object { [double]$_.PriorityScore } -Descending | Select-Object -First 20)
    $recentFailures = @($failureRows | Sort-Object TimestampUtc -Descending | Select-Object -First 20)

    $summaryTable = ConvertTo-PWEAHtmlTable -Title 'Run Summary' -Rows $summaryRows -Columns @('Metric', 'Value')
    $priorityTable = ConvertTo-PWEAHtmlTable -Title 'Top Remediation Priorities (Top 20)' -Rows $topPriorities -Columns @('Datasource', 'EnvironmentName', 'PriorityScore', 'PriorityBand', 'RecommendedAction')
    $failureTable = ConvertTo-PWEAHtmlTable -Title 'Recent Failures (Top 20)' -Rows $recentFailures -Columns @('TimestampUtc', 'Datasource', 'Step', 'Message')

    $generatedUtc = (Get-Date).ToUniversalTime().ToString('o')
    $html = @"
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>$ReportPrefix Estate Analysis Dashboard</title>
  <style>
    :root {
      --bg: #f7f9fc;
      --panel: #ffffff;
      --text: #112233;
      --muted: #5f6c7b;
      --line: #d9e1ea;
      --accent: #006f9f;
    }
    body { margin: 0; padding: 2rem; background: linear-gradient(180deg, #eef3f9 0%, var(--bg) 38%); color: var(--text); font-family: Segoe UI, Tahoma, Verdana, sans-serif; }
    .container { max-width: 1200px; margin: 0 auto; }
    .hero { background: var(--panel); border: 1px solid var(--line); border-radius: 12px; padding: 1rem 1.25rem; }
    h1 { margin: 0 0 .3rem 0; font-size: 1.6rem; }
    .meta { color: var(--muted); font-size: .95rem; }
    section { margin-top: 1rem; background: var(--panel); border: 1px solid var(--line); border-radius: 12px; padding: 1rem 1.25rem; }
    h2 { margin: 0 0 .65rem 0; font-size: 1.1rem; color: var(--accent); }
    table { width: 100%; border-collapse: collapse; font-size: .92rem; }
    th, td { border-bottom: 1px solid var(--line); text-align: left; vertical-align: top; padding: .45rem .4rem; }
    th { font-weight: 600; color: #0f2940; }
    .muted { color: var(--muted); }
  </style>
</head>
<body>
  <div class="container">
    <div class="hero">
      <h1>$ReportPrefix Estate Analysis Dashboard</h1>
      <div class="meta">Run stamp: $RunStamp | Generated UTC: $generatedUtc</div>
    </div>
    $summaryTable
    $priorityTable
    $failureTable
  </div>
</body>
</html>
"@

    Set-Content -Path $resolvedOutput -Value $html -Encoding UTF8
    return $resolvedOutput
}

function Export-PWEstateAnalysis {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Settings,

        [Parameter(Mandatory = $true)]
        [string]$StagingFolder,

        [Parameter(Mandatory = $true)]
        [string]$OutputFolder,

        [string]$LogPath
    )

    $resolvedStaging = Resolve-PWEAPath -Path $StagingFolder
    $resolvedOutput = Resolve-PWEAPath -Path $OutputFolder
    if (-not (Test-Path -Path $resolvedOutput)) {
        New-Item -Path $resolvedOutput -ItemType Directory -Force | Out-Null
    }

    $stamp = if ($Settings.Report.IncludeUtcTimestamp) { (Get-Date).ToUniversalTime().ToString('yyyyMMdd_HHmmss') } else { 'latest' }
    $prefix = $Settings.Report.Prefix

    $files = @(
        'ConfigurationRows.csv',
        'EnvironmentsExtract.csv',
        'EnvironmentAttributesExtract.csv',
        'EnvironmentUtilisation.csv',
        'EnvironmentComplexity.csv',
        'AttributeDependencies.csv',
        'RevisionIntelligence.csv',
        'EnvironmentDuplicates.csv',
        'MatureEnvironmentComparison.csv',
        'RemediationPriorities.csv',
        'Failures.csv'
    )

    $manifest = [System.Collections.Generic.List[pscustomobject]]::new()
    foreach ($name in $files) {
        $source = Join-Path $resolvedStaging $name
        if (-not (Test-Path -Path $source)) {
            continue
        }

        $targetName = "$prefix.$stamp.$name"
        $target = Join-Path $resolvedOutput $targetName
        Copy-Item -Path $source -Destination $target -Force

        $manifest.Add([pscustomobject]@{
            FileName = $targetName
            Source = $source
            ExportedUtc = (Get-Date).ToUniversalTime().ToString('o')
        }) | Out-Null
    }

    $dashboardName = "$prefix.$stamp.Dashboard.html"
    $dashboardPath = Join-Path $resolvedOutput $dashboardName
    $createdDashboardPath = New-PWEAHtmlDashboard -StagingFolder $resolvedStaging -OutputPath $dashboardPath -ReportPrefix $prefix -RunStamp $stamp
    $manifest.Add([pscustomobject]@{
        FileName = $dashboardName
        Source = $resolvedStaging
        ExportedUtc = (Get-Date).ToUniversalTime().ToString('o')
    }) | Out-Null

    $manifestPath = Join-Path $resolvedOutput "$prefix.$stamp.Manifest.csv"
    if ($manifest.Count -gt 0) {
        Write-PWEACsvRows -Path $manifestPath -Rows @($manifest) -Columns @('FileName', 'Source', 'ExportedUtc')
    }

    Write-PWEALog -Message "Export completed to '$resolvedOutput'. Files exported: $($manifest.Count). Dashboard: '$createdDashboardPath'." -Level OK -LogPath $LogPath
    return @($manifest)
}

function Invoke-PWEstateAnalysis {
    [CmdletBinding()]
    param(
        [string]$SettingsPath = 'Config\\PWCI.Settings.psd1',
        [string]$ScoringRulesPath = 'Config\\PWCI.ScoringRules.psd1',
        [string[]]$DatasourceNames,
        [switch]$Resume,
        [switch]$AutoDiscoverDatasources,
        [string[]]$DiscoveryServer,
        [string[]]$IncludeDiscoveredDatasources,
        [string[]]$ExcludeDiscoveredDatasources,
        [switch]$EnableDiscoveredDatasources,
        [switch]$PersistDiscoveredDatasources
    )

    $settings = Get-PWEASettings -SettingsPath $SettingsPath
    $scoringRules = Get-PWEAScoringRules -ScoringRulesPath $ScoringRulesPath
    $paths = Initialize-PWEAWorkspace -Settings $settings

    $logFile = Join-Path $paths.Logs ('PWEstateAnalysis_' + (Get-Date).ToString('yyyyMMdd_HHmmss') + '.log')
    Write-PWEALog -Message 'Starting ProjectWise Estate Analysis run.' -Level INFO -LogPath $logFile

    if ($AutoDiscoverDatasources) {
        $normalizedDiscoveryServers = ConvertTo-PWEAServerList -Server $DiscoveryServer
        $normalizedIncludeDiscoveredDatasources = ConvertTo-PWEAServerList -Server $IncludeDiscoveredDatasources
        $normalizedExcludeDiscoveredDatasources = ConvertTo-PWEAServerList -Server $ExcludeDiscoveredDatasources
        $cloudDiscovery = @($normalizedDiscoveryServers | Where-Object { [string]$_ -match '-pw\.bentley\.com$' }).Count -gt 0
        if (-not $cloudDiscovery) {
            $cloudDiscovery = @($settings.Datasources | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.HostName) -and [string]$_.HostName -match '-pw\.bentley\.com$' }).Count -gt 0
        }

        if ($cloudDiscovery) {
            Write-PWEALog -Message 'Auto-discovery enabled. Cloud-hosted mode detected; reading datasource metadata using Get-PWDatasourceConfigEntry.' -Level INFO -LogPath $logFile
        }
        else {
            Write-PWEALog -Message 'Auto-discovery enabled. Reading datasource metadata using Get-PWDSConfigEntry.' -Level INFO -LogPath $logFile
        }

        $discovered = Get-PWEAAutoDiscoveredDatasources `
            -Server $normalizedDiscoveryServers `
            -IncludeNames $normalizedIncludeDiscoveredDatasources `
            -ExcludeNames $normalizedExcludeDiscoveredDatasources `
            -SeedDatasources @($settings.Datasources) `
            -CloudHosted:$cloudDiscovery `
            -EnableDiscoveredDatasources:$EnableDiscoveredDatasources

        $existingCount = @($settings.Datasources).Count
        $settings.Datasources = Merge-PWEADatasources -ExistingDatasources @($settings.Datasources) -DiscoveredDatasources $discovered
        $mergedCount = @($settings.Datasources).Count
        $addedCount = $mergedCount - $existingCount

        Write-PWEALog -Message ("Discovered {0} datasource(s); added {1} new entry(ies) to runtime settings." -f @($discovered).Count, $addedCount) -Level OK -LogPath $logFile

        if ($PersistDiscoveredDatasources) {
            $savedPath = Save-PWEASettings -Settings $settings -SettingsPath $SettingsPath
            Write-PWEALog -Message "Persisted discovered datasource settings to '$savedPath'." -Level OK -LogPath $logFile
        }
    }

    $checkpoint = Get-PWEACheckpoint -CheckpointPath $paths.Checkpoint

    $normalizedDatasourceNames = ConvertTo-PWEAServerList -Server $DatasourceNames
    $datasources = @($settings.Datasources | Where-Object { $_.Enabled })
    if ($normalizedDatasourceNames -and $normalizedDatasourceNames.Count -gt 0) {
        $datasources = @($settings.Datasources | Where-Object {
                $dsName = [string]$_.Name
                $dsInternal = [string]$_.InternalName
                $dsFullName = [string]$_.FullName
                Test-PWEAIdentifierMatch -Candidates @($dsName, $dsInternal, $dsFullName) -Names $normalizedDatasourceNames
            })

        if ($datasources.Count -eq 0) {
            Write-PWEALog -Message "Datasource filter was provided, but no datasource entries matched any supplied names: $($normalizedDatasourceNames -join ', ')." -Level WARN -LogPath $logFile
        }
    }

    if ($datasources.Count -eq 0) {
        Write-PWEALog -Message 'No enabled datasources selected for processing. Datasource checkpoint entries will remain empty. Use -EnableDiscoveredDatasources or set Enabled = $true in settings.' -Level WARN -LogPath $logFile
    }

    foreach ($datasourceMap in $datasources) {
        $datasource = [pscustomobject]$datasourceMap
        $dsName = [string]$datasource.Name
        Write-PWEALog -Message "Processing datasource '$dsName'." -Level INFO -LogPath $logFile

        $steps = @('ImportConfiguration', 'EnvironmentUtilisation', 'RevisionIntelligence')
        foreach ($step in $steps) {
            if ($Resume -and (Test-PWEAStepCompleted -Checkpoint $checkpoint -DatasourceName $dsName -Step $step)) {
                Write-PWEALog -Message "Skipping completed step '$step' for '$dsName' due to resume mode." -Level INFO -LogPath $logFile
                continue
            }

            try {
                Set-PWEACheckpointStep -Checkpoint $checkpoint -DatasourceName $dsName -Step $step -Status Started
                Save-PWEACheckpoint -CheckpointPath $paths.Checkpoint -Checkpoint $checkpoint

                switch ($step) {
                    'ImportConfiguration' {
                        Import-PWEnvironmentConfiguration -DatasourceName $dsName -Datasource $datasource -InputFolder $paths.Input -StagingFolder $paths.Staging -LogPath $logFile | Out-Null
                    }
                    'EnvironmentUtilisation' {
                        Get-PWEnvironmentUtilisation -Datasource $datasource -StagingFolder $paths.Staging -QueryWindowDays $settings.QueryWindowDays -LogPath $logFile | Out-Null
                    }
                    'RevisionIntelligence' {
                        Get-PWRevisionIntelligence -Datasource $datasource -StagingFolder $paths.Staging -LogPath $logFile | Out-Null
                    }
                }

                Set-PWEACheckpointStep -Checkpoint $checkpoint -DatasourceName $dsName -Step $step -Status Completed
                Save-PWEACheckpoint -CheckpointPath $paths.Checkpoint -Checkpoint $checkpoint
            }
            catch {
                $message = $_.Exception.Message
                try {
                    Write-PWEALog -Message "Step '$step' failed for '$dsName': $message" -Level ERROR -LogPath $logFile
                }
                catch {
                    Write-Warning "Could not write step failure log for '$dsName' '$step': $($_.Exception.Message)"
                }

                try {
                    Add-PWEAFailureRecord -FailureLogPath $paths.FailureLog -DatasourceName $dsName -Step $step -Message $message
                }
                catch {
                    Write-Warning "Could not write failure record for '$dsName' '$step': $($_.Exception.Message)"
                }

                try {
                    Set-PWEACheckpointStep -Checkpoint $checkpoint -DatasourceName $dsName -Step $step -Status Failed -ErrorMessage $message
                    Save-PWEACheckpoint -CheckpointPath $paths.Checkpoint -Checkpoint $checkpoint
                }
                catch {
                    Write-Warning "Could not persist checkpoint for '$dsName' '$step': $($_.Exception.Message)"
                }

                if (-not $settings.ContinueOnDatasourceFailure) {
                    throw
                }
            }
        }
    }

    $globalSteps = @('EnvironmentComplexity', 'AttributeDependencies', 'EnvironmentDuplicates', 'MatureEnvironmentComparison', 'RemediationPriorities', 'Export')
    foreach ($step in $globalSteps) {
        if ($Resume -and (Test-PWEAStepCompleted -Checkpoint $checkpoint -DatasourceName '' -Step $step)) {
            Write-PWEALog -Message "Skipping completed global step '$step' due to resume mode." -Level INFO -LogPath $logFile
            continue
        }

        try {
            Set-PWEACheckpointStep -Checkpoint $checkpoint -DatasourceName '' -Step $step -Status Started
            Save-PWEACheckpoint -CheckpointPath $paths.Checkpoint -Checkpoint $checkpoint

            switch ($step) {
                'EnvironmentComplexity' {
                    Get-PWEnvironmentComplexity -StagingFolder $paths.Staging -LogPath $logFile | Out-Null
                }
                'AttributeDependencies' {
                    Get-PWAttributeDependencies -StagingFolder $paths.Staging -LogPath $logFile | Out-Null
                }
                'EnvironmentDuplicates' {
                    Get-PWEnvironmentDuplicates -StagingFolder $paths.Staging -LogPath $logFile | Out-Null
                }
                'MatureEnvironmentComparison' {
                    Get-PWMatureEnvironmentComparison -StagingFolder $paths.Staging -MatureEnvironmentNames $settings.MatureEnvironmentNames -LogPath $logFile | Out-Null
                }
                'RemediationPriorities' {
                    Get-PWRemediationPriorities -StagingFolder $paths.Staging -ScoringRules $scoringRules -LogPath $logFile | Out-Null
                }
                'Export' {
                    Export-PWEstateAnalysis -Settings $settings -StagingFolder $paths.Staging -OutputFolder $paths.Output -LogPath $logFile | Out-Null
                }
            }

            Set-PWEACheckpointStep -Checkpoint $checkpoint -DatasourceName '' -Step $step -Status Completed
            Save-PWEACheckpoint -CheckpointPath $paths.Checkpoint -Checkpoint $checkpoint
        }
        catch {
            $message = $_.Exception.Message
            Write-PWEALog -Message "Global step '$step' failed: $message" -Level ERROR -LogPath $logFile
            Add-PWEAFailureRecord -FailureLogPath $paths.FailureLog -DatasourceName '' -Step $step -Message $message
            Set-PWEACheckpointStep -Checkpoint $checkpoint -DatasourceName '' -Step $step -Status Failed -ErrorMessage $message
            Save-PWEACheckpoint -CheckpointPath $paths.Checkpoint -Checkpoint $checkpoint
            throw
        }
    }

    Write-PWEALog -Message 'ProjectWise Estate Analysis run complete.' -Level OK -LogPath $logFile

    return [pscustomobject]@{
        LogPath = $logFile
        StagingFolder = $paths.Staging
        OutputFolder = $paths.Output
        CheckpointPath = $paths.Checkpoint
    }
}

Export-ModuleMember -Function @(
    'Write-PWEALog',
    'Get-PWEASettings',
    'Save-PWEASettings',
    'Get-PWEAScoringRules',
    'Initialize-PWEAWorkspace',
    'Assert-PWEASelectQuery',
    'Merge-PWEADatasources',
    'Get-PWEAAutoDiscoveredDatasources',
    'Resolve-PWEADependencyTokens',
    'Invoke-PWEstateAnalysis',
    'Import-PWEnvironmentConfiguration',
    'Get-PWEnvironmentUtilisation',
    'Get-PWEnvironmentComplexity',
    'Get-PWAttributeDependencies',
    'Get-PWRevisionIntelligence',
    'Get-PWEnvironmentDuplicates',
    'Get-PWMatureEnvironmentComparison',
    'Get-PWRemediationPriorities',
    'Export-PWEstateAnalysis'
)
