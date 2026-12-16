<#
.SYNOPSIS
    Explicitly disconnects one or more groups from the MIM Service Management Agent,
    looked up in the Metaverse by displayName, using the Lithnet MIIS Automation module.

.AUTHOR
    Aniruddha Ray
.DESCRIPTION
    Given a comma-separated list of group displayName values:
      1. Locates each group's object in the Metaverse (MV).
      2. Finds that MV object's connector to the MIM Service MA.
      3. Explicitly disconnects that connector (CS object) from the MV object.

    Groups are processed independently — one failure does not stop the rest of the
    batch. A summary table is printed (and logged) at the end.

    Explicitly disconnecting a MIM Service connector can trigger deprovisioning
    behavior in MIM, depending on how the MA's deprovisioning rules are configured.
    Always run with -WhatIf first, and preferably test against a non-production
    environment before running for real.

.PARAMETER GroupNames
    Comma-separated list of group displayName values, e.g. "catering4909, cafe4908".

.PARAMETER MAName
    The MIM Service Management Agent's display name as configured in the
    Synchronization Service Manager. Defaults to 'MIM Service'. Verify this matches
    your environment (some installs use 'FIM Service' or a custom name).

.PARAMETER MVObjectType
    MV object type to search. Defaults to 'group'.

.PARAMETER MVAttributeName
    MV attribute used to locate each group. Defaults to 'displayName'.

.PARAMETER LogPath
    Directory where log files are written. Defaults to .\Logs\MIM-DisconnectGroupFromMIMServiceMA.

.PARAMETER NoLog
    Suppress log file creation. Console output is still produced.

.EXAMPLE
    .\MIM-DisconnectGroupFromMIMServiceMA.ps1 -GroupNames "catering4909, cafe4908" -WhatIf

.EXAMPLE
    .\MIM-DisconnectGroupFromMIMServiceMA.ps1 -GroupNames "catering4909, cafe4908" -MAName "MIM Service"

.NOTES
    Requires: LithnetMIISAutomation module
    Install : Install-Module LithnetMIISAutomation  (or from https://github.com/lithnet/miis-automation)
    Must be run on the MIM Sync server with appropriate permissions.
#>

[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$GroupNames,

    [Parameter(Mandatory = $false)]
    [string]$MAName = 'MIM Service',

    [Parameter(Mandatory = $false)]
    [string]$MVObjectType = 'group',

    [Parameter(Mandatory = $false)]
    [string]$MVAttributeName = 'displayName',

    [Parameter(Mandatory = $false)]
    [string]$LogPath = (Join-Path -Path $(if ([string]::IsNullOrWhiteSpace($PSScriptRoot)) { (Get-Location).Path } else { $PSScriptRoot }) -ChildPath 'Logs\MIM-DisconnectGroupFromMIMServiceMA'),

    [Parameter(Mandatory = $false)]
    [switch]$NoLog
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region --- Logging ---
enum LogLevel { INFO; WARNING; ERROR; SUCCESS; DEBUG }

$script:LogFile = $null

function Initialize-Log {
    if ($NoLog) { return }

    if (-not (Test-Path $LogPath)) {
        New-Item -ItemType Directory -Path $LogPath -Force | Out-Null
    }

    $timestamp      = Get-Date -Format 'yyyyMMdd_HHmmss'
    $script:LogFile = Join-Path $LogPath "MIM-DisconnectGroup_${timestamp}.log"

    $header = @"
================================================================================
  MIM-DisconnectGroupFromMIMServiceMA.ps1
  Run Date   : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
  User       : $env:USERDOMAIN\$env:USERNAME
  Computer   : $env:COMPUTERNAME
  GroupNames : $GroupNames
  MAName     : $MAName
  WhatIf     : $($WhatIfPreference)
================================================================================
"@
    $header | Out-File -FilePath $script:LogFile -Encoding UTF8
    Write-Host "  Log file   : $($script:LogFile)" -ForegroundColor DarkGray
}

function Write-Log {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter(Mandatory = $false)]
        [LogLevel]$Level = [LogLevel]::INFO
    )

    $timestamp  = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $levelLabel = $Level.ToString().PadRight(7)
    $logLine    = "[$timestamp] [$levelLabel] $Message"

    $colour = switch ($Level) {
        ([LogLevel]::INFO)    { 'White'    }
        ([LogLevel]::WARNING) { 'Yellow'   }
        ([LogLevel]::ERROR)   { 'Red'      }
        ([LogLevel]::SUCCESS) { 'Green'    }
        ([LogLevel]::DEBUG)   { 'DarkGray' }
    }

    Write-Host $logLine -ForegroundColor $colour

    if (-not $NoLog -and $script:LogFile) {
        $logLine | Out-File -FilePath $script:LogFile -Append -Encoding UTF8
    }
}

function Write-LogSection {
    param([string]$Title)
    $line = "`n--- $Title $('-' * [Math]::Max(0, 72 - $Title.Length - 5))"
    Write-Host $line -ForegroundColor Cyan
    if (-not $NoLog -and $script:LogFile) {
        $line | Out-File -FilePath $script:LogFile -Append -Encoding UTF8
    }
}

function Write-LogTable {
    param([object[]]$Data)
    $tableText = $Data | Format-Table -AutoSize | Out-String
    Write-Host $tableText -ForegroundColor Gray
    if (-not $NoLog -and $script:LogFile) {
        $tableText | Out-File -FilePath $script:LogFile -Append -Encoding UTF8
    }
}
#endregion

#region --- MV / CS helpers (version-tolerant, mirrors MIM-JoinExplicitDisconnector.ps1) ---
function Find-MVObjects {
    param(
        [Parameter(Mandatory = $true)]
        [string]$AttributeName,

        [Parameter(Mandatory = $true)]
        [string]$AttributeValue,

        [Parameter(Mandatory = $false)]
        [string]$ObjectType
    )

    if (Get-Command -Name Search-MVObject -ErrorAction SilentlyContinue) {
        return @(Search-MVObject -AttributeName $AttributeName -AttributeValue $AttributeValue -ObjectType $ObjectType)
    }

    $getMvCmd = Get-Command -Name Get-MVObject -ErrorAction SilentlyContinue
    if (-not $getMvCmd) {
        throw "Neither 'Search-MVObject' nor 'Get-MVObject' is available in the current session."
    }

    $mvParams = @{}
    if ($getMvCmd.Parameters.ContainsKey('AttributeName')) {
        $mvParams['AttributeName'] = $AttributeName
    }
    elseif ($getMvCmd.Parameters.ContainsKey('Attribute')) {
        $mvParams['Attribute'] = $AttributeName
    }

    if ($getMvCmd.Parameters.ContainsKey('AttributeValue')) {
        $mvParams['AttributeValue'] = $AttributeValue
    }
    elseif ($getMvCmd.Parameters.ContainsKey('Value')) {
        $mvParams['Value'] = $AttributeValue
    }

    if ($ObjectType) {
        if ($getMvCmd.Parameters.ContainsKey('ObjectType')) {
            $mvParams['ObjectType'] = $ObjectType
        }
        elseif ($getMvCmd.Parameters.ContainsKey('Type')) {
            $mvParams['Type'] = $ObjectType
        }
    }

    if ($mvParams.Count -eq 0) {
        throw "Get-MVObject is available, but no compatible filter parameters were found."
    }

    return @(Get-MVObject @mvParams)
}

function Get-MVObjectConnectors {
    param(
        [Parameter(Mandatory = $true)]
        [object]$MVObject
    )

    if ($MVObject.PSObject.Properties.Name -contains 'CSMVLinks')
    {
        return @($MVObject.CSMVLinks)
    }
    
    #foreach ($propName in @('Connectors', 'ConnectedMAObjects', 'ConnectedCSObjects')) {
    #    if ($MVObject.PSObject.Properties.Name -contains $propName) {
    #        return @($MVObject.$propName)
    #    }
    #}

    throw "Could not find a connectors collection on the MV object (expected one of: Connectors, ConnectedMAObjects, ConnectedCSObjects)."
}

function Get-ConnectorMAName {
    param([Parameter(Mandatory = $true)][object]$Connector)

    foreach ($propName in @('MAName', 'ManagementAgentName', 'MA')) {
        if ($Connector.PSObject.Properties.Name -contains $propName) {
            return $Connector.$propName
        }
    }

    return $null
}

function Resolve-ConnectorToCSObject {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Connector,

        [Parameter(Mandatory = $true)]
        [string]$MAName
    )

    # Some Lithnet versions return a connector entry that is already a full CS object
    # (has ConnectorState). If so, use it directly.
    if ($Connector.PSObject.Properties.Name -contains 'ConnectorState') {
        return $Connector
    }

    $getCsCmd = Get-Command -Name Get-CSObject -ErrorAction SilentlyContinue
    if (-not $getCsCmd) {
        throw "'Get-CSObject' is not available in the current session."
    }

    # Only pass an MA-qualifier parameter if Get-CSObject actually exposes one under a
    # name we recognize. Some versions identify a CS object by Guid/DN alone.
    $maParamName = @('MAName', 'ManagementAgentName', 'MA', 'ManagementAgent') |
    Where-Object { $getCsCmd.Parameters.ContainsKey($_) } |
    Select-Object -First 1

    $csGuid = @('ConnectorSpaceID', 'CSGuid', 'CsGuid', 'ObjectID', 'Guid') |
        Where-Object { $Connector.PSObject.Properties.Name -contains $_ } |
        ForEach-Object { $Connector.$_ } |
        Select-Object -First 1

    if ($csGuid -and $getCsCmd.Parameters.ContainsKey('Guid')) {
        #return Get-CSObject -MAName $MAName -Guid $csGuid
        $getCsParams = @{ Guid = $csGuid }
        if ($maParamName) { $getCsParams[$maParamName] = $MAName }
        return Get-CSObject @getCsParams
        return Get-CSObject -Guid $csGuid
    }

    $dn = @('DN', 'ConnectorSpaceDN', 'DN', 'ConnectedObjectDN', 'DistinguishedName') |
        Where-Object { $Connector.PSObject.Properties.Name -contains $_ } |
        ForEach-Object { $Connector.$_ } |
        Select-Object -First 1

    if ($dn -and $getCsCmd.Parameters.ContainsKey('DN')) {
        $maParamName = @('MAName', 'ManagementAgentName', 'MA', 'ManagementAgent') |
            where-object { $getCsCmd.Parameters.ContainsKey($_)} |
            Select-Object -First 1
        return Get-CSObject -MAName $MAName -DN $dn
        $getCsParams = @{ DN = $dn }
        if ($maParamName) { $getCsParams[$maParamName] = $MAName }
        return Get-CSObject @getCsParams
    }

    throw "Could not resolve the connector to a full CS object (no usable Guid/DN property found)."
}

function Disconnect-ExplicitCSObject {
    param(
        [Parameter(Mandatory = $true)]
        [object]$CSObject
    )

    $disconnectCmd = Get-Command -Name Disconnect-CSObject -ErrorAction SilentlyContinue
    if (-not $disconnectCmd) {
        throw "'Disconnect-CSObject' is not available in the current session."
    }

    if ($disconnectCmd.Parameters.ContainsKey('CSObject')) {
        Disconnect-CSObject -CSObject $CSObject
    }
    elseif ($disconnectCmd.Parameters.ContainsKey('Object')) {
        Disconnect-CSObject -Object $CSObject
    }
    else {
        throw "Disconnect-CSObject is available, but no compatible parameter was found."
    }
}
#endregion

#region --- Bootstrap ---
Initialize-Log

$groupList = @($GroupNames -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })

if ($groupList.Count -eq 0) {
    Write-Log "No group names parsed from -GroupNames input. Aborting." ([LogLevel]::ERROR)
    throw "No group names parsed from -GroupNames input."
}

Write-Log "Script started. Groups to process: $($groupList -join ', ')  MAName='$MAName'" ([LogLevel]::DEBUG)
#endregion

#region --- Module Load ---
Write-LogSection "Module Load"

if (-not (Get-Module -Name LithnetMIISAutomation -ErrorAction SilentlyContinue)) {
    try {
        Write-Log "Importing LithnetMIISAutomation module..."
        Import-Module LithnetMIISAutomation -ErrorAction Stop
        Write-Log "LithnetMIISAutomation module loaded successfully." ([LogLevel]::SUCCESS)
    }
    catch {
        Write-Log "LithnetMIISAutomation module not found. Install via: Install-Module LithnetMIISAutomation" ([LogLevel]::ERROR)
        Write-Log "Exception: $_" ([LogLevel]::ERROR)
        throw $_
    }
}
else {
    Write-Log "LithnetMIISAutomation already loaded." ([LogLevel]::DEBUG)
}
#endregion

#region --- Process each group ---
$results = @()

foreach ($groupName in $groupList) {
    Write-LogSection "Group: $groupName"

    $resultRow = [ordered]@{
        GroupName    = $groupName
        MVFound      = $false
        ConnectorFound = $false
        Disconnected = $false
        Detail       = ''
    }

    try {
        Write-Log "Searching MV for ObjectType='$MVObjectType'  $MVAttributeName='$groupName'"
        $mvResults = @(Find-MVObjects -AttributeName $MVAttributeName -AttributeValue $groupName -ObjectType $MVObjectType)

        if ($mvResults.Count -eq 0) {
            $resultRow.Detail = "No MV object found where $MVAttributeName = '$groupName'."
            Write-Log $resultRow.Detail ([LogLevel]::ERROR)
            $results += [pscustomobject]$resultRow
            continue
        }

        if ($mvResults.Count -gt 1) {
            $resultRow.Detail = "Ambiguous - $($mvResults.Count) MV objects matched '$groupName'."
            Write-Log $resultRow.Detail ([LogLevel]::ERROR)
            $results += [pscustomobject]$resultRow
            continue
        }

        $mvObject = $mvResults[0]
        $resultRow.MVFound = $true
        $mvId = if ($mvObject.PSObject.Properties.Name -contains 'ID') { $mvObject.ID } else { '(n/a)' }
        Write-Log "MV object located: ObjectID='$mvId'" ([LogLevel]::SUCCESS)

        $connectors = @(Get-MVObjectConnectors -MVObject $mvObject)
        Write-Log "MV object has $($connectors.Count) connector(s)." ([LogLevel]::DEBUG)

        $matchingConnectors = @($connectors | Where-Object { (Get-ConnectorMAName -Connector $_) -eq $MAName })

        if ($matchingConnectors.Count -eq 0) {
            $resultRow.Detail = "No connector to MA '$MAName' found for this group."
            Write-Log $resultRow.Detail ([LogLevel]::ERROR)
            $results += [pscustomobject]$resultRow
            continue
        }

        if ($matchingConnectors.Count -gt 1) {
            $resultRow.Detail = "Ambiguous - $($matchingConnectors.Count) connectors to MA '$MAName' found."
            Write-Log $resultRow.Detail ([LogLevel]::ERROR)
            $results += [pscustomobject]$resultRow
            continue
        }

        $resultRow.ConnectorFound = $true
        $csObject = Resolve-ConnectorToCSObject -Connector $matchingConnectors[0] -MAName $MAName
        $csDn = if ($csObject.PSObject.Properties.Name -contains 'DN') { $csObject.DN } else { '(n/a)' }
        Write-Log "Connector resolved: MA='$MAName'  DN='$csDn'" ([LogLevel]::SUCCESS)

        $actionDescription = "Explicitly disconnect CS object '$csDn' (MA='$MAName') from MV object '$mvId' (group '$groupName')"

        if ($PSCmdlet.ShouldProcess($actionDescription, "Disconnect-CSObject")) {
            Disconnect-ExplicitCSObject -CSObject $csObject
            $resultRow.Disconnected = $true
            $resultRow.Detail = 'Disconnected.'
            Write-Log "Disconnected successfully." ([LogLevel]::SUCCESS)
        }
        else {
            $resultRow.Detail = '[WhatIf] Would have disconnected.'
            Write-Log "[WhatIf] Skipped disconnect. Would have executed: $actionDescription" ([LogLevel]::WARNING)
        }
    }
    catch {
        $resultRow.Detail = "Error: $_"
        Write-Log "Error processing group '$groupName': $_" ([LogLevel]::ERROR)
    }

    $results += [pscustomobject]$resultRow
}
#endregion

#region --- Summary ---
Write-LogSection "Summary"
Write-LogTable $results
#endregion

#region --- Footer ---
$footerLine = "`n" + ('=' * 80)
Write-Host $footerLine -ForegroundColor DarkGray
Write-Log "Script finished."
if (-not $NoLog -and $script:LogFile) {
    Write-Host ('  Full log : {0}' -f $script:LogFile) -ForegroundColor DarkGray
    $footerLine | Out-File -FilePath $script:LogFile -Append -Encoding UTF8
}
#endregion
