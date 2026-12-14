<#
.SYNOPSIS
    Read-only Conditional Access inventory to prepare a Microsoft Entra agent pilot.

.DESCRIPTION
    Get-AgentCaPilotReadiness.ps1 prepares a Conditional Access pilot for a Microsoft Entra
    agent without changing anything in the tenant. It:

    1. Checks whether security defaults are enabled. Microsoft lists security defaults as
       incompatible with Conditional Access policies for agents.
    2. Lists the Conditional Access policies with their state and assignments. It flags the
       policies in Report-only mode and the policies that include All users, because an
       All users assignment does not automatically cover an agent-user account.
    3. Optionally, for the correlation ID of a test sign-in, returns the sign-ins found and
       the Conditional Access policies evaluated for them. The list can be filtered on the
       pilot policy.

    The script only reads data through Microsoft Graph. It never creates, updates or deletes
    anything in the tenant. The optional CSV and HTML exports are written to the local disk.
    Never paste bearer tokens into the exported files or into logs.

    Delegated Microsoft Graph scopes requested by the script:
    - Policy.Read.All (security defaults and Conditional Access policies)
    - AuditLog.Read.All (only when -CorrelationId is used)

.PARAMETER CorrelationId
    Correlation ID copied from the sign-in log of the test sign-in. Must be a GUID. When this
    parameter is used, the script also requests the AuditLog.Read.All scope and returns the
    matching sign-ins with the Conditional Access policies evaluated for each of them.

.PARAMETER PolicyId
    ID of the pilot Conditional Access policy. Must be a GUID. The script warns when this
    policy is not found in the inventory. With -CorrelationId, the evaluated policies of
    each sign-in are filtered on this policy.

.PARAMETER ExportPath
    Path of a local CSV file that receives the Conditional Access policy inventory.

.PARAMETER HtmlReportPath
    Path of a local HTML file that receives a simple report: summary, policy inventory and,
    when -CorrelationId is used, the sign-in evaluation.

.PARAMETER SkipConnect
    Uses the existing Microsoft Graph session instead of calling Connect-MgGraph. The
    session must already hold Policy.Read.All and, with -CorrelationId, AuditLog.Read.All.

.EXAMPLE
    .\Get-AgentCaPilotReadiness.ps1

    Connects to Microsoft Graph with Policy.Read.All, checks security defaults and returns
    the Conditional Access policy inventory.

.EXAMPLE
    .\Get-AgentCaPilotReadiness.ps1 -ExportPath .\ca-policies.csv -HtmlReportPath .\ca-report.html

    Same inventory, exported to a local CSV file and to a local HTML report.

.EXAMPLE
    .\Get-AgentCaPilotReadiness.ps1 -CorrelationId '00000000-0000-0000-0000-000000000000' -PolicyId '11111111-1111-1111-1111-111111111111'

    Adds the sign-ins found for the test correlation ID and shows the result of the pilot
    policy for each of them.

.EXAMPLE
    $readiness = .\Get-AgentCaPilotReadiness.ps1
    $readiness.Policies | Where-Object { $_.TargetsAllUsers } | Format-Table -Property DisplayName, State, IsReportOnly

    Lists the policies that include All users. They do not automatically cover agent-user
    accounts.

.EXAMPLE
    Connect-MgGraph -Scopes 'Policy.Read.All' -NoWelcome
    .\Get-AgentCaPilotReadiness.ps1 -SkipConnect -Verbose

    Reuses an existing Microsoft Graph session and shows progress messages.

.INPUTS
    None.

.OUTPUTS
    System.Management.Automation.PSCustomObject (type name AgentCaPilot.Readiness) with the
    properties GeneratedAt, SecurityDefaultsEnabled, PolicyCount, ReportOnlyPolicyCount,
    AllUsersPolicyCount, PilotPolicyId, PilotPolicyFound, CorrelationId, Policies and SignIns.

.NOTES
    Version : 1.0.0
    Author  : Cedric Perion
    License : MIT

    The ClientApplications column serializes the condition as returned by the module.
    Depending on the SDK version, agent-specific properties can appear in additional
    properties or not appear at all: review the pilot policy in the portal.
    The correlation ID lookup can miss some non-interactive or service principal sign-ins.
    If nothing is returned, search the sign-in logs in the Microsoft Entra admin center.
    Validate the script in a test tenant first.

.LINK
    https://trivium365.com/blog/acces-conditionnel-agents-entra-principal-jeton/

.LINK
    https://jannikreinhard.com/entra-agent-conditional-access-subjects/
#>
#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Identity.SignIns, Microsoft.Graph.Reports
[CmdletBinding()]
[OutputType([System.Management.Automation.PSCustomObject])]
param(
    [Parameter()]
    [ValidatePattern('^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$')]
    [string]$CorrelationId,

    [Parameter()]
    [ValidatePattern('^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$')]
    [string]$PolicyId,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$ExportPath,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$HtmlReportPath,

    [Parameter()]
    [switch]$SkipConnect
)

function ConvertTo-JoinedText {
    <#
    .SYNOPSIS
        Joins a list of values into a single semicolon separated string.
    .PARAMETER Value
        Values to join. Null values are ignored.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter()]
        [AllowNull()]
        [object[]]$Value
    )

    if ($null -eq $Value) {
        return ''
    }
    return ((@($Value) | Where-Object { $null -ne $_ }) -join ';')
}

# 0. Connection (read-only delegated scopes)
if (-not $SkipConnect) {
    $scopes = @('Policy.Read.All')
    if ($CorrelationId) {
        $scopes += 'AuditLog.Read.All'
    }
    Write-Verbose -Message ('Connecting to Microsoft Graph with delegated scopes: {0}' -f ($scopes -join ', '))
    $null = Connect-MgGraph -Scopes $scopes -NoWelcome -ErrorAction Stop
}
else {
    Write-Verbose -Message 'Using the existing Microsoft Graph session.'
}

# 1. Security defaults
Write-Verbose -Message 'Reading the security defaults enforcement policy.'
$securityDefaults = Get-MgPolicyIdentitySecurityDefaultEnforcementPolicy -ErrorAction Stop
$securityDefaultsEnabled = [bool]$securityDefaults.IsEnabled
if ($securityDefaultsEnabled) {
    Write-Warning -Message 'Security defaults are enabled. Microsoft lists them as incompatible with Conditional Access policies for agents. Replacing them is a major change: prepare replacement policies, emergency access and rollback together and get the change approved.'
}
else {
    Write-Verbose -Message 'Security defaults are disabled.'
}

# 2. Conditional Access policy inventory
Write-Verbose -Message 'Reading Conditional Access policies.'
$policies = @(Get-MgIdentityConditionalAccessPolicy -All -ErrorAction Stop)

$policyRows = foreach ($policy in $policies) {
    $includeUsers = @($policy.Conditions.Users.IncludeUsers)
    $clientApplications = ''
    if ($null -ne $policy.Conditions.ClientApplications) {
        $clientApplications = $policy.Conditions.ClientApplications | ConvertTo-Json -Depth 6 -Compress
    }

    [pscustomobject]@{
        PSTypeName          = 'AgentCaPilot.Policy'
        DisplayName         = $policy.DisplayName
        Id                  = $policy.Id
        State               = $policy.State
        IsReportOnly        = ($policy.State -eq 'enabledForReportingButNotEnforced')
        TargetsAllUsers     = ($includeUsers -contains 'All')
        IncludeUsers        = ConvertTo-JoinedText -Value $policy.Conditions.Users.IncludeUsers
        ExcludeUsers        = ConvertTo-JoinedText -Value $policy.Conditions.Users.ExcludeUsers
        IncludeGroups       = ConvertTo-JoinedText -Value $policy.Conditions.Users.IncludeGroups
        IncludeRoles        = ConvertTo-JoinedText -Value $policy.Conditions.Users.IncludeRoles
        IncludeApplications = ConvertTo-JoinedText -Value $policy.Conditions.Applications.IncludeApplications
        ClientApplications  = $clientApplications
        BuiltInControls     = ConvertTo-JoinedText -Value $policy.GrantControls.BuiltInControls
        GrantOperator       = $policy.GrantControls.Operator
    }
}
$policyInventory = @($policyRows | Sort-Object -Property State, DisplayName)

$reportOnlyPolicies = @($policyInventory | Where-Object { $_.IsReportOnly })
$allUsersPolicies = @($policyInventory | Where-Object { $_.TargetsAllUsers })
if ($allUsersPolicies.Count -gt 0) {
    Write-Warning -Message ('{0} policy(ies) include All users. An All users assignment does not automatically cover an agent-user account: use the dedicated agent-user assignment.' -f $allUsersPolicies.Count)
}

$pilotPolicyFound = $null
if ($PolicyId) {
    $pilotPolicyFound = (@($policyInventory | Where-Object { $_.Id -eq $PolicyId }).Count -gt 0)
    if (-not $pilotPolicyFound) {
        Write-Warning -Message ('The pilot policy {0} was not found in the Conditional Access inventory.' -f $PolicyId)
    }
}

# 3. Evaluation of a test sign-in
$signInResults = @()
if ($CorrelationId) {
    Write-Verbose -Message ('Searching sign-ins for correlation ID {0}.' -f $CorrelationId)
    $signIns = @(Get-MgAuditLogSignIn -Filter "correlationId eq '$CorrelationId'" -All -ErrorAction Stop)
    if ($signIns.Count -eq 0) {
        Write-Warning -Message 'No sign-in found for this correlation ID. Non-interactive or service principal sign-ins can be missing: check the sign-in logs in the Microsoft Entra admin center.'
    }

    $signInResults = @(
        foreach ($signIn in $signIns) {
            $applied = @($signIn.AppliedConditionalAccessPolicies | Where-Object { $null -ne $_ })
            if ($PolicyId) {
                $applied = @($applied | Where-Object { $_.Id -eq $PolicyId })
            }

            $pilotPolicyEvaluated = $null
            if ($PolicyId) {
                $pilotPolicyEvaluated = ($applied.Count -gt 0)
            }

            [pscustomobject]@{
                PSTypeName              = 'AgentCaPilot.SignIn'
                CreatedDateTime         = $signIn.CreatedDateTime
                UserPrincipalName       = $signIn.UserPrincipalName
                AppDisplayName          = $signIn.AppDisplayName
                ResourceDisplayName     = $signIn.ResourceDisplayName
                ConditionalAccessStatus = $signIn.ConditionalAccessStatus
                ErrorCode               = $signIn.Status.ErrorCode
                PilotPolicyEvaluated    = $pilotPolicyEvaluated
                AppliedPolicies         = (($applied | ForEach-Object { '{0}={1}' -f $_.DisplayName, $_.Result }) -join ' | ')
            }
        }
    )
}

$readiness = [pscustomobject]@{
    PSTypeName              = 'AgentCaPilot.Readiness'
    GeneratedAt             = Get-Date
    SecurityDefaultsEnabled = $securityDefaultsEnabled
    PolicyCount             = $policyInventory.Count
    ReportOnlyPolicyCount   = $reportOnlyPolicies.Count
    AllUsersPolicyCount     = $allUsersPolicies.Count
    PilotPolicyId           = $PolicyId
    PilotPolicyFound        = $pilotPolicyFound
    CorrelationId           = $CorrelationId
    Policies                = $policyInventory
    SignIns                 = $signInResults
}

# 4. Local exports
if ($ExportPath) {
    $policyInventory | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
    Write-Verbose -Message ('Policy inventory exported to {0}' -f $ExportPath)
}

if ($HtmlReportPath) {
    $head = @(
        '<meta charset="utf-8">'
        '<title>Agent Conditional Access pilot readiness</title>'
        '<style>body{font-family:Segoe UI,Arial,sans-serif;margin:1.5em}table{border-collapse:collapse;margin-bottom:1.5em}th,td{border:1px solid #999;padding:4px 8px;text-align:left;vertical-align:top}th{background:#eee}</style>'
    ) -join [Environment]::NewLine

    $fragments = @('<h1>Agent Conditional Access pilot readiness</h1>')
    $fragments += $readiness |
        Select-Object -Property GeneratedAt, SecurityDefaultsEnabled, PolicyCount, ReportOnlyPolicyCount, AllUsersPolicyCount, PilotPolicyId, PilotPolicyFound, CorrelationId |
        ConvertTo-Html -Fragment -As List -PreContent '<h2>Summary</h2>'

    if ($policyInventory.Count -gt 0) {
        $fragments += $policyInventory |
            Select-Object -Property DisplayName, Id, State, IsReportOnly, TargetsAllUsers, IncludeUsers, ExcludeUsers, IncludeGroups, IncludeRoles, IncludeApplications, BuiltInControls, GrantOperator |
            ConvertTo-Html -Fragment -PreContent '<h2>Conditional Access policies</h2>'
    }
    else {
        $fragments += '<h2>Conditional Access policies</h2><p>No policy returned.</p>'
    }

    if ($CorrelationId) {
        if ($signInResults.Count -gt 0) {
            $fragments += $signInResults |
                Select-Object -Property CreatedDateTime, UserPrincipalName, AppDisplayName, ResourceDisplayName, ConditionalAccessStatus, ErrorCode, PilotPolicyEvaluated, AppliedPolicies |
                ConvertTo-Html -Fragment -PreContent '<h2>Test sign-in evaluation</h2>'
        }
        else {
            $fragments += '<h2>Test sign-in evaluation</h2><p>No sign-in found for this correlation ID.</p>'
        }
    }

    $html = ConvertTo-Html -Head $head -Body ($fragments -join [Environment]::NewLine)
    $html | Out-File -FilePath $HtmlReportPath -Encoding utf8
    Write-Verbose -Message ('HTML report written to {0}' -f $HtmlReportPath)
}

Write-Output -InputObject $readiness
