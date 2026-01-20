
# Requires: Microsoft Graph PowerShell SDK
# Permission: Application.Read.All

Import-Module Microsoft.Graph.Applications -ErrorAction Stop

Connect-MgGraph -Scopes "Application.Read.All" | Out-Null

# Pull apps and include passwordCredentials in the response
$apps = Get-MgApplication -All -Property "displayName,appId,passwordCredentials" |
        Where-Object { $_.PasswordCredentials -and $_.PasswordCredentials.Count -gt 0 }

$now = Get-Date

$rows = foreach ($app in $apps) {
    foreach ($s in $app.PasswordCredentials) {
        $end = [datetime]$s.EndDateTime
        [pscustomobject]@{
            AppName       = $app.DisplayName
            AppId         = $app.AppId
            SecretName    = $s.DisplayName
            KeyId         = $s.KeyId
            Expires       = $end.ToLocalTime()
            DaysRemaining = [math]::Round((($end.ToLocalTime()) - $now).TotalDays, 1)
        }
    }
}

$rows |
    Sort-Object Expires, AppName |
    Format-Table -AutoSize AppName, AppId, SecretName, KeyId, Expires, DaysRemaining

Disconnect-MgGraph | Out-Null
