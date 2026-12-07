<#
  Exports signature data (title, department, phones) for all enabled member users
  from Entra ID into users.json, which the add-in reads.

  Requires: Microsoft.Graph.Users PowerShell module
  Permission: User.Read.All (delegated or app-only)

  Run nightly (scheduled task, n8n, GitLab CI ...) and upload users.json
  next to launchevent.js on your web host.

  NOTE: users.json is readable by anyone who can reach the URL.
  It only contains directory/GAL-type info, but restrict access if that matters to you.
#>
param(
  [string]$OutFile = ".\users.json"
)

Connect-MgGraph -Scopes "User.Read.All" -NoWelcome

$users = Get-MgUser -All -Filter "accountEnabled eq true and userType eq 'Member'" `
  -Property mail,displayName,jobTitle,department,businessPhones,mobilePhone |
  Where-Object { $_.Mail }

$map = [ordered]@{}
foreach ($u in $users) {
  $map[$u.Mail.ToLower()] = [ordered]@{
    displayName = $u.DisplayName
    jobTitle    = $u.JobTitle
    department  = $u.Department
    phone       = ($u.BusinessPhones | Select-Object -First 1)
    mobile      = $u.MobilePhone
  }
}

$map | ConvertTo-Json -Depth 3 | Set-Content -Path $OutFile -Encoding UTF8
Write-Host "Wrote $($map.Count) users to $OutFile"
