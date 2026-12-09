# Overview
## What it does, in order:

- Preflight: connects, finds the person, collects their groups, lists and shared mailbox access, and shows the plan. You confirm.
- AD: disables the account, resets the password to a random one, stamps the description, removes AD groups.
- Sync: triggers a delta sync and waits until Entra ID shows the account as disabled.
- Sessions: revokes all Microsoft 365 sign-ins.
- Cloud groups: removes Microsoft 365 group membership, and steps down as owner of groups that have other owners. A group where they're the only owner is flagged for you.
- Exchange: removes distribution lists and shared mailbox permissions.
- Mailbox and license: converts to shared, gives the delegate access, removes the license.
- Optional: moves the account to a disabled-users OU and syncs again.
- Summary: lists what was done, what needs follow-up, and a reminder of manual tasks (OneDrive access, equipment, badge).


# Step 1: What this reuses

Offboarding uses the same Entra app, the same secret file, the same modules and the same onboarding-config.json as onboarding. Run it as the same Windows account on the same machine. Nothing new to install.

# Step 2: Create the offboarding script (File 5)

Save this as C:\Scripts\Invoke-EmployeeOffboarding.ps1 (Notepad, Save as type: All files).

      <#
      .SYNOPSIS
          Offboards an employee in a hybrid environment (on-prem AD + Entra ID + Exchange Online).
      
      .DESCRIPTION
          Preflight : connects to Microsoft Graph and Exchange Online, finds the person, applies safety rules
                      and collects everything they currently belong to. It then shows a PLAN and asks you to
                      type the login name to confirm. NOTHING changes before you confirm.
          Step 1    : disables the AD account, resets its password to a random one, stamps the description
                      and removes AD group memberships.
          Step 2    : triggers an Entra Connect delta sync and waits until the account shows as disabled in Entra ID.
          Step 3    : revokes all Microsoft 365 sign-in sessions.
          Step 4    : removes the user from Microsoft 365 / cloud groups, and from groups they own
                      (only when someone else also owns the group).
          Step 5    : removes the user from distribution lists and from shared mailbox permissions.
          Step 6    : converts the mailbox to a shared mailbox, gives the delegate (default: the manager)
                      Full Access, then removes the license(s).
          Step 7    : optionally moves the account to a disabled-users OU, then syncs again.
          Finish    : prints a summary and the things that still need a human.
      
          Safety rules: only accounts inside Linkorg-Users, never protected admin accounts (AdminCount = 1),
          and never the account that is running the script.
          The account is DISABLED, not deleted. Delete it by hand later, after your retention period.
      
      .EXAMPLE
          $secureSecret = Import-Clixml -Path "C:\Secrets\onboarding-secret.xml"
      
          .\Invoke-EmployeeOffboarding.ps1 -Username "jdoe" `
              -ExchangeAdminUpn "admin@linkorgnet.com" `
              -TenantId "<TENANT-ID>" -ClientId "<CLIENT-ID>" -ClientSecret $secureSecret
      #>
      
      [CmdletBinding()]
      param(
          [Parameter(Mandatory)] [string]$Username,        # the leaver's AD login name (sAMAccountName)
          [string]$MailboxDelegate,                        # AD login of who gets access to the mailbox (default: the leaver's manager)
          [string]$DisabledOU,                             # optional: OU to move the disabled account to (MUST be inside Entra Connect sync scope)
          [switch]$KeepLicense,                            # keep the license (and do not convert-and-release it)
          [switch]$NoPrompt,                               # skip the typed confirmation
      
          [Parameter(Mandatory)] [string]$TenantId,
          [Parameter(Mandatory)] [string]$ClientId,
          [Parameter(Mandatory)] [securestring]$ClientSecret,
          [string]$ExchangeAdminUpn,
      
          [string]$SyncServer      = "DCM-01",
          [string]$LogPath         = "C:\Logs\Offboarding",
          [string]$TeamsWebhookUrl = $null
      )
      
      $ErrorActionPreference = "Stop"
      
      # ---------------- SETTINGS ----------------
      $BaseOU = "OU=Linkorg-Users,DC=corp,DC=linkorgnet,DC=com"
      
      # ---------------- LOGGING ----------------
      New-Item -ItemType Directory -Path $LogPath -Force | Out-Null
      $logFile = Join-Path $LogPath ("Offboard_{0}_{1}.log" -f $Username, (Get-Date -Format "yyyyMMdd_HHmmss"))
      
      function Write-Log {
          param([string]$Message, [string]$Level = "INFO")
          $line = "[{0}] [{1}] {2}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Level, $Message
          $color = switch ($Level) { "ERROR" { "Red" } "WARN" { "Yellow" } default { "Gray" } }
          Write-Host $line -ForegroundColor $color
          Add-Content -Path $logFile -Value $line
      }
      
      function Send-TeamsAlert {
          param([string]$Text, [string]$Color = "00FF00")
          if (-not $TeamsWebhookUrl) { return }
          $body = @{
              "@type"    = "MessageCard"
              "@context" = "http://schema.org/extensions"
              themeColor = $Color
              title      = "Offboarding Automation"
              text       = $Text
          } | ConvertTo-Json -Depth 4
          try { Invoke-RestMethod -Uri $TeamsWebhookUrl -Method Post -Body $body -ContentType "application/json" | Out-Null }
          catch { Write-Log "Teams notification failed: $($_.Exception.Message)" "WARN" }
      }
      
      function Format-Names {
          param($Items)
          $list = @($Items | Where-Object { $_ })
          if ($list.Count -eq 0) { return "(none)" }
          return ($list -join "; ")
      }
      
      function Get-GraphList {
          param([string]$Uri)
          $all = @()
          $next = $Uri
          while ($next) {
              $page = Invoke-MgGraphRequest -Method GET -Uri $next
              $all += @($page.value)
              $next = $page.'@odata.nextLink'
          }
          return @($all)
      }
      
      function Start-DeltaSync {
          $block = { Import-Module ADSync; Start-ADSyncSyncCycle -PolicyType Delta | Out-Null }
          try {
              if ($SyncServer -ieq $env:COMPUTERNAME -or $SyncServer -ieq "localhost") { & $block }
              else { Invoke-Command -ComputerName $SyncServer -ScriptBlock $block }
              Write-Log "Delta sync triggered on $SyncServer."
          } catch {
              Write-Log "Could not trigger the delta sync ($($_.Exception.Message)). The normal sync cycle will pick the change up." "WARN"
          }
      }
      
      $done      = New-Object System.Collections.Generic.List[string]
      $problems  = New-Object System.Collections.Generic.List[string]
      $adChanged = $false
      
      try {
          Import-Module ActiveDirectory -ErrorAction Stop
          Add-Type -AssemblyName System.Web
          Write-Log "Starting offboarding for login name '$Username'"
      
          # ==================================================================
          # PREFLIGHT: connect, find the person, collect their memberships
          # ==================================================================
          Write-Log "Connecting to Microsoft Graph..."
          $graphCred = New-Object System.Management.Automation.PSCredential($ClientId, $ClientSecret)
          Connect-MgGraph -TenantId $TenantId -ClientSecretCredential $graphCred -NoWelcome
      
          Write-Log "Connecting to Exchange Online (a sign-in window will appear)..."
          Import-Module ExchangeOnlineManagement -ErrorAction Stop
          if ($ExchangeAdminUpn) { Connect-ExchangeOnline -UserPrincipalName $ExchangeAdminUpn -ShowBanner:$false }
          else                   { Connect-ExchangeOnline -ShowBanner:$false }
      
          $safeName = $Username -replace "'", "''"
          $adUser = Get-ADUser -Filter "SamAccountName -eq '$safeName'" -Properties DisplayName, UserPrincipalName, Manager, Enabled, AdminCount, Description -ErrorAction SilentlyContinue
          if (-not $adUser) { throw "No AD user has the login name '$Username'." }
          $upn = $adUser.UserPrincipalName
      
          $blockers = @()
          if ($adUser.DistinguishedName -notlike "*,$BaseOU") {
              $blockers += "This account is not inside $BaseOU (it is in $($adUser.DistinguishedName)). Refusing for safety."
          }
          if ($adUser.AdminCount -eq 1) {
              $blockers += "This is (or was) a protected admin account (AdminCount = 1). Refusing for safety."
          }
          if ($adUser.SamAccountName -ieq $env:USERNAME) {
              $blockers += "You cannot offboard the account you are running this script as."
          }
      
          $entraUser = $null
          try { $entraUser = Get-MgUser -Filter "userPrincipalName eq '$upn'" -Property Id, DisplayName, AccountEnabled, AssignedLicenses -ErrorAction Stop | Select-Object -First 1 }
          catch { $entraUser = $null }
          if (-not $entraUser) { $blockers += "$upn was not found in Entra ID. Check that it has synced." }
      
          $delegate = $null
          try {
              if ($MailboxDelegate)  { $delegate = Get-ADUser -Identity $MailboxDelegate -Properties UserPrincipalName -ErrorAction Stop }
              elseif ($adUser.Manager) { $delegate = Get-ADUser -Identity $adUser.Manager -Properties UserPrincipalName -ErrorAction Stop }
          } catch { $blockers += "The mailbox delegate was not found in AD: $MailboxDelegate" }
      
          if ($DisabledOU) {
              try { Get-ADOrganizationalUnit -Identity $DisabledOU -ErrorAction Stop | Out-Null }
              catch { $blockers += "The disabled-users OU was not found: $DisabledOU" }
          }
      
          if ($blockers.Count -gt 0) {
              throw ("Preflight failed. NOTHING was changed. Fix these and run again:`n - " + ($blockers -join "`n - "))
          }
      
          $uid = $entraUser.Id
      
          # Mailbox
          $mbx = $null
          try { $mbx = Get-Mailbox -Identity $upn -ErrorAction Stop } catch { $mbx = $null }
      
          # Cloud groups the user is a member of
          $memberUri = "https://graph.microsoft.com/v1.0/users/$uid/memberOf/microsoft.graph.group" + '?$select=id,displayName,mail,groupTypes,mailEnabled,securityEnabled,onPremisesSyncEnabled'
          $allGroups   = @(Get-GraphList -Uri $memberUri)
          $cloudGroups = @()
          $skipGroups  = @()
          foreach ($g in $allGroups) {
              $types = @($g.groupTypes)
              if ($g.onPremisesSyncEnabled -eq $true) { $skipGroups += "$($g.displayName) (managed in AD)" }
              elseif ($types -contains "DynamicMembership") { $skipGroups += "$($g.displayName) (dynamic, automatic)" }
              elseif (($types -contains "Unified") -or (-not $g.mailEnabled)) { $cloudGroups += $g }
              # mail-enabled groups that are not Microsoft 365 groups are distribution lists: handled through Exchange below
          }
      
          # Groups the user owns
          $ownedUri  = "https://graph.microsoft.com/v1.0/users/$uid/ownedObjects/microsoft.graph.group" + '?$select=id,displayName,mail'
          $ownedList = @(Get-GraphList -Uri $ownedUri)
          $ownedInfo = @()
          foreach ($o in $ownedList) {
              $ownerUri = "https://graph.microsoft.com/v1.0/groups/$($o.id)/owners" + '?$select=id'
              $owners   = @(Get-GraphList -Uri $ownerUri)
              $others   = @($owners | Where-Object { $_.id -ne $uid })
              $ownedInfo += [pscustomobject]@{ Id = $o.id; Name = $o.displayName; OtherOwners = $others.Count }
          }
      
          # Distribution lists
          $dls = @()
          if ($mbx) {
              $dnSafe = $mbx.DistinguishedName -replace "'", "''"
              $dls = @(Get-DistributionGroup -ResultSize Unlimited -Filter "Members -eq '$dnSafe'" -ErrorAction Stop)
          }
      
          # Shared mailbox permissions
          $sharedAccess = @()
          $sharedBoxes  = @(Get-Mailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited -ErrorAction Stop)
          foreach ($sm in $sharedBoxes) {
              $full = $false
              $sendAs = $false
              try {
                  if (Get-MailboxPermission -Identity $sm.Identity -User $upn -ErrorAction Stop | Where-Object { $_.AccessRights -contains "FullAccess" -and -not $_.Deny }) { $full = $true }
              } catch { }
              try {
                  if (Get-RecipientPermission -Identity $sm.Identity -Trustee $upn -ErrorAction Stop | Where-Object { $_.AccessRights -contains "SendAs" }) { $sendAs = $true }
              } catch { }
              if ($full -or $sendAs) {
                  $sharedAccess += [pscustomobject]@{ Mailbox = "$($sm.PrimarySmtpAddress)"; Identity = $sm.Identity; FullAccess = $full; SendAs = $sendAs }
              }
          }
      
          # AD groups (everything except the primary group)
          $adGroups = @(Get-ADPrincipalGroupMembership -Identity $adUser | Where-Object { $_.Name -ne "Domain Users" })
      
          # Direct reports
          $dnSafeAd = $adUser.DistinguishedName -replace "'", "''"
          $reports  = @(Get-ADUser -Filter "Manager -eq '$dnSafeAd'" -ErrorAction SilentlyContinue)
      
          # Licenses
          $skuIds = @($entraUser.AssignedLicenses | ForEach-Object { $_.SkuId })
      
          # Plain lists of names, used in the log and in the plan
          $adGroupNames    = @($adGroups    | ForEach-Object { $_.Name })
          $cloudGroupNames = @($cloudGroups | ForEach-Object { $_.displayName })
          $ownedNames      = @($ownedInfo   | ForEach-Object { $_.Name })
          $stepDownNames   = @($ownedInfo   | Where-Object { $_.OtherOwners -gt 0 } | ForEach-Object { $_.Name })
          $dlNames         = @($dls         | ForEach-Object { [string]$_.PrimarySmtpAddress })
          $sharedNames     = @($sharedAccess | ForEach-Object { $_.Mailbox })
          $reportNames     = @($reports     | ForEach-Object { $_.Name })
      
          # Record the "before" state in the log (useful if anything has to be put back)
          Write-Log "BEFORE STATE for $upn"
          Write-Log "  AD groups        : $(Format-Names $adGroupNames)"
          Write-Log "  Cloud groups     : $(Format-Names $cloudGroupNames)"
          Write-Log "  Owned groups     : $(Format-Names $ownedNames)"
          Write-Log "  Distribution lists: $(Format-Names $dlNames)"
          Write-Log "  Shared mailboxes : $(Format-Names $sharedNames)"
          Write-Log "  License SkuIds   : $(Format-Names $skuIds)"
      
          # ==================================================================
          # THE PLAN
          # ==================================================================
          $delegateText = "(nobody - no manager is set, so nobody gets mailbox access)"
          if ($delegate) { $delegateText = "$($delegate.Name) ($($delegate.SamAccountName))" }
          $licenseText = "remove $($skuIds.Count) license(s) after the mailbox is converted"
          if ($KeepLicense)           { $licenseText = "keep (you asked for -KeepLicense)" }
          elseif ($skuIds.Count -eq 0) { $licenseText = "(no license assigned)" }
          $mailboxText = "convert to a shared mailbox; $delegateText gets Full Access (not auto-mapped)"
          if (-not $mbx) { $mailboxText = "(no mailbox found - skipped)" }
          $moveText = "(stay where it is)"
          if ($DisabledOU) { $moveText = "move to $DisabledOU" }
      
          Write-Host ""
          Write-Host "==================== OFFBOARDING PLAN ====================" -ForegroundColor Cyan
          Write-Host " Person        : $($adUser.DisplayName) ($Username)   $upn"
          Write-Host " Account now   : $(if ($adUser.Enabled) { 'Enabled' } else { 'Already disabled' })"
          Write-Host " Located in    : $($adUser.DistinguishedName)"
          Write-Host ""
          Write-Host " WILL DO:" -ForegroundColor Yellow
          Write-Host "  1. Disable the AD account and set a random password"
          Write-Host "  2. Remove AD groups          : $(Format-Names $adGroupNames)"
          Write-Host "  3. Revoke all Microsoft 365 sign-in sessions"
          Write-Host "  4. Remove cloud groups       : $(Format-Names $cloudGroupNames)"
          Write-Host "     Step down as owner of     : $(Format-Names $stepDownNames)"
          Write-Host "  5. Remove distribution lists : $(Format-Names $dlNames)"
          Write-Host "     Remove shared mailbox access: $(Format-Names $sharedNames)"
          Write-Host "  6. Mailbox                   : $mailboxText"
          Write-Host "     License                   : $licenseText"
          Write-Host "  7. AD location               : $moveText"
          $manual = @()
          foreach ($o in $ownedInfo) { if ($o.OtherOwners -eq 0) { $manual += "Sole owner of group '$($o.Name)': assign a new owner" } }
          if ($reports.Count -gt 0)  { $manual += "$($reports.Count) direct report(s) still list this person as manager: $(Format-Names $reportNames)" }
          if ($skipGroups.Count -gt 0) { $manual += "Groups that cannot be changed here: $(Format-Names $skipGroups)" }
          if ($manual.Count -gt 0) {
              Write-Host ""
              Write-Host " NEEDS A HUMAN AFTERWARDS:" -ForegroundColor Yellow
              foreach ($m in $manual) { Write-Host "   ! $m" -ForegroundColor Yellow }
          }
          if ($DisabledOU) {
              Write-Host ""
              Write-Host " WARNING: $DisabledOU must be inside the Entra Connect sync scope." -ForegroundColor Red
              Write-Host "          If it is not, the cloud account (and its mailbox) is deleted at the next sync." -ForegroundColor Red
          }
          Write-Host "==========================================================" -ForegroundColor Cyan
      
          if (-not $NoPrompt) {
              $answer = Read-Host "Type the login name '$Username' to confirm, or press Enter to cancel"
              if ($answer.Trim() -ne $Username) {
                  Write-Log "Cancelled. Nothing was changed."
                  return
              }
          }
      
          # ==================================================================
          # STEP 1: Disable the AD account
          # ==================================================================
          Disable-ADAccount -Identity $adUser -ErrorAction Stop
          $adChanged = $true
          Write-Log "AD account disabled."
          $done.Add("AD account disabled")
      
          try {
              $randomPwd = [System.Web.Security.Membership]::GeneratePassword(24, 6)
              Set-ADAccountPassword -Identity $adUser -Reset -NewPassword (ConvertTo-SecureString $randomPwd -AsPlainText -Force) -ErrorAction Stop
              Write-Log "Password reset to a random value."
              $done.Add("Password reset to a random value")
          } catch {
              Write-Log "FAILED to reset the password: $($_.Exception.Message)" "WARN"
              $problems.Add("Password reset")
          }
      
          try {
              $stamp = "Disabled by automation on {0}. Previous description: {1}" -f (Get-Date -Format "yyyy-MM-dd"), $adUser.Description
              Set-ADUser -Identity $adUser -Description $stamp -ErrorAction Stop
          } catch {
              Write-Log "Could not update the description: $($_.Exception.Message)" "WARN"
          }
      
          foreach ($grp in $adGroups) {
              try {
                  Remove-ADGroupMember -Identity $grp -Members $adUser -Confirm:$false -ErrorAction Stop
                  Write-Log "Removed from AD group: $($grp.Name)"
                  $done.Add("AD group removed: $($grp.Name)")
              } catch {
                  Write-Log "FAILED to remove from AD group $($grp.Name): $($_.Exception.Message)" "WARN"
                  $problems.Add("AD group: $($grp.Name)")
              }
          }
      
          # ==================================================================
          # STEP 2: Sync and wait until Entra ID shows the account as disabled
          # ==================================================================
          Start-DeltaSync
          $tries = 0
          $disabledInEntra = $false
          do {
              $tries++
              Start-Sleep -Seconds 30
              $chk = Get-MgUser -UserId $uid -Property AccountEnabled -ErrorAction Stop
              if ($chk.AccountEnabled -eq $false) { $disabledInEntra = $true }
              else { Write-Log "Waiting for the disabled state to reach Entra ID ($tries/20)..." }
          } until ($disabledInEntra -or $tries -ge 20)
      
          if ($disabledInEntra) {
              Write-Log "Account shows as disabled in Entra ID."
              $done.Add("Account disabled in Entra ID")
          } else {
              Write-Log "The disabled state has not reached Entra ID yet. Check Entra Connect health." "WARN"
              $problems.Add("The disabled state has not reached Entra ID yet - check sync")
          }
      
          # ==================================================================
          # STEP 3: Revoke sign-in sessions
          # ==================================================================
          try {
              Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$uid/revokeSignInSessions" | Out-Null
              Write-Log "Sign-in sessions revoked."
              $done.Add("Sign-in sessions revoked")
          } catch {
              Write-Log "FAILED to revoke sign-in sessions: $($_.Exception.Message)" "WARN"
              $problems.Add("Revoke sign-in sessions")
          }
      
          # ==================================================================
          # STEP 4: Cloud groups and group ownership (Graph)
          # ==================================================================
          foreach ($g in $cloudGroups) {
              try {
                  $memberRef = ("https://graph.microsoft.com/v1.0/groups/{0}/members/{1}" -f $g.id, $uid) + '/$ref'
                  Invoke-MgGraphRequest -Method DELETE -Uri $memberRef | Out-Null
                  Write-Log "Removed from group: $($g.displayName)"
                  $done.Add("Group removed: $($g.displayName)")
              } catch {
                  Write-Log "FAILED to remove from group $($g.displayName): $($_.Exception.Message)" "WARN"
                  $problems.Add("Group: $($g.displayName)")
              }
          }
      
          foreach ($o in $ownedInfo) {
              if ($o.OtherOwners -gt 0) {
                  try {
                      $ownerRef = ("https://graph.microsoft.com/v1.0/groups/{0}/owners/{1}" -f $o.Id, $uid) + '/$ref'
                      Invoke-MgGraphRequest -Method DELETE -Uri $ownerRef | Out-Null
                      Write-Log "Removed as owner of group: $($o.Name)"
                      $done.Add("Owner removed: $($o.Name)")
                  } catch {
                      Write-Log "FAILED to remove as owner of $($o.Name): $($_.Exception.Message)" "WARN"
                      $problems.Add("Owner of group: $($o.Name)")
                  }
              } else {
                  $problems.Add("Sole owner of group '$($o.Name)' - assign a new owner")
              }
          }
      
          # ==================================================================
          # STEP 5: Distribution lists and shared mailbox access (Exchange Online)
          # ==================================================================
          foreach ($dl in $dls) {
              $dlName = "$($dl.PrimarySmtpAddress)"
              if ($dl.IsDirSynced) {
                  Write-Log "Distribution list $dlName is managed in AD - skipped." "WARN"
                  $problems.Add("Distribution list managed in AD: $dlName")
                  continue
              }
              try {
                  Remove-DistributionGroupMember -Identity $dl.Identity -Member $upn -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop
                  Write-Log "Removed from distribution list: $dlName"
                  $done.Add("Distribution list removed: $dlName")
              } catch {
                  Write-Log "FAILED to remove from distribution list ${dlName}: $($_.Exception.Message)" "WARN"
                  $problems.Add("Distribution list: $dlName")
              }
          }
      
          foreach ($s in $sharedAccess) {
              try {
                  if ($s.FullAccess) { Remove-MailboxPermission -Identity $s.Identity -User $upn -AccessRights FullAccess -InheritanceType All -Confirm:$false -ErrorAction Stop }
                  if ($s.SendAs)     { Remove-RecipientPermission -Identity $s.Identity -Trustee $upn -AccessRights SendAs -Confirm:$false -ErrorAction Stop }
                  Write-Log "Removed access to shared mailbox: $($s.Mailbox)"
                  $done.Add("Shared mailbox access removed: $($s.Mailbox)")
              } catch {
                  Write-Log "FAILED to remove access to shared mailbox $($s.Mailbox): $($_.Exception.Message)" "WARN"
                  $problems.Add("Shared mailbox access: $($s.Mailbox)")
              }
          }
      
          # ==================================================================
          # STEP 6: Mailbox -> shared mailbox, delegate access, then licenses
          # ==================================================================
          $converted = $false
          if ($mbx) {
              if ("$($mbx.RecipientTypeDetails)" -eq "SharedMailbox") {
                  $converted = $true
                  Write-Log "The mailbox is already a shared mailbox."
              } else {
                  try {
                      Set-Mailbox -Identity $upn -Type Shared -ErrorAction Stop
                      Write-Log "Converting the mailbox to a shared mailbox..."
                      $cTries = 0
                      do {
                          $cTries++
                          Start-Sleep -Seconds 15
                          $mbx2 = Get-Mailbox -Identity $upn -ErrorAction Stop
                          if ("$($mbx2.RecipientTypeDetails)" -eq "SharedMailbox") { $converted = $true }
                      } until ($converted -or $cTries -ge 20)
                  } catch {
                      Write-Log "FAILED to convert the mailbox: $($_.Exception.Message)" "WARN"
                  }
                  if ($converted) {
                      Write-Log "Mailbox converted to a shared mailbox."
                      $done.Add("Mailbox converted to a shared mailbox")
                  } else {
                      $problems.Add("Mailbox was not confirmed as a shared mailbox")
                  }
              }
      
              if ($converted -and $delegate -and $delegate.UserPrincipalName) {
                  try {
                      Add-MailboxPermission -Identity $upn -User $delegate.UserPrincipalName -AccessRights FullAccess -InheritanceType All -AutoMapping $false -Confirm:$false -ErrorAction Stop | Out-Null
                      Write-Log "Gave Full Access to the mailbox to $($delegate.UserPrincipalName)."
                      $done.Add("Mailbox access given to $($delegate.UserPrincipalName)")
                  } catch {
                      Write-Log "FAILED to give mailbox access to $($delegate.UserPrincipalName): $($_.Exception.Message)" "WARN"
                      $problems.Add("Mailbox access for $($delegate.UserPrincipalName)")
                  }
              }
          }
      
          if ($KeepLicense) {
              Write-Log "License kept, as requested."
          } elseif ($skuIds.Count -eq 0) {
              Write-Log "No license to remove."
          } elseif ($mbx -and -not $converted) {
              Write-Log "License NOT removed: the mailbox was not confirmed as shared, and removing the license first could delete the mailbox after 30 days." "WARN"
              $problems.Add("License kept because the mailbox is not shared yet - convert it, then remove the license")
          } else {
              $removed = $false
              for ($i = 1; $i -le 6 -and -not $removed; $i++) {
                  try {
                      Set-MgUserLicense -UserId $uid -AddLicenses @() -RemoveLicenses $skuIds -ErrorAction Stop | Out-Null
                      $removed = $true
                  } catch {
                      Write-Log "License removal attempt $i/6 failed: $($_.Exception.Message)" "WARN"
                      if ($i -lt 6) { Start-Sleep -Seconds 15 }
                  }
              }
              if ($removed) {
                  Write-Log "License(s) removed."
                  $done.Add("License(s) removed")
              } else {
                  $problems.Add("License removal - remove it by hand")
              }
          }
      
          # ==================================================================
          # STEP 7: Optional move to the disabled-users OU
          # ==================================================================
          if ($DisabledOU) {
              try {
                  Move-ADObject -Identity $adUser.DistinguishedName -TargetPath $DisabledOU -ErrorAction Stop
                  Write-Log "Moved the AD account to $DisabledOU."
                  $done.Add("Moved to $DisabledOU")
                  Start-DeltaSync
              } catch {
                  Write-Log "FAILED to move the AD account: $($_.Exception.Message)" "WARN"
                  $problems.Add("Move to $DisabledOU")
              }
          }
      
          # ==================================================================
          # FINISH
          # ==================================================================
          Write-Log "Offboarding finished for $upn. Done: $($done.Count). Problems: $($problems.Count)."
          foreach ($m in $manual) { $problems.Add($m) }
      
          if ($problems.Count -gt 0) {
              Send-TeamsAlert -Text "OFFBOARDING DONE, FOLLOW-UP NEEDED: $($adUser.DisplayName) ($upn). Items: $($problems -join '; ')" -Color "FFA500"
          } else {
              Send-TeamsAlert -Text "OFFBOARDING COMPLETE: $($adUser.DisplayName) ($upn)."
          }
      
          Write-Host ""
          Write-Host "================== OFFBOARDING SUMMARY ==================" -ForegroundColor Cyan
          Write-Host " $($adUser.DisplayName) ($upn)"
          Write-Host " Done:"
          foreach ($d in $done) { Write-Host "   + $d" -ForegroundColor Green }
          if ($problems.Count -gt 0) {
              Write-Host " NEEDS MANUAL FOLLOW-UP:" -ForegroundColor Yellow
              foreach ($p in $problems) { Write-Host "   ! $p" -ForegroundColor Yellow }
          }
          Write-Host " Always do by hand:"
          Write-Host "   - OneDrive: give the manager access (Microsoft 365 admin center > Users > the person > OneDrive)"
          Write-Host "   - Collect equipment and deactivate the building badge"
          Write-Host "   - Remove the person from any app that has its own login"
          Write-Host " Log file: $logFile"
          Write-Host "=========================================================" -ForegroundColor Cyan
      }
      catch {
          Write-Log "OFFBOARDING FAILED: $($_.Exception.Message)" "ERROR"
          if ($adChanged) {
              Write-Log "NOTE: the AD account was already disabled before the failure. Read the log to see what was and was not done." "WARN"
          }
          Send-TeamsAlert -Text "OFFBOARDING FAILED for '$Username'. Error: $($_.Exception.Message)" -Color "FF0000"
          throw
      }
      finally {
          try { Disconnect-MgGraph | Out-Null } catch { }
          try { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } catch { }
      }

# Step 3: Create the launcher (File 6)

      Save this as C:\Scripts\Start-Offboarding.ps1:
      
      <#
      .SYNOPSIS
          Helps you pick the leaver, then runs Invoke-EmployeeOffboarding.ps1.
          That script shows a plan and asks you to type the login name before it changes anything.
          Settings come from C:\Scripts\onboarding-config.json
      #>
      
      $ErrorActionPreference = "Stop"
      try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force } catch { }
      
      $configPath = "C:\Scripts\onboarding-config.json"
      if (-not (Test-Path $configPath)) { throw "Config file not found: $configPath" }
      $cfg = Get-Content -Path $configPath -Raw | ConvertFrom-Json
      if (-not $cfg.OffboardingScript) { throw "Add the OffboardingScript line to onboarding-config.json first." }
      
      function Read-Required {
          param([string]$Prompt)
          do { $value = (Read-Host $Prompt).Trim() } until ($value)
          return $value
      }
      
      Write-Host ""
      Write-Host "=== Employee offboarding ===" -ForegroundColor Cyan
      
      # ---------------- find the person ----------------
      do {
          $term = Read-Required "Part of the person's name or login"
          $safe = $term -replace "'", "''"
          $found = @(Get-ADUser -SearchBase $cfg.BaseOU -Filter "Name -like '*$safe*' -or SamAccountName -like '*$safe*'" -Properties Department, Title, Enabled | Sort-Object Name)
          if ($found.Count -eq 0) { Write-Host "  No one found. Try again." -ForegroundColor Yellow }
      } until ($found.Count -gt 0)
      
      Write-Host ""
      for ($i = 0; $i -lt $found.Count; $i++) {
          $u = $found[$i]
          $state = "enabled"
          if (-not $u.Enabled) { $state = "ALREADY DISABLED" }
          Write-Host ("  {0}) {1}  [{2}]  {3} / {4}  ({5})" -f ($i + 1), $u.Name, $u.SamAccountName, $u.Department, $u.Title, $state)
      }
      do {
          $n = 0
          $pick = Read-Host "Number of the person leaving"
          $ok = [int]::TryParse($pick, [ref]$n) -and $n -ge 1 -and $n -le $found.Count
          if (-not $ok) { Write-Host "  Please type a number from the list." -ForegroundColor Yellow }
      } until ($ok)
      $leaver = $found[$n - 1]
      
      # ---------------- who gets the mailbox ----------------
      $delegate = ""
      do {
          $answer = (Read-Host "Who should get access to the mailbox? Type their AD login, or press Enter to use the manager").Trim()
          if (-not $answer) { $ok = $true }
          else {
              $safeD = $answer -replace "'", "''"
              $d = Get-ADUser -Filter "SamAccountName -eq '$safeD'" -ErrorAction SilentlyContinue
              if ($d) { $delegate = $answer; $ok = $true; Write-Host "  Mailbox access goes to: $($d.Name)" }
              else { $ok = $false; Write-Host "  Not found in AD. Try again, or press Enter to use the manager." -ForegroundColor Yellow }
          }
      } until ($ok)
      
      $keep = Read-Host "Keep the Microsoft 365 license? (Y/N, press Enter for N)"
      
      # ---------------- run the offboarding script ----------------
      $params = @{
          Username     = $leaver.SamAccountName
          TenantId     = $cfg.TenantId
          ClientId     = $cfg.ClientId
          ClientSecret = (Import-Clixml -Path $cfg.SecretPath)
      }
      if ($delegate)             { $params.MailboxDelegate  = $delegate }
      if ($cfg.DisabledOU)       { $params.DisabledOU       = $cfg.DisabledOU }
      if ($cfg.ExchangeAdminUpn) { $params.ExchangeAdminUpn = $cfg.ExchangeAdminUpn }
      if ($keep -match '^[Yy]')  { $params.KeepLicense      = $true }
      
      & $cfg.OffboardingScript @params

# Step 4: Add two lines to the settings file

Open C:\Scripts\onboarding-config.json. Right after the "ListName": "Onboarding Requests", line, add these two lines, keeping the commas and the double backslashes:

      "OffboardingScript": "C:\\Scripts\\Invoke-EmployeeOffboarding.ps1",
      "DisabledOU": "",

- Leave "DisabledOU" empty for now (see Step 8). Check the file is still valid:

      Get-Content C:\Scripts\onboarding-config.json -Raw | ConvertFrom-Json

- An error means a missing or extra comma or quote.
      
# Step 5: Check both files for typos      

    foreach ($f in "C:\Scripts\Invoke-EmployeeOffboarding.ps1","C:\Scripts\Start-Offboarding.ps1") {
      $errs=$null; [void][System.Management.Automation.Language.Parser]::ParseFile($f,[ref]$null,[ref]$errs)
      "$f : $($errs.Count) error(s)"
      $errs | Select-Object @{n='Line';e={$_.Extent.StartLineNumber}}, Message | Format-Table -Wrap
    }

  Both should say 0 error(s). If not, paste the output here.


# Step 6: Test with a dummy user

Never try it on a real leaver first.

- Create a test person with memberships. Run C:\Scripts\Start-Onboarding.ps1 with a fresh first initial (for example "Qest Offboard"), and pick at least one Microsoft 365 group, one shared mailbox and the default Employees list. Wait for it to finish.
- Offboard them. In an admin PowerShell, as the same account:
  
      powershell
      C:\Scripts\Start-Offboarding.ps1

Search for "qest", pick the number, and press Enter at the mailbox question (the manager gets access) and at the license question.
<img width="1280" height="950" alt="image" src="https://github.com/user-attachments/assets/fd7ab7ef-d617-414a-ac5a-dcadf1b2905e" />

- Read the plan carefully. It lists every group, list and shared mailbox it found and will remove. Type the login name to confirm. An Exchange sign-in window appears at the start, and the run takes roughly 5 to 10 minutes.
- Verify:
  
  - Active Directory: the account is disabled, and any AD groups are gone.
  - Entra admin center, Users: the user shows sign-in blocked or disabled, with no licenses.
  - Exchange admin center, Shared mailboxes: the mailbox is now listed there.
  - Manager's access: the manager can open it in Outlook on the web (Open another mailbox).
  - Memberships: the test user is gone from the groups, the Employees list and the shared mailbox.
  - Log: C:\Logs\Offboarding\Offboard_<login>_<time>.log shows the before state and no ERROR lines.

- Clean up the test user by deleting the account in AD and running Start-ADSyncSyncCycle -PolicyType Delta on the sync server. Deleting the user also removes its shared mailbox after the usual 30-day retention.
<img width="852" height="767" alt="image" src="https://github.com/user-attachments/assets/9221bf84-76d1-4a8a-8716-4a35377f12b6" />

# Step 7: Everyday use

    powershell
    C:\Scripts\Start-Offboarding.ps1

Read the plan every time. Then do the manual items it lists at the end: OneDrive access for the manager, equipment and badge, and any app that has its own login.
<img width="885" height="344" alt="image" src="https://github.com/user-attachments/assets/2d6fe6ce-973d-4c9d-a1a3-713e82c1d6ce" />


# Step 8: Optional, move leavers to a Disabled OU

Wait on this until the basic flow works. If you point DisabledOU at an OU that is outside the Entra Connect sync scope, the next sync deletes the cloud account and its mailbox. To do it safely:

- Create an OU such as OU=Disabled,OU=Linkorg-Users,DC=corp,DC=linkorgnet,DC=com.
- In Entra Connect, go to Configure > Customize synchronization options > Domain and OU filtering, and make sure that OU is ticked.
- Offboard a dummy user with the setting turned on, and confirm the user and its shared mailbox still exist in Entra and Exchange after the sync.
- Only then set "DisabledOU" in the config to that OU's full path (with double backslashes only where a path has them; an OU path has none).

The plan screen shows a red warning whenever DisabledOU is set.


If something goes wrong

| Message	| Meaning and fix |
|---|---|
| "Refusing for safety" |	The account is outside Linkorg-Users, is a protected admin account, or is the one you're logged in as. This is by design. |
| "was not found in Entra ID" |	The user hasn't synced yet. Run a delta sync and retry.|
| "Insufficient privileges" while reading groups or owners |	The Entra app needs Directory.Read.All (Application) in addition to its current permissions. Add it, click Grant admin consent, and run again. |
| "Mailbox was not confirmed as a shared mailbox"	| The license was kept on purpose. Convert it in the Exchange admin center, then remove the license. |
| "The disabled state has not reached Entra ID yet" |	Check Entra Connect sync health. Sessions are still revoked, but check that the account really is blocked. |
| "Sole owner of group ... | "	Assign a new owner, because removing the only owner would orphan the group. |
| "Key not valid for use in specified state" |	Run as the same account and machine as before, or recreate the secret file. |
