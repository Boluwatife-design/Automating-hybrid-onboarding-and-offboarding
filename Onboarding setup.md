

# 1. Register a free Entra ID app (one-time setup)

- Go to entra.microsoft.com → Identity > Applications > App registrations > New registration
- Name it something like Onboarding-Automation, click Register
- Note the Application (client) ID and Directory (tenant) ID shown on the overview page

<img width="1187" height="726" alt="image" src="https://github.com/user-attachments/assets/5547f95c-7c6b-4876-ad58-bf92bb2dbe0e" />


# 2. Grant it permissions

- In the app, go to API permissions > Add a permission > Microsoft Graph > Application permissions
- Add: User.ReadWrite.All, Group.ReadWrite.All
- Click Grant admin consent (needs a Global Admin)

<img width="1794" height="648" alt="image" src="https://github.com/user-attachments/assets/a2247aa2-c8a6-41d9-bdce-7570108e66e7" />
<img width="233" height="843" alt="image" src="https://github.com/user-attachments/assets/62d25640-5319-4c0d-bce5-c2e8b8214828" />
<img width="310" height="449" alt="image" src="https://github.com/user-attachments/assets/4868853e-29f4-4967-91f6-b0767676711b" />


# 3. Create a client secret

- Go to Certificates & secrets > New client secret
- Copy the secret value immediately (you won’t see it again) — store it securely 

<img width="1260" height="637" alt="image" src="https://github.com/user-attachments/assets/8f4b249e-c165-49a1-8f2b-ba1a585f182c" />

# 4. Store the client secret

- Run this in PowerShell as the same account, on the same machine, that will run the script:
  
      New-Item -ItemType Directory -Path C:\Secrets -Force
      Read-Host "Paste client secret" -AsSecureString | Export-Clixml -Path "C:\Secrets\onboarding-secret.xml"
  
The file is encrypted to that account and machine. It cannot be copied to another machine or opened by another account.
- If you no longer have the secret value (Entra only shows it once), create a new one: app registration, then Certificates & secrets, then New client secret, and copy the value immediately.

# 5. Get your license SKU ID

    Connect-MgGraph -Scopes "Organization.Read.All"
    Get-MgSubscribedSku | Select-Object SkuPartNumber, SkuId, ConsumedUnits

- O365_BUSINESS_ESSENTIALS = Business Basic
- O365_BUSINESS_PREMIUM = Business Standard

Copy the SkuId for the plan new hires should receive

# 6. Prep the machine that will run the script

- Install RSAT: 

      Add-WindowsFeature RSAT-AD-PowerShell (on a server) or via Windows Optional Features (on a PC)

- Install the Graph module: 

      Install-Module Microsoft.Graph -Scope AllUsers
Close PowerShell and open a fresh admin window after installing the Graph module (see Troubleshooting).
<img width="1598" height="215" alt="image" src="https://github.com/user-attachments/assets/debbde4b-fbcf-4f73-80ed-c4e686176c68" />

# 7. Configure the script
- Save the script as C:\Scripts\New-EmployeeOnboarding.ps1 and set:


                        <#
      .SYNOPSIS
          Onboards a new employee in a hybrid environment (on-prem AD + Entra ID + Exchange Online).
      
      .DESCRIPTION
          Preflight : connects to Microsoft Graph (and Exchange Online if needed) and checks that the OU,
                      the manager and every requested group / list / shared mailbox exist.
                      If any check fails, NOTHING is created.
          Step 1    : creates the AD user in OU=<Department> under the Linkorg-Users OU.
          Step 2    : triggers an Entra Connect delta sync and waits for the user to appear in Entra ID.
          Step 3    : sets the usage location and assigns the Microsoft 365 license.
          Step 4    : adds the user to Microsoft 365 groups (Microsoft Graph).
          Step 5    : waits for the mailbox, then adds the user to distribution lists and grants
                      shared mailbox access (Exchange Online).
          Finish    : prints a summary and the temporary password ONCE on screen.
                      The password is never written to the log file.

        Groups, lists and shared mailboxes are identified by their EMAIL ADDRESS.
        Every new hire also gets the defaults set under "DEFAULTS FOR EVERY NEW HIRE" below.
    
        Shared mailboxes: the user is granted Full Access (auto-mapped in Outlook) AND Send As.
    
        .EXAMPLE
           $secureSecret = Import-Clixml -Path "C:\Secrets\onboarding-secret.xml"
    
        .\New-EmployeeOnboarding.ps1 -FirstName "Ada" -LastName "Okafor" -Department "FINANCE" `
            -Manager "jane.doe" -JobTitle "Financial Analyst" -StartDate "2026-12-01" `
            -M365Groups "finance-team@linkorgnet.com" `
            -DistributionLists "finance-all@linkorgnet.com" `
            -SharedMailboxes "accounts@linkorgnet.com","payments@linkorgnet.com" `
            -ExchangeAdminUpn "admin@linkorgnet.com" `
            -TenantId "<TENANT-ID>" -ClientId "<CLIENT-ID>" -ClientSecret $secureSecret
      #>
      
      [CmdletBinding()]
      param(
          [Parameter(Mandatory)] [string]$FirstName,
          [Parameter(Mandatory)] [string]$LastName,
          [Parameter(Mandatory)] [string]$Department,        # must match an OU name under Linkorg-Users exactly
          [Parameter(Mandatory)] [string]$Manager,           # manager's AD login name (sAMAccountName)
          [Parameter(Mandatory)] [string]$JobTitle,
          [Parameter(Mandatory)] [datetime]$StartDate,
  
      # Chosen per employee. Use the EMAIL ADDRESS of each item.
      [string[]]$M365Groups        = @(),
      [string[]]$DistributionLists = @(),
      [string[]]$SharedMailboxes   = @(),
  
      # Entra app registration (Microsoft Graph, unattended)
      [Parameter(Mandatory)] [string]$TenantId,
      [Parameter(Mandatory)] [string]$ClientId,
      [Parameter(Mandatory)] [securestring]$ClientSecret,
  
      # Admin who signs in to Exchange Online (only used when lists or shared mailboxes are requested)
      [string]$ExchangeAdminUpn,
  
      [string]$UpnSuffix       = "linkorgnet.com",
      [string]$LicenseSkuId    = "f245ecc8-75af-4f8e-b61f-27d8114de5f3",   # from Get-MgSubscribedSku
      [string]$UsageLocation   = "NG",
      [string]$SyncServer      = "DCM-01",                  # server running Entra Connect
      [string]$LogPath         = "C:\Logs\Onboarding",
      [string]$TeamsWebhookUrl = $null
      )
      
      $ErrorActionPreference = "Stop"
      
      # ---------------- SETTINGS ----------------
      $BaseOU = "OU=Linkorg-Users,DC=corp,DC=linkorgnet,DC=com"
      
      # ---------------- DEFAULTS FOR EVERY NEW HIRE (email addresses) ----------------
      $DefaultM365Groups        = @()
      $DefaultDistributionLists = @("employees@linkorgnet.com")   # CHANGE to your real Employees list address
      $DefaultSharedMailboxes   = @()
      
      # ---------------- LOGGING ----------------
      New-Item -ItemType Directory -Path $LogPath -Force | Out-Null
      $logFile = Join-Path $LogPath ("{0}_{1}_{2}.log" -f $FirstName, $LastName, (Get-Date -Format "yyyyMMdd_HHmmss"))
      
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
              title      = "Onboarding Automation"
              text       = $Text
          } | ConvertTo-Json -Depth 4
          try { Invoke-RestMethod -Uri $TeamsWebhookUrl -Method Post -Body $body -ContentType "application/json" | Out-Null }
          catch { Write-Log "Teams notification failed: $($_.Exception.Message)" "WARN" }
      }
      
      function Merge-List {
          param([string[]]$Defaults, [string[]]$Extra)
          @(@($Defaults) + @($Extra) | Where-Object { $_ -and $_.Trim() } | ForEach-Object { $_.Trim().ToLower() } | Select-Object -Unique)
      }
      
      $allM365   = @(Merge-List -Defaults $DefaultM365Groups        -Extra $M365Groups)
      $allDLs    = @(Merge-List -Defaults $DefaultDistributionLists -Extra $DistributionLists)
      $allShared = @(Merge-List -Defaults $DefaultSharedMailboxes   -Extra $SharedMailboxes)
      $needExchange = ($allDLs.Count -gt 0) -or ($allShared.Count -gt 0)
      
      $memberships    = New-Object System.Collections.Generic.List[string]
      $problems       = New-Object System.Collections.Generic.List[string]
      $adCreated      = $false
      $samAccountName = $null
      
      try {
          Import-Module ActiveDirectory -ErrorAction Stop
          Add-Type -AssemblyName System.Web
  
      if ($LicenseSkuId -notmatch '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') {
          throw "LicenseSkuId is not set. Paste your real SkuId into the script (get it with Get-MgSubscribedSku)."
      }
  
          # Naming convention: first letter of first name + surname, e.g. Temitope Olowoniyi -> tolowoniyi
      $samAccountName = ("{0}{1}" -f $FirstName.Trim().Substring(0,1), $LastName.Trim()).ToLower() -replace '\s',''
      $upn            = "$samAccountName@$UpnSuffix"
      $displayName    = "$FirstName $LastName"
      $targetOU       = "OU=$Department,$BaseOU"
  
      Write-Log "Starting onboarding for $displayName ($Department) - $upn"
  
      # ==================================================================
      # PREFLIGHT: connect and check everything BEFORE creating anything
      # ==================================================================
      Write-Log "Connecting to Microsoft Graph..."
      $graphCred = New-Object System.Management.Automation.PSCredential($ClientId, $ClientSecret)
      Connect-MgGraph -TenantId $TenantId -ClientSecretCredential $graphCred -NoWelcome
  
      if ($needExchange) {
          Write-Log "Connecting to Exchange Online (a sign-in window will appear)..."
          Import-Module ExchangeOnlineManagement -ErrorAction Stop
          if ($ExchangeAdminUpn) { Connect-ExchangeOnline -UserPrincipalName $ExchangeAdminUpn -ShowBanner:$false }
          else                   { Connect-ExchangeOnline -ShowBanner:$false }
      }
  
      $missing = @()
  
      # AD checks
      try { Get-ADOrganizationalUnit -Identity $targetOU -ErrorAction Stop | Out-Null }
      catch { $missing += "AD OU not found: $targetOU  (check the -Department spelling)" }
  
      $managerDn = $null
      try { $managerDn = (Get-ADUser -Identity $Manager -ErrorAction Stop).DistinguishedName }
      catch { $missing += "Manager not found in AD: $Manager  (use the AD login name)" }
  
      if (Get-ADUser -Filter "SamAccountName -eq '$samAccountName'" -ErrorAction SilentlyContinue) {
          $missing += "AD account $samAccountName already exists - check for a naming collision."
      }
  
      # Microsoft 365 groups
      $m365Resolved = @()
      foreach ($addr in $allM365) {
          $g = Get-MgGroup -Filter "mail eq '$addr'" | Select-Object -First 1
          if (-not $g) { $missing += "Microsoft 365 group not found: $addr" }
          elseif ($g.GroupTypes -notcontains "Unified") { $missing += "Not a Microsoft 365 group (if it is a distribution list, pass it in -DistributionLists): $addr" }
          elseif ($g.GroupTypes -contains "DynamicMembership") { $missing += "Dynamic group - membership is automatic, cannot add manually: $addr" }
          else { $m365Resolved += $g }
      }
  
      # Distribution lists
      foreach ($addr in $allDLs) {
          $dl = $null
          try { $dl = Get-DistributionGroup -Identity $addr -ErrorAction Stop } catch { $dl = $null }
          if (-not $dl) { $missing += "Distribution list not found: $addr" }
          elseif ($dl.IsDirSynced) { $missing += "Distribution list is synced from on-prem AD and cannot be edited in the cloud: $addr" }
      }
  
      # Shared mailboxes
      foreach ($addr in $allShared) {
          $sm = $null
          try { $sm = Get-Mailbox -Identity $addr -RecipientTypeDetails SharedMailbox -ErrorAction Stop } catch { $sm = $null }
          if (-not $sm) { $missing += "Shared mailbox not found (or it is not a shared mailbox): $addr" }
      }
  
      if ($missing.Count -gt 0) {
          throw ("Preflight failed. NOTHING was created. Fix these and run again:`n - " + ($missing -join "`n - "))
      }
      Write-Log "Preflight passed."
  
      # ==================================================================
      # STEP 1: Create the AD account
      # ==================================================================
      $tempPassword = [System.Web.Security.Membership]::GeneratePassword(16, 3)
      $securePwd    = ConvertTo-SecureString $tempPassword -AsPlainText -Force
  
      New-ADUser `
          -Name $displayName `
          -GivenName $FirstName `
          -Surname $LastName `
          -SamAccountName $samAccountName `
          -UserPrincipalName $upn `
          -Path $targetOU `
          -AccountPassword $securePwd `
          -Enabled $true `
          -ChangePasswordAtLogon $true `
          -Title $JobTitle `
          -Department $Department `
          -Manager $managerDn `
          -Description "Provisioned via automation on $(Get-Date -Format 'yyyy-MM-dd')"
  
      $adCreated = $true
      Write-Log "AD account created: $samAccountName in $targetOU"
  
      # ==================================================================
      # STEP 2: Sync to Entra ID and wait for the user to appear
      # ==================================================================
      Write-Log "Triggering Entra Connect delta sync on $SyncServer..."
      $syncBlock = { Import-Module ADSync; Start-ADSyncSyncCycle -PolicyType Delta | Out-Null }
      try {
          if ($SyncServer -ieq $env:COMPUTERNAME -or $SyncServer -ieq "localhost") { & $syncBlock }
          else { Invoke-Command -ComputerName $SyncServer -ScriptBlock $syncBlock }
          Write-Log "Delta sync triggered."
      } catch {
          Write-Log "Could not trigger the delta sync ($($_.Exception.Message)). Continuing - the normal sync cycle may still pick the user up." "WARN"
      }
  
      $maxAttempts = 20
      $attempt     = 0
      $entraUser   = $null
      do {
          $attempt++
          Start-Sleep -Seconds 30
          $entraUser = Get-MgUser -Filter "userPrincipalName eq '$upn'" -ErrorAction SilentlyContinue
          Write-Log "Waiting for user to appear in Entra ID ($attempt/$maxAttempts)..."
      } until ($entraUser -or $attempt -ge $maxAttempts)
  
      if (-not $entraUser) {
          throw "User did not appear in Entra ID after $maxAttempts checks. Check Entra Connect health and that the OU is in sync scope."
      }
      Write-Log "User found in Entra ID: $($entraUser.Id)"
  
      # ==================================================================
      # STEP 3: Usage location and license
      # ==================================================================
      # A brand-new user can take a short while before Graph accepts changes to it, so retry
      $ulSet = $false
      for ($u = 1; $u -le 8 -and -not $ulSet; $u++) {
          try {
              Update-MgUser -UserId $entraUser.Id -UsageLocation $UsageLocation -ErrorAction Stop
              $ulSet = $true
          } catch {
              Write-Log "Usage location attempt $u/8 not accepted yet: $($_.Exception.Message)" "WARN"
              if ($u -lt 8) { Start-Sleep -Seconds 15 }
          }
      }
      if (-not $ulSet) {
          throw "Could not set the usage location after 8 attempts. The AD account and Entra user DO exist - finish the setup by hand."
      }
      Write-Log "Usage location set to $UsageLocation. Waiting for it to take effect..."
  
      $ulTries = 0
      do {
          $ulTries++
          Start-Sleep -Seconds 10
          $ulCheck = Get-MgUser -UserId $entraUser.Id -Property UsageLocation -ErrorAction Stop
      } until ($ulCheck.UsageLocation -eq $UsageLocation -or $ulTries -ge 6)
  
      $licensed = $false
      for ($i = 1; $i -le 6 -and -not $licensed; $i++) {
          try {
              Set-MgUserLicense -UserId $entraUser.Id -AddLicenses @{ SkuId = $LicenseSkuId } -RemoveLicenses @() -ErrorAction Stop | Out-Null
              $licensed = $true
          } catch {
              Write-Log "License attempt $i/6 failed: $($_.Exception.Message)" "WARN"
              if ($i -lt 6) { Start-Sleep -Seconds 15 }
          }
      }
      if (-not $licensed) {
          throw "The license could not be assigned after 6 attempts. The AD account and Entra user DO exist - assign the license manually, then add the remaining memberships by hand."
      }
      Write-Log "License assigned."
  
      # ==================================================================
      # STEP 4: Microsoft 365 groups (Graph)
      # ==================================================================
      foreach ($g in $m365Resolved) {
          try {
              New-MgGroupMember -GroupId $g.Id -DirectoryObjectId $entraUser.Id -ErrorAction Stop
              Write-Log "Added to Microsoft 365 group: $($g.Mail)"
              $memberships.Add("M365 group: $($g.Mail)")
          } catch {
              if ($_.Exception.Message -match "already exist") {
                  Write-Log "Already a member of Microsoft 365 group: $($g.Mail)"
                  $memberships.Add("M365 group: $($g.Mail) (already member)")
              } else {
                  Write-Log "FAILED to add to Microsoft 365 group $($g.Mail): $($_.Exception.Message)" "WARN"
                  $problems.Add("M365 group: $($g.Mail)")
              }
          }
      }
  
      # ==================================================================
      # STEP 5: Distribution lists and shared mailboxes (Exchange Online)
      # ==================================================================
      if ($needExchange) {
          Write-Log "Waiting for the new mailbox to be created in Exchange Online (usually a few minutes)..."
          $mbx      = $null
          $mbxTries = 0
          do {
              $mbxTries++
              try { $mbx = Get-Mailbox -Identity $upn -ErrorAction Stop } catch { $mbx = $null }
              if (-not $mbx) {
                  Write-Log "Mailbox not ready yet ($mbxTries/30)..."
                  Start-Sleep -Seconds 30
              }
          } until ($mbx -or $mbxTries -ge 30)

        if (-not $mbx) {
            Write-Log "Mailbox was not ready after 15 minutes. Distribution lists and shared mailboxes were NOT applied." "WARN"
            foreach ($a in $allDLs)    { $problems.Add("Distribution list (pending, mailbox not ready): $a") }
            foreach ($a in $allShared) { $problems.Add("Shared mailbox (pending, mailbox not ready): $a") }
        } else {
            Write-Log "Mailbox is ready."

            foreach ($addr in $allDLs) {
                try {
                    Add-DistributionGroupMember -Identity $addr -Member $upn -BypassSecurityGroupManagerCheck -ErrorAction Stop
                    Write-Log "Added to distribution list: $addr"
                    $memberships.Add("Distribution list: $addr")
                } catch {
                    if ($_.Exception.Message -match "already a member") {
                        Write-Log "Already a member of distribution list: $addr"
                        $memberships.Add("Distribution list: $addr (already member)")
                    } else {
                        Write-Log "FAILED to add to distribution list ${addr}: $($_.Exception.Message)" "WARN"
                        $problems.Add("Distribution list: $addr")
                    }
                }
            }

            foreach ($addr in $allShared) {
                try {
                    Add-MailboxPermission -Identity $addr -User $upn -AccessRights FullAccess -InheritanceType All -AutoMapping $true -Confirm:$false -ErrorAction Stop | Out-Null
                    Add-RecipientPermission -Identity $addr -Trustee $upn -AccessRights SendAs -Confirm:$false -ErrorAction Stop | Out-Null
                    Write-Log "Granted Full Access + Send As on shared mailbox: $addr"
                    $memberships.Add("Shared mailbox: $addr (Full Access + Send As)")
                } catch {
                    Write-Log "FAILED to grant access to shared mailbox ${addr}: $($_.Exception.Message)" "WARN"
                    $problems.Add("Shared mailbox: $addr")
                }
            }
        }
      }
  
      # ==================================================================
      # FINISH
      # ==================================================================
      Write-Log "Onboarding finished for $displayName. Memberships applied: $($memberships.Count). Problems: $($problems.Count)."
  
      if ($problems.Count -gt 0) {
          Send-TeamsAlert -Text "PARTLY DONE: $displayName ($JobTitle, $Department) was created ($upn) but these items need manual follow-up: $($problems -join '; ')" -Color "FFA500"
      } else {
          Send-TeamsAlert -Text "SUCCESS: onboarding complete for $displayName ($JobTitle, $Department). UPN: $upn. Start date: $($StartDate.ToString('yyyy-MM-dd'))."
      }
  
      Write-Host ""
      Write-Host "===================== SUMMARY =====================" -ForegroundColor Cyan
      Write-Host " Memberships applied:"
      if ($memberships.Count -eq 0) { Write-Host "   (none)" }
      foreach ($m in $memberships) { Write-Host "   + $m" -ForegroundColor Green }
      if ($problems.Count -gt 0) {
          Write-Host " NEEDS MANUAL FOLLOW-UP:" -ForegroundColor Yellow
          foreach ($p in $problems) { Write-Host "   ! $p" -ForegroundColor Yellow }
      }
      Write-Host " Log file: $logFile"
      Write-Host ""
      Write-Host "================== NEW ACCOUNT LOGIN ==================" -ForegroundColor Green
      Write-Host " Name      : $displayName"
      Write-Host " Username  : $samAccountName"
      Write-Host " Email/UPN : $upn"
      Write-Host " Temp pass : $tempPassword" -ForegroundColor Yellow
      Write-Host " The user must change it at first logon."
      Write-Host " It is shown ONCE and is NOT saved in the log. Copy it now."
      Write-Host "=======================================================" -ForegroundColor Green
      }
      catch {
          Write-Log "ONBOARDING FAILED: $($_.Exception.Message)" "ERROR"
          if ($adCreated) {
              Write-Log "NOTE: the AD account '$samAccountName' WAS created before the failure. Check it in AD before running this script again for the same person." "WARN"
          }
          Send-TeamsAlert -Text "FAILED: onboarding for $FirstName $LastName. Error: $($_.Exception.Message)" -Color "FF0000"
          throw
      }
      finally {
          try { Disconnect-MgGraph | Out-Null } catch { }
          try { if ($needExchange) { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } } catch { }
      }
- edit file to include


| Setting	| Value |
|---|---|
| $UpnSuffix	| your email domain, such as contoso.com |
| $LicenseSkuId	| the SkuId from step 5 |
| $UsageLocation	| two-letter country code, such as US |
| $SyncServer |	the Entra Connect server name |
| $BaseOU | OU=Company-Users,DC=corp,DC=contoso,DC=com |
| $DefaultDistributionLists	| the list every new hire joins |

<img width="981" height="498" alt="image" src="https://github.com/user-attachments/assets/64b16669-840d-4508-a21b-da928d0d24ea" />

- Check the script for typos
- Open PowerShell and run:

      $errs=$null; [void][System.Management.Automation.Language.Parser]::ParseFile("C:\Scripts\New-EmployeeOnboarding.ps1",[ref]$null,[ref]$errs); $errs
      $errs=$null; [void][System.Management.Automation.Language.Parser]::ParseFile("C:\Scripts\New-EmployeeOnboarding.ps1",[ref]$null,[ref]$errs); $errs | Select-Object @{n='Line';e={$_.Extent.StartLineNumber}}, Message | Format-Table -Wrap
-To remove errors, run:

                  $p = "C:\Scripts\New-EmployeeOnboarding.ps1"
      Copy-Item $p "$p.bak"
      
      $t = [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
      $t = $t -replace '[\u201C\u201D]', '"'
      $t = $t -replace '[\u2018\u2019]', "'"
      $t = $t -replace '[\u2013\u2014]', '-'
      $t = $t -replace '[^\x00-\x7F]', ''
      [IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding($true)))

  <img width="1899" height="711" alt="image" src="https://github.com/user-attachments/assets/4037d603-7c21-46d5-b6fe-04be71c792f3" />
N/B: "Prevent this by keeping scripts plain ASCII (no long dashes, curly quotes or emoji)"

# 8: Make sure the account running it has rights
- In Active Directory Users and Computers, right-click company-Users, then Delegate Control.
- Add the account you'll run the script with.
- Choose Create, delete, and manage user accounts, then finish.
If you're logged in as a Domain Admin, you can skip this for the test.


# 9: Allow the script to run
powershell

     Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass

- This only lasts for that window, so it's safe.
<img width="1689" height="257" alt="image" src="https://github.com/user-attachments/assets/16063066-7210-465f-893e-85b74fbc00e4" />



# 10: Run the test with a fake user

- Pick a manager who exists in AD. Use their login name (the sAMAccountName), not their full name. Use a department that matches an OU exactly:

powershell

            $secureSecret = Import-Clixml -Path "C:\Secrets\onboarding-secret.xml"
             
            C:\Scripts\New-EmployeeOnboarding.ps1 `
                -FirstName "Testing" -LastName "Onboarding" -Department "FINANCE" `
                -Manager "jdoe" -JobTitle "Test Account" -StartDate (Get-Date) `
                -M365Groups "Finance@contoso.com" `
                -DistributionLists "Employees@contoso.com" `
                -SharedMailboxes "it@contoso.com","Example@contoso.com" `
                -ExchangeAdminUpn "admin@contoso.com" `
                -TenantId "uguhjioikojuuhikojggyujiokhuuiguygyg" `
                -ClientId "hbhvghmhjkmjhvhjmvghjkjhhghhggbbhhjh" `
                -ClientSecret $secureSecret

- Put the correct values. It takes about 5 minutes. Don't close the window. An Exchange sign-in window appears first, then "Preflight passed.", "Waiting for user to appear in Entra ID (1/20)", and finally a summary with the temporary password, taking 5 to 15 minutes.

<img width="536" height="314" alt="image (3)" src="https://github.com/user-attachments/assets/5e78e85d-aa36-4190-baeb-1cb3b3023790" />

<img width="1029" height="819" alt="image" src="https://github.com/user-attachments/assets/a5a48ba1-e3d1-4639-aec4-7ae18ef7bbf5" />

<img width="481" height="220" alt="image (2)" src="https://github.com/user-attachments/assets/929752f0-53c4-4017-b77b-9cc5543fe47e" />

<img width="302" height="268" alt="image" src="https://github.com/user-attachments/assets/807a2c1f-2e3c-4d5c-82ed-a1d46304cabe" />




# 11: Verify
- Active Directory: first initial + surname is in Company-Users > FINANCE
- Entra admin center, Users: the user appears with a Business license
- Log file: open the newest file in C:\Logs\Onboarding\ and confirm there are no ERROR lines
<img width="561" height="93" alt="image (4)" src="https://github.com/user-attachments/assets/e4ce9e18-56ff-4ec5-a038-3d60f1a529f2" />

<img width="403" height="396" alt="image (7)" src="https://github.com/user-attachments/assets/9c739816-9fe4-4331-9d4d-a7e01f749fa0" />

<img width="675" height="126" alt="image" src="https://github.com/user-attachments/assets/7be8a16b-cf9c-4e5c-b90d-6f7ba74d0a20" />




# 12: Clean up the test user if you want to stop here
- Delete the user in Active Directory.
- Run Start-ADSyncSyncCycle -PolicyType Delta on the Entra Connect server.
- In the Entra admin center, the user moves to Deleted users, and the license is freed up.


# Overview ( Automation with lists + Power automate + Microsoft Forms )

Automates new-hire onboarding in a hybrid Microsoft environment (on-prem Active Directory synced to
Entra ID, plus Exchange Online) using PowerShell. No Azure subscription needed.

**Flow:** HR submits a Microsoft Form, Power Automate saves it to a SharePoint list, an admin runs one
command, reviews the request and approves it. The script does the rest and shows the temporary
password once.
<img width="466" height="330" alt="image" src="https://github.com/user-attachments/assets/c6a0d303-3670-4003-8f1a-01a536c7e6d1" />
<img width="932" height="401" alt="image" src="https://github.com/user-attachments/assets/16c52e92-6ab3-4e05-89c5-28ab07b5754d" />

**What the script does:** checks everything exists first (nothing is created if a check fails), creates
the AD user in the department OU, syncs to Entra ID, sets usage location, assigns the license, adds
Microsoft 365 groups, waits for the mailbox, adds distribution lists, and grants shared mailbox access
(Full Access + Send As).
<img width="1632" height="913" alt="image" src="https://github.com/user-attachments/assets/995652bf-13da-4dd4-8924-87fabab17936" />

**Usernames:** first initial + surname (`jdoe`). If two people collide, the script stops before creating anything.

| File | Purpose |
|---|---|
| `scripts/New-EmployeeOnboarding.ps1` | Main script that does the work |
| `scripts/Start-Onboarding.ps1` | Launcher that asks questions |
| `scripts/Process-OnboardingRequests.ps1` | Works through the form requests |
| `onboarding-config.example.json` | Settings template (copy to `C:\Scripts\onboarding-config.json`) |
| `C:\Secrets\onboarding-secret.xml` | Encrypted app secret (never committed) |

# 13: Check Entra Connect scope, sync server and roles

- On the Entra Connect server: Microsoft Entra Connect > Configure > Customize synchronization options >
  Domain and OU filtering. Make sure `Company-Users` and its department OUs are ticked. Otherwise new
  users never reach Entra ID. Click Cancel if you only wanted to look.
- Confirm the sync server name: `Get-Service ADSync` on that server shows Running.
- If the script runs on a different machine, run `Enable-PSRemoting -Force` on the sync server. If it
  runs on the sync server itself, set `$SyncServer` to that machine's name and the sync runs locally.
- The account used for the Exchange sign-in needs the Exchange Administrator or Global Administrator role.

# 14: Create the settings file

Copy `onboarding-config.example.json` to `C:\Scripts\onboarding-config.json` and fill it in. Keep the
double backslashes. This file is not committed to the repo.

```json
{
  "TenantId": "<TENANT-ID>",
  "ClientId": "<CLIENT-ID>",
  "ExchangeAdminUpn": "admin@contoso.com",
  "SecretPath": "C:\\Secrets\\onboarding-secret.xml",
  "OnboardingScript": "C:\\Scripts\\New-EmployeeOnboarding.ps1",
  "LogPath": "C:\\Logs\\Onboarding",
  "BaseOU": "OU=Company-Users,DC=corp,DC=contoso,DC=com",
  "UpnSuffix": "contoso.com",
  "SharePointSiteUrl": "https://contoso.sharepoint.com/sites/IT",
  "ListName": "Onboarding Requests",
  "M365Groups": { "Finance": "finance@contoso.com" },
  "DistributionLists": { },
  "SharedMailboxes": { "IT Service Desk": "it@contoso.com" }
}
```

- Each group section maps a friendly name (left) to an email address (right). These names drive the
  launcher menus and the Form options, so they must match exactly.
- Check the file: `Get-Content C:\Scripts\onboarding-config.json -Raw | ConvertFrom-Json`. An error
  means a missing or extra comma or quote.

# 15: The launcher

Copy `scripts/Start-Onboarding.ps1` to `C:\Scripts`, then run it as the same account that created the secret:

      <#
      .SYNOPSIS
          Asks a few questions, shows a summary, then runs New-EmployeeOnboarding.ps1 for you.
          Settings and the group lists come from C:\Scripts\onboarding-config.json
      #>
      
      $ErrorActionPreference = "Stop"
      try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force } catch { }
      
      $configPath = "C:\Scripts\onboarding-config.json"
      if (-not (Test-Path $configPath)) { throw "Config file not found: $configPath" }
      $cfg = Get-Content -Path $configPath -Raw | ConvertFrom-Json
      
      function Read-Required {
          param([string]$Prompt)
          do { $value = (Read-Host $Prompt).Trim() } until ($value)
          return $value
      }
      
      function Select-Many {
          param([string]$Title, $Choices)
          $list = @($Choices | Where-Object { $_ })
          if ($list.Count -eq 0) { return @() }
          Write-Host ""
          Write-Host $Title -ForegroundColor Cyan
          for ($i = 0; $i -lt $list.Count; $i++) {
              Write-Host ("  {0}) {1}   <{2}>" -f ($i + 1), $list[$i].Name, $list[$i].Value)
          }
          $answer = Read-Host "Type the numbers separated by commas, or press Enter for none"
          $picked = @()
          foreach ($token in ($answer -split '[,\s]+' | Where-Object { $_ })) {
              $n = 0
              if ([int]::TryParse($token, [ref]$n) -and $n -ge 1 -and $n -le $list.Count) {
                  $picked += $list[$n - 1].Value
              } else {
                  Write-Host "  Ignoring '$token' (not a valid number)" -ForegroundColor Yellow
              }
          }
          return @($picked | Select-Object -Unique)
      }
      
      # ---------------- questions ----------------
      Write-Host ""
      Write-Host "=== New employee onboarding ===" -ForegroundColor Cyan
      $first = Read-Required "First name"
      $last  = Read-Required "Surname"
      
      $ous = @(Get-ADOrganizationalUnit -SearchBase $cfg.BaseOU -SearchScope OneLevel -Filter * | Sort-Object Name)
      if ($ous.Count -eq 0) { throw "No department OUs found under $($cfg.BaseOU)" }
      Write-Host ""
      Write-Host "Departments:" -ForegroundColor Cyan
      for ($i = 0; $i -lt $ous.Count; $i++) { Write-Host ("  {0}) {1}" -f ($i + 1), $ous[$i].Name) }
      do {
          $n = 0
          $pick = Read-Host "Department number"
          $ok = [int]::TryParse($pick, [ref]$n) -and $n -ge 1 -and $n -le $ous.Count
          if (-not $ok) { Write-Host "  Please type a number from the list." -ForegroundColor Yellow }
      } until ($ok)
      $department = $ous[$n - 1].Name
      
      $title = Read-Required "Job title"
      
      do {
          $manager = Read-Required "Manager's AD login name (for example tolowoniyi)"
          $safe = $manager -replace "'", "''"
          $mgr = Get-ADUser -Filter "SamAccountName -eq '$safe'" -ErrorAction SilentlyContinue
          if (-not $mgr) { Write-Host "  Not found in AD - try again." -ForegroundColor Yellow }
      } until ($mgr)
      
      $start = Get-Date
      $startText = Read-Host "Start date as yyyy-mm-dd (press Enter for today)"
      if ($startText) {
          $parsed = [datetime]::MinValue
          if ([datetime]::TryParse($startText, [ref]$parsed)) { $start = $parsed }
          else { Write-Host "  Could not read that date, using today." -ForegroundColor Yellow }
      }
      
      $m365   = @(Select-Many "Microsoft 365 groups" @($cfg.M365Groups.PSObject.Properties))
      $dls    = @(Select-Many "Distribution lists (the Employees list is added automatically)" @($cfg.DistributionLists.PSObject.Properties))
      $shared = @(Select-Many "Shared mailboxes" @($cfg.SharedMailboxes.PSObject.Properties))
      
      # ---------------- summary ----------------
      $username = ("{0}{1}" -f $first.Substring(0,1), $last).ToLower() -replace '\s',''
      Write-Host ""
      Write-Host "================ PLEASE CHECK ================" -ForegroundColor Cyan
      Write-Host " Name         : $first $last"
      Write-Host " Username     : $username"
      Write-Host " Email        : $username@$($cfg.UpnSuffix)"
      Write-Host " Department   : $department"
      Write-Host " Job title    : $title"
      Write-Host " Manager      : $($mgr.Name) ($manager)"
      Write-Host " Start date   : $($start.ToString('yyyy-MM-dd'))"
      Write-Host " M365 groups  : $(if ($m365.Count) { $m365 -join ', ' } else { '(none)' })"
      Write-Host " Dist. lists  : $(if ($dls.Count) { $dls -join ', ' } else { '(Employees list only)' })"
      Write-Host " Shared mbx   : $(if ($shared.Count) { $shared -join ', ' } else { '(none)' })"
      Write-Host "==============================================" -ForegroundColor Cyan
      if ((Read-Host "Create this account? (Y/N)") -notmatch '^[Yy]') { Write-Host "Cancelled. Nothing was created."; return }
      
      # ---------------- run the onboarding script ----------------
      $params = @{
          FirstName    = $first
          LastName     = $last
          Department   = $department
          Manager      = $manager
          JobTitle     = $title
          StartDate    = $start
          TenantId     = $cfg.TenantId
          ClientId     = $cfg.ClientId
          ClientSecret = (Import-Clixml -Path $cfg.SecretPath)
      }
      if ($m365.Count -gt 0)     { $params.M365Groups        = $m365 }
      if ($dls.Count -gt 0)      { $params.DistributionLists = $dls }
      if ($shared.Count -gt 0)   { $params.SharedMailboxes   = $shared }
      if ($cfg.ExchangeAdminUpn) { $params.ExchangeAdminUpn  = $cfg.ExchangeAdminUpn }
      
      & $cfg.OnboardingScript @params

- To run:

```powershell
C:\Scripts\Start-Onboarding.ps1
```

It asks for the name, shows the departments as a numbered list read from AD, then asks for the job title,
the manager (checked against AD), the start date, and numbered menus for groups, lists, and shared
mailboxes. It shows a summary and creates the account only after you type Y.
<img width="1088" height="927" alt="image" src="https://github.com/user-attachments/assets/291be28d-b09e-47a3-bdbd-ac77ad52038f" />
<img width="1401" height="965" alt="image" src="https://github.com/user-attachments/assets/b6e22387-d6f8-40a9-bede-55bf85a1bf22" />
<img width="1358" height="849" alt="image" src="https://github.com/user-attachments/assets/c4a8aa88-9760-4e02-bd5b-421f16a5ae72" />

# 16: Form route, part 1: the SharePoint list

Create a list called `Onboarding Requests`. Use these exact column names (no spaces; the internal name
is fixed at creation):

| Column | Type |
|---|---|
| FirstName, LastName, Department, Manager, JobTitle, StartDate | Single line of text |
| M365Groups, DistributionLists, SharedMailboxes | Multiple lines of text (plain text) |
| Status | Choice: Pending, Done, NeedsFollowUp, Failed (default Pending) |
| Result | Multiple lines of text (plain text) |

The built-in Title column holds the full name. Copy the site address (up to the site name) into
`SharePointSiteUrl` in the config file.

# 17: Form route, part 2: the Microsoft Form

Questions: First name, Last name, Department (Choice, options must match the OU names exactly), Manager's
AD login name, Job title, Start date, then three multiple-answer Choice questions for Microsoft 365
groups, Distribution lists and Shared mailboxes. The options must match the friendly names in the config
file. In settings, choose "Only people in my organization can respond" and limit it to HR if you can.

# 18: Form route, part 3: the Power Automate flow

Three steps, in this order:
1. **When a new response is submitted** (Microsoft Forms)
2. **Get response details** (Microsoft Forms). Without this step the list row comes out blank.
<img width="619" height="392" alt="image" src="https://github.com/user-attachments/assets/3abe328e-4fe9-46c9-a94c-7480d1970a93" />

3. **Create item** (SharePoint). Map each column from the Get response details answers. Set Status to `Pending`.
<img width="314" height="442" alt="image" src="https://github.com/user-attachments/assets/bd3db751-9344-433c-a845-45ac38653799" />


# 19: Form route, part 4: the processor

Copy `scripts/Process-OnboardingRequests.ps1` to `C:\Scripts`, then run it as the same account:

    <#
    .SYNOPSIS
        Reads new-hire requests submitted through the Microsoft Form (stored in a SharePoint list),
        shows each one for your approval, and runs New-EmployeeOnboarding.ps1 for the ones you approve.
        Settings and the group lists come from C:\Scripts\onboarding-config.json
    #>
    
    $ErrorActionPreference = "Stop"
    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force } catch { }
    
    $configPath = "C:\Scripts\onboarding-config.json"
    if (-not (Test-Path $configPath)) { throw "Config file not found: $configPath" }
    $cfg = Get-Content -Path $configPath -Raw | ConvertFrom-Json
    
    function Connect-ForSharePoint {
        try { Disconnect-MgGraph | Out-Null } catch { }
        Connect-MgGraph -Scopes "Sites.ReadWrite.All" -NoWelcome
    }
    
    # Turns '["Finance","HR"]' or 'Finance;HR' into a clean list of labels
    function Get-Labels {
        param([string]$Raw)
        if (-not $Raw) { return @() }
        return @($Raw -replace '[\[\]"]', '' -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }
    
    # Turns friendly labels into email addresses using the lists in the config file
    function Resolve-Labels {
        param($Labels, $Map, [string]$Kind)
        $found = @()
        foreach ($label in $Labels) {
            if ($label -match '@') { $found += $label; continue }
            $prop = $Map.PSObject.Properties | Where-Object { $_.Name -eq $label } | Select-Object -First 1
            if ($prop) { $found += $prop.Value }
            else { throw "$Kind '$label' is not listed in onboarding-config.json" }
        }
        return @($found)
    }
    
    # ---------------- read the pending requests ----------------
    Write-Host "Signing in to read the request list (a Microsoft sign-in window will appear)..." -ForegroundColor Cyan
    Connect-ForSharePoint
    
    $siteUri = [uri]$cfg.SharePointSiteUrl
    $site = Invoke-MgGraphRequest -Method GET -Uri ("https://graph.microsoft.com/v1.0/sites/{0}:{1}" -f $siteUri.Host, $siteUri.AbsolutePath.TrimEnd('/'))
    $base = "https://graph.microsoft.com/v1.0/sites/$($site.id)"
    
    $lists = (Invoke-MgGraphRequest -Method GET -Uri ($base + '/lists?$select=id,displayName')).value
    $list = @($lists | Where-Object { $_.displayName -eq $cfg.ListName }) | Select-Object -First 1
    if (-not $list) { throw "List '$($cfg.ListName)' was not found on $($cfg.SharePointSiteUrl)" }
    
    $items = @()
    $next = $base + "/lists/$($list.id)/items?" + '$expand=fields&$top=200'
    while ($next) {
        $page = Invoke-MgGraphRequest -Method GET -Uri $next
        $items += @($page.value)
        $next = $page.'@odata.nextLink'
    }
    $pending = @($items | Where-Object { $_.fields.Status -eq "Pending" })
    try { Disconnect-MgGraph | Out-Null } catch { }
    
    if ($pending.Count -eq 0) { Write-Host "No pending requests." -ForegroundColor Green; return }
    Write-Host "$($pending.Count) pending request(s) found." -ForegroundColor Cyan
    
    # ---------------- go through them one by one ----------------
    $results = @()
    foreach ($req in $pending) {
        $f = $req.fields
        $first = "$($f.FirstName)".Trim()
        $last  = "$($f.LastName)".Trim()
        Write-Host ""
        Write-Host "------------------------------------------------------------" -ForegroundColor Cyan
        try {
            foreach ($need in @("FirstName", "LastName", "Department", "Manager", "JobTitle")) {
                if (-not "$($f.$need)".Trim()) { throw "The request is missing: $need" }
            }

        $username = ("{0}{1}" -f $first.Substring(0,1), $last).ToLower() -replace '\s',''
        $m365   = @(Resolve-Labels -Labels @(Get-Labels $f.M365Groups)        -Map $cfg.M365Groups        -Kind "Microsoft 365 group")
        $dls    = @(Resolve-Labels -Labels @(Get-Labels $f.DistributionLists) -Map $cfg.DistributionLists -Kind "Distribution list")
        $shared = @(Resolve-Labels -Labels @(Get-Labels $f.SharedMailboxes)   -Map $cfg.SharedMailboxes   -Kind "Shared mailbox")

        $start = Get-Date
        $parsed = [datetime]::MinValue
        if ($f.StartDate -and [datetime]::TryParse("$($f.StartDate)", [ref]$parsed)) { $start = $parsed }

        Write-Host " Request     : $first $last"
        Write-Host " Username    : $username   Email: $username@$($cfg.UpnSuffix)"
        Write-Host " Department  : $($f.Department)"
        Write-Host " Job title   : $($f.JobTitle)"
        Write-Host " Manager     : $($f.Manager)"
        Write-Host " Start date  : $($start.ToString('yyyy-MM-dd'))"
        Write-Host " M365 groups : $(if ($m365.Count) { $m365 -join ', ' } else { '(none)' })"
        Write-Host " Dist. lists : $(if ($dls.Count) { $dls -join ', ' } else { '(Employees list only)' })"
        Write-Host " Shared mbx  : $(if ($shared.Count) { $shared -join ', ' } else { '(none)' })"

        $answer = Read-Host "Create this account? Type Y to create, or press Enter to skip for now"
        if ($answer -notmatch '^[Yy]') { Write-Host "  Skipped (it stays Pending)." -ForegroundColor Yellow; continue }

        $params = @{
            FirstName    = $first
            LastName     = $last
            Department   = "$($f.Department)".Trim()
            Manager      = "$($f.Manager)".Trim()
            JobTitle     = "$($f.JobTitle)".Trim()
            StartDate    = $start
            TenantId     = $cfg.TenantId
            ClientId     = $cfg.ClientId
            ClientSecret = (Import-Clixml -Path $cfg.SecretPath)
        }
        if ($m365.Count -gt 0)     { $params.M365Groups        = $m365 }
        if ($dls.Count -gt 0)      { $params.DistributionLists = $dls }
        if ($shared.Count -gt 0)   { $params.SharedMailboxes   = $shared }
        if ($cfg.ExchangeAdminUpn) { $params.ExchangeAdminUpn  = $cfg.ExchangeAdminUpn }

        & $cfg.OnboardingScript @params

        # Look in the log to see whether anything needs manual follow-up
        $log = Get-ChildItem -Path $cfg.LogPath -Filter ("{0}_{1}_*.log" -f $first, $last) -ErrorAction SilentlyContinue |
               Sort-Object LastWriteTime -Descending | Select-Object -First 1
        $problems = 0
        if ($log) {
            $hit = Select-String -Path $log.FullName -Pattern 'Problems: (\d+)' | Select-Object -Last 1
            if ($hit) { $problems = [int]$hit.Matches[0].Groups[1].Value }
        }
        if ($problems -gt 0) {
            $status = "NeedsFollowUp"
            $note = "Account $username created, but $problems item(s) need manual follow-up. See log: $($log.FullName)"
        } else {
            $status = "Done"
            $note = "Account $username@$($cfg.UpnSuffix) created on $(Get-Date -Format 'yyyy-MM-dd HH:mm')."
        }

        Read-Host "Copy the temporary password shown above, then press Enter to continue"
        $results += [pscustomobject]@{ Id = $req.id; Status = $status; Note = $note }
    }
    catch {
        Write-Host "  FAILED: $($_.Exception.Message)" -ForegroundColor Red
        $results += [pscustomobject]@{ Id = $req.id; Status = "Failed"; Note = $_.Exception.Message }
    }
    }
    
    # ---------------- write the outcome back to the list ----------------
    if ($results.Count -gt 0) {
        Write-Host ""
        Write-Host "Signing in again to update the request list..." -ForegroundColor Cyan
        Connect-ForSharePoint
        foreach ($r in $results) {
            $note = "$($r.Note)"
            if ($note.Length -gt 900) { $note = $note.Substring(0, 900) }
            $body = @{ Status = $r.Status; Result = $note } | ConvertTo-Json
            Invoke-MgGraphRequest -Method PATCH -Uri ($base + "/lists/$($list.id)/items/$($r.Id)/fields") -Body $body -ContentType "application/json" | Out-Null
        }
        try { Disconnect-MgGraph | Out-Null } catch { }
        Write-Host "Request list updated." -ForegroundColor Green
    }

-Then run:
```powershell
C:\Scripts\Process-OnboardingRequests.ps1
```

It signs in to SharePoint (accept the one-time consent for Sites.ReadWrite.All; it applies to you as the
signed-in person, so the app registration doesn't change), shows each Pending request, and creates the
account when you type Y. You then get the Exchange sign-in and the usual run. Copy the temporary
password before pressing Enter. Afterwards the row's Status becomes Done, NeedsFollowUp or Failed.
<img width="1918" height="955" alt="image" src="https://github.com/user-attachments/assets/39c4370a-8875-40bc-b2f7-9c57cc9218cc" />
<img width="918" height="518" alt="image" src="https://github.com/user-attachments/assets/49b77697-fa26-4692-8280-237cd9c13d5d" />

# 20: Test the form route

Submit the form for a test person with a fresh first initial, confirm a Pending row appears, run the
processor, approve it, verify as in step 11, then clean up as in step 12.
<img width="171" height="12" alt="image" src="https://github.com/user-attachments/assets/984f2bc1-691c-4995-9825-35db7d225163" />

# Everyday use

- Onboard it yourself: `C:\Scripts\Start-Onboarding.ps1`
- Work through HR's form requests: `C:\Scripts\Process-OnboardingRequests.ps1`
- Always run as the same account on the same machine. Copy the temporary password before closing the window.

# Troubleshooting

| Problem | Cause and fix |
|---|---|
| `Connect-MgGraph` "does not have an implementation" | Old and new module versions clash. Close all PowerShell windows and open a fresh admin one. If it persists, reinstall the Graph module. |
| "Unexpected token", missing terminator or missing `}` | Long dashes, emoji or curly quotes in the file. Keep scripts plain ASCII, or run the cleanup in step 7. |
| "A parameter cannot be found ... TenantId" | The param block is missing `TenantId`, `ClientId` and `ClientSecret`. |
| "The server has rejected the client credentials" | The window isn't a domain account on a domain-joined machine. |
| "Key not valid for use in specified state" | The secret file belongs to a different account or machine. Recreate it in the current window (step 4). |
| "Running scripts is disabled" | `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` |
| License fails with "invalid usage location", or a 404 on a new user | A new Entra user isn't immediately writable. The script retries. |
| "User did not appear in Entra ID" | The OU isn't in the Entra Connect sync scope (step 13), or the sync is unhealthy. |
| "AD account ... already exists" | Same first initial and surname as an existing user. Nothing was created. |
| Flow created a blank SharePoint row | The flow is missing the Get response details step. |
| "Shared mailbox 'X' is not listed in onboarding-config.json" | The Form option name doesn't match the config name. They must match exactly. |
| "Failed to clear the persisted MSAL token cache" | Harmless warning on sign-out. |

# Maintenance

- **Secret expiry:** the client secret expires. Put the date in a calendar. When it expires, create a new
  secret and redo step 4.
- **New group, list or shared mailbox:** add it to `onboarding-config.json`, then add the same name as an
  option in the Form.
- **Failed request:** fix the cause, then set the row's Status back to `Pending` in SharePoint.

# Security notes

- Never commit the config file, the secret file or logs. The temporary password is only shown on screen
  and is never written to the log.
- Restrict the Form to HR. A human approves every account creation.
- Remove tenant IDs, client IDs, real emails, server names and passwords from screenshots before sharing.

# Limits and next steps

- The Exchange sign-in is interactive, so this is run by an admin rather than unattended. Fully
  hands-off needs certificate sign-in for Exchange and a safe way to deliver passwords.
- Offboarding (disable the account, revoke sessions, remove the license, handle the mailbox) is next.
