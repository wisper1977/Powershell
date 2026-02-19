[CmdletBinding()]
param(
    [int]$Hours = 48,
    [int]$WaitSeconds = 300, # 5 Minutes
    [string]$OuNamePattern = "*Students*", # Replace with the OU name Pattern you are looking for

    [string]$TenantId = "<TenantID>", # Entra Tenant ID
    [string]$ClientId = "<ClientID>", # Entra Client ID
    [string]$CertThumbprint = "<CertThumb>", # Thumb from cert to sync with Microsoft Graph
    [ValidateSet("LocalMachine","CurrentUser")]
    [string]$CertStoreLocation = "LocalMachine",

    [string]$OutputDir = "<OUtPutDir>\Logs" # Place your Output Directory for Logs here
)

$ErrorActionPreference = "Stop"

# -----------------------------
# Helpers
# -----------------------------
function New-Stamp { Get-Date -Format "yyyy-MM-dd_HH-mm-ss" }

$stamp    = New-Stamp
$runLog   = Join-Path $OutputDir "StudentSyncWarm_$stamp.log"
$warmLog  = Join-Path $OutputDir "WarmStudentsGraph_$stamp.log"
$warmJson = Join-Path $OutputDir "WarmStudentsGraph_$stamp.json"

if (-not (Test-Path -LiteralPath $OutputDir)) {
  New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

function Write-Step([string]$title) {
  $line = ("=" * 70)
  Write-Host ""
  Write-Host $line -ForegroundColor DarkGray
  Write-Host ("[{0}] {1}" -f (Get-Date).ToString("s"), $title) -ForegroundColor Cyan
  Write-Host $line -ForegroundColor DarkGray
}

function Write-LogLine([string]$path, [string]$msg) {
  $line = "[{0}] {1}" -f (Get-Date).ToString("s"), $msg
  $line | Out-File -FilePath $path -Append -Encoding utf8
  Write-Host $line
}

function Pause-End {
  Write-Host ""
  Read-Host "Press Enter to close"
}

function Start-Countdown {
    param(
        [int]$Seconds,
        [string]$Message = "Waiting"
    )

    if ($Seconds -le 0) {
        Write-Host ("{0}... 00:00 remaining (100% complete)" -f $Message) -ForegroundColor Yellow
        return
    }

    for ($remaining = $Seconds; $remaining -gt 0; $remaining--) {
        $elapsed = $Seconds - $remaining
        $percent = [math]::Round(($elapsed / $Seconds) * 100, 0)
        $time = [TimeSpan]::FromSeconds($remaining).ToString("mm\:ss")

        Write-Host ("`r{0}... {1} remaining  ({2}% complete)" -f $Message, $time, $percent) -NoNewline -ForegroundColor Yellow
        Start-Sleep -Seconds 1
    }

    Write-Host ("`r{0}... 00:00 remaining  (100% complete)          " -f $Message) -ForegroundColor Yellow
}

# -----------------------------
# Start transcript of EVERYTHING
# -----------------------------
Start-Transcript -Path $runLog -Append | Out-Null

Write-Step "Student Sync + Warm (All-in-One)"
Write-Host ("RunningAs: {0}" -f ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name))
Write-Host ("PSVersion: {0}" -f $PSVersionTable.PSVersion)
Write-Host ("Is64Bit:   {0}" -f [Environment]::Is64BitProcess)
Write-Host ""
Write-Host ("Hours:        {0}" -f $Hours)
Write-Host ("WaitSeconds:  {0}" -f $WaitSeconds)
Write-Host ("OuPattern:    {0}" -f $OuNamePattern)
Write-Host ("TenantId:     {0}" -f $TenantId)
Write-Host ("ClientId:     {0}" -f $ClientId)
Write-Host ("Thumbprint:   {0}" -f $CertThumbprint)
Write-Host ("CertStore:    {0}" -f $CertStoreLocation)
Write-Host ("OutputDir:    {0}" -f $OutputDir)
Write-Host ""
Write-Host ("Run Log:      {0}" -f $runLog)
Write-Host ("Warm Log:     {0}" -f $warmLog)
Write-Host ("Warm JSON:    {0}" -f $warmJson)

# -----------------------------
# Step 1: Delta Sync
# -----------------------------
try {
  Write-Step "STEP 1 - Trigger Entra Connect Delta Sync (Start-ADSyncSyncCycle -PolicyType Delta)"
  $adSyncModPath = "C:\Program Files\Microsoft Azure AD Sync\Bin\ADSync\ADSync.psd1"

  if (Test-Path $adSyncModPath) {
    Write-Host "Importing ADSync module from install path..."
    Import-Module $adSyncModPath -ErrorAction Stop
  } else {
    Write-Host "Importing ADSync module by name..."
    Import-Module ADSync -ErrorAction Stop
  }

  Start-ADSyncSyncCycle -PolicyType Delta | Out-Null
  Write-Host "Delta sync triggered successfully." -ForegroundColor Green

} catch {
  Write-Host ("Delta sync FAILED: {0}" -f $_.Exception.Message) -ForegroundColor Red
  Stop-Transcript | Out-Null
  Pause-End
  exit 1
}

# -----------------------------
# Step 2: Wait
# -----------------------------
Write-Step "STEP 2 - Wait for processing"
Write-Host ("Waiting $WaitSeconds seconds..." -f $WaitSeconds)
Start-Countdown -Seconds $WaitSeconds -Message "Waiting for Entra/Azure processing"

# -----------------------------
# Step 3: Warm Students via AD + Graph (log + JSON)
# -----------------------------
# This block always produces warm log + json, even if 0 targets.
$result = [ordered]@{
  Status         = "Started"
  Started        = (Get-Date).ToString("o")
  RunningAs      = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
  Is64Bit        = [Environment]::Is64BitProcess
  Hours          = $Hours
  SinceLocal     = (Get-Date).AddHours(-$Hours).ToString("o")
  TenantId       = $TenantId
  ClientId       = $ClientId
  CertStore      = $CertStoreLocation
  Thumbprint     = ($CertThumbprint -replace '\s','').ToUpperInvariant()
  DomainPDC      = $null
  StudentOuCount = 0
  OUs            = @()
  TargetsCount   = 0
  Targets        = @()
  WarmedOk       = @()
  WarmedFail     = @()
  Finished       = $null
  Error          = $null
}

function Write-WarmJson {
  $result | ConvertTo-Json -Depth 8 | Out-File -FilePath $warmJson -Encoding utf8
}

try {
  Write-Step "STEP 3 - Warm Students (AD discovery + Graph app-only warm)"
  Write-LogLine $warmLog "WarmStudentsGraph starting"
  Write-LogLine $warmLog "Hours=$Hours SinceLocal=$($result.SinceLocal)"
  Write-LogLine $warmLog "Output JSON=$warmJson"

  # Modules
  Write-LogLine $warmLog "Loading modules: ActiveDirectory, Microsoft.Graph.Authentication, Microsoft.Graph.Users"
  Import-Module ActiveDirectory -ErrorAction Stop
  Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
  Import-Module Microsoft.Graph.Users -ErrorAction Stop

  # DC
  $dc = (Get-ADDomain).PDCEmulator
  $result.DomainPDC = $dc
  Write-LogLine $warmLog "Querying DC=$dc"

  # Cert
  $certPath = "Cert:\$CertStoreLocation\My\$($result.Thumbprint)"
  Write-LogLine $warmLog "Loading cert: $certPath"
  $cert = Get-Item -LiteralPath $certPath -ErrorAction Stop
  if (-not $cert.HasPrivateKey) { throw "Certificate has no private key: $certPath" }

  # Graph connect
  Write-LogLine $warmLog "Connecting to Graph (app-only cert)..."
  $env:AZURE_IDENTITY_DISABLE_WAM = "true"
  Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -Certificate $cert -NoWelcome | Out-Null
  $ctx = Get-MgContext
  Write-LogLine $warmLog ("GraphTenant={0} AuthType={1}" -f $ctx.TenantId, $ctx.AuthType)

  # OUs
  $ldapPattern = $OuNamePattern.Trim('*')
  $ouLdapFilter = "(name=*$ldapPattern*)"
  Write-LogLine $warmLog "Discovering OUs (LDAPFilter=$ouLdapFilter)"
  $studentOUs = Get-ADOrganizationalUnit -Server $dc -LDAPFilter $ouLdapFilter -ErrorAction Stop |
    Select-Object -ExpandProperty DistinguishedName

  $result.StudentOuCount = @($studentOUs).Count
  $result.OUs = @($studentOUs)
  Write-LogLine $warmLog "StudentOuCount=$($result.StudentOuCount)"
  if ($result.StudentOuCount -eq 0) { throw "No OUs matched pattern: $OuNamePattern" }

  # Targets by whenCreated window
  $Since = (Get-Date).AddHours(-$Hours)
  $sinceLdap = $Since.ToUniversalTime().ToString("yyyyMMddHHmmss.0Z")
  $userLdapFilter = "(&(objectClass=user)(whenCreated>=$sinceLdap)(userPrincipalName=*))"
  Write-LogLine $warmLog "User LDAP filter=$userLdapFilter"

  $targets = New-Object System.Collections.Generic.List[string]

  foreach ($base in $studentOUs) {
    Write-LogLine $warmLog "Scanning OU=$base"

    if ($TopDebugPerOu -gt 0) {
      Write-LogLine $warmLog "TopDebugPerOu=$TopDebugPerOu (newest users by whenCreated)"
      try {
        Get-ADUser -Server $dc -SearchBase $base -Filter * -Properties whenCreated,userPrincipalName |
          Sort-Object whenCreated -Descending |
          Select-Object -First $TopDebugPerOu Name,SamAccountName,UserPrincipalName,whenCreated |
          ForEach-Object { Write-LogLine $warmLog ("DEBUG " + ($_ | ConvertTo-Json -Compress)) }
      } catch {
        Write-LogLine $warmLog "DEBUG query failed: $($_.Exception.Message)"
      }
    }

    $newUpns = @(
      Get-ADUser -Server $dc -SearchBase $base -LDAPFilter $userLdapFilter -Properties userPrincipalName |
        Select-Object -ExpandProperty UserPrincipalName
    )

    Write-LogLine $warmLog ("NewUpnCount={0}" -f @($newUpns).Count)
    foreach ($u in $newUpns) {
      if (-not [string]::IsNullOrWhiteSpace($u)) { [void]$targets.Add($u) }
    }
  }

  $uniq = $targets | Sort-Object -Unique
  $result.Targets = @($uniq)
  $result.TargetsCount = @($uniq).Count

  Write-LogLine $warmLog "TargetsCount(initial)=$($result.TargetsCount)"

  # --- Smart retry if no targets found ---
  if ($result.TargetsCount -eq 0) {
    Write-Host ""
    Write-Host "No targets found. Waiting another $WaitSeconds seconds before retry..." -ForegroundColor Yellow
    Start-Countdown -Seconds $WaitSeconds -Message "Retry delay before second discovery"

    Write-Host "Retrying warm discovery..." -ForegroundColor Cyan
    Write-LogLine $warmLog "Retrying discovery..."

    # Recalculate Since (fresh timestamp window)
    $Since = (Get-Date).AddHours(-$Hours)
    $sinceLdap = $Since.ToUniversalTime().ToString("yyyyMMddHHmmss.0Z")
    $userLdapFilter = "(&(objectClass=user)(whenCreated>=$sinceLdap)(userPrincipalName=*))"
    Write-LogLine $warmLog "Retry LDAP filter=$userLdapFilter"

    $targetsRetry = New-Object System.Collections.Generic.List[string]

    foreach ($base in $studentOUs) {
      $newUpns = @(
        Get-ADUser -Server $dc -SearchBase $base -LDAPFilter $userLdapFilter -Properties userPrincipalName |
          Select-Object -ExpandProperty UserPrincipalName
      )

      Write-LogLine $warmLog ("Retry OU={0} NewUpnCount={1}" -f $base, @($newUpns).Count)

      foreach ($u in $newUpns) {
        if (-not [string]::IsNullOrWhiteSpace($u)) { [void]$targetsRetry.Add($u) }
      }
    }

    $uniqRetry = $targetsRetry | Sort-Object -Unique
    $result.Targets = @($uniqRetry)
    $result.TargetsCount = @($uniqRetry).Count

    Write-Host ("Retry TargetsCount: {0}" -f $result.TargetsCount) -ForegroundColor Cyan
    Write-LogLine $warmLog "TargetsCount(retry)=$($result.TargetsCount)"
  }

  Write-LogLine $warmLog "TargetsCount(final)=$($result.TargetsCount)"


  # Always write JSON here (even if none)
  if ($result.TargetsCount -eq 0) {
    $result.Status = "NoTargets"
    $result.Finished = (Get-Date).ToString("o")
    Write-WarmJson
    Write-LogLine $warmLog "No targets found. Exiting warm step with 0."
  } else {
    $result.Status = "Warming"
    Write-WarmJson  # snapshot before warming

    Write-LogLine $warmLog "Warming $($result.TargetsCount) identities via Graph..."

    foreach ($upn in $result.Targets) {
      $ok = $false
      $err = $null

      for ($i=1; $i -le 5; $i++) {
        try {
          Get-MgUser -UserId $upn -ErrorAction Stop | Out-Null
          $ok = $true
          break
        } catch {
          $err = $_.Exception.Message
          Start-Sleep -Seconds 5
        }
      }

      if ($ok) {
        $result.WarmedOk += $upn
        Write-LogLine $warmLog "OK $upn"
      } else {
        $result.WarmedFail += [ordered]@{ upn=$upn; error=$err }
        Write-LogLine $warmLog "FAIL $upn :: $err"
      }

      Start-Sleep -Milliseconds 200
    }

    $result.Status = "Complete"
    $result.Finished = (Get-Date).ToString("o")
    Write-WarmJson
    Write-LogLine $warmLog ("Done. Ok={0} Fail={1}" -f @($result.WarmedOk).Count, @($result.WarmedFail).Count)
  }

} catch {
  $result.Status = "Error"
  $result.Error  = $_.Exception.Message
  $result.Finished = (Get-Date).ToString("o")
  try { Write-WarmJson } catch {}
  try { Write-LogLine $warmLog ("FATAL: " + $_.Exception.Message) } catch {}
  Write-Host ("Warm step FAILED: {0}" -f $_.Exception.Message) -ForegroundColor Red
  Stop-Transcript | Out-Null
  Pause-End
  exit 1
}

# -----------------------------
# Finish / Summary
# -----------------------------
Write-Host ""
Write-Host "==================== SUMMARY ====================" -ForegroundColor DarkGray

switch ($result.Status) {
    "Complete" {
        Write-Host "STATUS: COMPLETE" -ForegroundColor Green
    }
    "NoTargets" {
        Write-Host "STATUS: NO TARGETS FOUND" -ForegroundColor Yellow
    }
    "Error" {
        Write-Host "STATUS: ERROR" -ForegroundColor Red
    }
    default {
        Write-Host ("STATUS: {0}" -f $result.Status) -ForegroundColor Cyan
    }
}

Write-Host ("Targets Found : {0}" -f $result.TargetsCount) -ForegroundColor White
Write-Host ("Warmed OK     : {0}" -f @($result.WarmedOk).Count) -ForegroundColor Green
Write-Host ("Warmed Failed : {0}" -f @($result.WarmedFail).Count) -ForegroundColor Red
Write-Host "=================================================" -ForegroundColor DarkGray

Write-Host ""
Write-Host ("Run Log:         {0}" -f $runLog)
Write-Host ("Warm Log:        {0}" -f $warmLog)
Write-Host ("Warm JSON:       {0}" -f $warmJson)

Stop-Transcript | Out-Null
Pause-End
exit 0
