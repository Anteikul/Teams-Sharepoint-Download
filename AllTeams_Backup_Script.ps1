<# =========================================================
 BACKUP TEAMS + CHANNELS (SharePoint/Teams) – fast + reliable
 PowerShell 7.5+, PnP.PowerShell 3.x
 - Standard channels: folders in "Documents" (root site)
 - Private/shared channels: own site (TEAMCHANNEL#0) – downloaded if you have permissions
 - On 403 adds -AdminUPN as Site Admin (PnP -> fallback SPO Set-SPOUser)
 - By default only "Documents" (switch -AllLibraries grabs all DocumentLibraries)
 - One-line status: "Downloaded / Remaining / Speed"
========================================================= #>

param(
  [string]$Tenant                 = "______________________.onmicrosoft.com",
  [string]$BackupRoot             = "",
  [switch]$IncludePrivateChannels = $true,          # download channel sites (locked ones too)
  [string]$ClientId               = "",
  [switch]$FullScan               = $false,         # accurate "remaining" (slower start); otherwise fast mode
  [string]$OnlySiteContains       = "",             # filter Title/URL (faster targeted run)
  [string]$AdminUPN               = "",             # who to add as Site Admin on 403 (recommend your UPN)
  [switch]$AllLibraries           = $false,         # include SiteAssets/SitePages etc.; otherwise only "Documents"
  [int]$MaxRetries                = 4               # per-file download retries
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

# ---------- tenant/admin ----------
$script:TenantName = $Tenant.Split('.')[0]
$script:AdminUrl   = "https://$($script:TenantName)-admin.sharepoint.com"
$script:AdminConn  = $null

# ---------- output ----------
function Write-Info($m){ Write-Host ("[{0:HH:mm:ss}] {1}" -f (Get-Date), $m) -ForegroundColor Cyan }
function Write-Warn($m){ Write-Host ("[{0:HH:mm:ss}] {1}" -f (Get-Date), $m) -ForegroundColor Yellow }
function Write-Ok  ($m){ Write-Host ("[{0:HH:mm:ss}] {1}" -f (Get-Date), $m) -ForegroundColor Green }

# ---------- helpers ----------
function Sanitize([string]$name){
  $bad = [IO.Path]::GetInvalidFileNameChars() + [char]34 + [char]':' + [char]'|' + [char]';'
  $pat = "[{0}]" -f ([Regex]::Escape(($bad -join '')))
  $s = $name -replace $pat, "_"
  $s = $s.Trim().TrimEnd('.')
  if([string]::IsNullOrWhiteSpace($s)){ $s = "name" }
  return $s
}
function Format-Rate([double]$bps){
  if($bps -ge 1TB){ "{0:N2} TB/s" -f ($bps/1TB) }
  elseif($bps -ge 1GB){ "{0:N2} GB/s" -f ($bps/1GB) }
  elseif($bps -ge 1MB){ "{0:N2} MB/s" -f ($bps/1MB) }
  elseif($bps -ge 1KB){ "{0:N2} KB/s" -f ($bps/1KB) }
  else{ if($bps -le 0){"—"} else {"{0:N0} B/s" -f $bps} }
}

# status
$script:Plan_TotalFiles  = 0
$script:Processed_Files  = 0
$script:Downloaded_Files = 0
$script:Bytes_Downloaded = [int64]0
$script:EMA_RateBps      = 0.0
$script:StatusLastLen    = 0
function Reset-Status(){ $script:Plan_TotalFiles=0; $script:Processed_Files=0; $script:Downloaded_Files=0; $script:Bytes_Downloaded=0; $script:EMA_RateBps=0.0; $script:StatusLastLen=0 }
function Update-StatusLine(){
  $remain = [Math]::Max(0, $script:Plan_TotalFiles - $script:Processed_Files)
  $status = "Downloaded: $($script:Downloaded_Files)  Remaining: $remain  Speed: $(Format-Rate $script:EMA_RateBps)"
  $pad = [Math]::Max(0, $script:StatusLastLen - $status.Length)
  Write-Host ("`r{0}{1}" -f $status, (" " * $pad)) -NoNewline
  $script:StatusLastLen = $status.Length
}
function Add-SampleRate([double]$bytes, [double]$seconds){
  if($seconds -gt 0){
    $sample = $bytes / $seconds
    $alpha = 0.25
    if($script:EMA_RateBps -le 0){ $script:EMA_RateBps = $sample }
    else { $script:EMA_RateBps = $alpha*$sample + (1-$alpha)*$script:EMA_RateBps }
  }
}

# long paths + log
New-Item -ItemType Directory -Path $BackupRoot -Force | Out-Null
$configDir = Join-Path $BackupRoot "_config"
$logsDir   = Join-Path $BackupRoot "_logs"
New-Item -ItemType Directory -Path $configDir -Force | Out-Null
New-Item -ItemType Directory -Path $logsDir   -Force | Out-Null
try{
  $lp = Get-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem" -Name LongPathsEnabled -ErrorAction SilentlyContinue
  if(-not $lp -or $lp.LongPathsEnabled -ne 1){
    New-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem" -Name LongPathsEnabled -PropertyType DWord -Value 1 -Force | Out-Null
    Write-Warn "Long paths enabled (LongPathsEnabled=1)."
  }
}catch{ Write-Warn "LongPathsEnabled: $($_.Exception.Message)" }
$logPath = Join-Path $logsDir ("backup_{0:yyyy-MM-dd_HH-mm-ss}.log" -f (Get-Date))
Start-Transcript -Path $logPath -Append | Out-Null

# prereqs
Write-Info "Setting TLS 1.2…"; try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
Write-Info "Installing/loading PnP.PowerShell…"
try{
  if(-not (Get-Module -ListAvailable -Name PnP.PowerShell)){
    Install-Module PnP.PowerShell -Scope CurrentUser -Force -AllowClobber
  }
  Import-Module PnP.PowerShell -Force
  Write-Ok "PnP.PowerShell v$((Get-Module PnP.PowerShell).Version) ready."
}catch{ throw "PnP.PowerShell: $($_.Exception.Message)" }

# client id
$clientFile = Join-Path $configDir "clientid.txt"
if([string]::IsNullOrWhiteSpace($ClientId) -and (Test-Path $clientFile)){
  $ClientId = (Get-Content $clientFile -ErrorAction Stop).Trim()
  Write-Info "Loaded ClientId: $ClientId"
}
if([string]::IsNullOrWhiteSpace($ClientId)){
  $reg = Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP.PowerShell" -Tenant $Tenant -Interactive -ErrorAction Stop
  $ClientId = ($reg.AzureAppId, $reg.ClientId, $reg.AppId | Where-Object {$_})[0]
  Set-Content -Path $clientFile -Value $ClientId -Encoding ascii
  Write-Ok "ClientId saved: $ClientId"
}

# admin connection
function Ensure-AdminConnection {
  if(-not $script:AdminConn){
    $script:AdminConn = Connect-PnPOnline -Url $script:AdminUrl -ClientId $ClientId -Tenant $Tenant -DeviceLogin -ReturnConnection
  }
  return $script:AdminConn
}
Write-Info "Connecting to admin center: $($script:AdminUrl)"
$null = Ensure-AdminConnection

# libraries
function Get-PrimaryDocLibName {
  $libs = Get-PnPList | Where-Object { $_.BaseTemplate -eq 101 -and -not $_.Hidden }
  if(-not $libs){ throw "No document library found on the site." }
  foreach($l in $libs){ Get-PnPProperty -ClientObject $l -Property RootFolder | Out-Null }
  $preferred = @("Documents","Shared Documents")
  $lib = $libs | Where-Object { $_.Title -in $preferred } | Select-Object -First 1
  if(-not $lib){ $lib = $libs | Select-Object -First 1 }
  return (Split-Path $lib.RootFolder.ServerRelativeUrl -Leaf), $lib.Title
}
function Get-DocLibraries {
  $lists = Get-PnPList | Where-Object { $_.BaseType -match "DocumentLibrary" -and -not $_.Hidden }
  foreach($l in $lists){ Get-PnPProperty -ClientObject $l -Property RootFolder | Out-Null }
  return $lists
}

# download with retry + status
function Get-PnPFileWithRetry {
  param([Parameter(Mandatory)][string]$Url, [Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$FileName)
  $attempt = 0
  while($true){
    try{
      Get-PnPFile -Url $Url -Path $Path -FileName $FileName -AsFile -Force -ErrorAction Stop
      return
    }catch{
      $attempt++
      $msg = $_.Exception.Message
      if($msg -match '403|401|unauthorized|access.*denied'){ throw }
      if($attempt -ge $MaxRetries){ throw }
      Start-Sleep -Seconds ([Math]::Min(30, [Math]::Pow(2,$attempt)))
    }
  }
}
function New-LocalFolderTree { param([string]$FolderSiteRelativeUrl,[string]$Destination)
  $allFolders = Get-PnPFolderItem -FolderSiteRelativeUrl $FolderSiteRelativeUrl -ItemType Folder -Recursive -ErrorAction Stop
  foreach ($fld in $allFolders) {
    $relSub = ($fld.ServerRelativeUrl -split "/$FolderSiteRelativeUrl/")[1]
    if ($null -ne $relSub -and $relSub -ne "") {
      $dir = Join-Path $Destination $relSub
      if (!(Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    }
  }
}
function Download-FolderRecursive {
  param([string]$FolderSiteRelativeUrl, [string]$Destination, [switch]$FullScanMode)
  New-Item -ItemType Directory -Path $Destination -Force | Out-Null
  New-LocalFolderTree -FolderSiteRelativeUrl $FolderSiteRelativeUrl -Destination $Destination
  $allFiles = Get-PnPFolderItem -FolderSiteRelativeUrl $FolderSiteRelativeUrl -ItemType File -Recursive -ErrorAction Stop
  Reset-Status
  if($FullScanMode){
    $todo = [System.Collections.Generic.List[object]]::new()
    foreach($f in $allFiles){
      try{ Get-PnPProperty -ClientObject $f -Property Length,TimeLastModified | Out-Null }catch{ continue }
      $rel=$f.ServerRelativeUrl; $after=($rel -split "/$FolderSiteRelativeUrl/")[1]
      $dir=Join-Path $Destination (Split-Path $after -Parent); $name=(Split-Path $after -Leaf)
      if(!(Test-Path $dir)){ New-Item -ItemType Directory -Path $dir -Force | Out-Null }
      $size=[int64]$f.Length; $rt=$f.TimeLastModified.ToUniversalTime(); $local=Join-Path $dir $name
      $need=$true; if(Test-Path $local){ $loc=Get-Item $local; if(([int64]$loc.Length -eq $size) -and ($loc.LastWriteTimeUtc -ge $rt)){$need=$false} }
      if($need){ $todo.Add([PSCustomObject]@{ Url=$rel; Dir=$dir; Name=$name; Size=$size; RT=$rt; Local=$local }) }
    }
    $script:Plan_TotalFiles=$todo.Count; Update-StatusLine
    foreach($t in $todo){
      $sw=[Diagnostics.Stopwatch]::StartNew()
      try{ Get-PnPFileWithRetry -Url $t.Url -Path $t.Dir -FileName $t.Name }catch{ $script:Processed_Files++; Update-StatusLine; continue }
      $sw.Stop(); try{ [IO.File]::SetLastWriteTimeUtc($t.Local,$t.RT) }catch{}
      $elapsed=[Math]::Max($sw.Elapsed.TotalSeconds,0.001); Add-SampleRate -bytes $t.Size -seconds $elapsed
      $script:Downloaded_Files++; $script:Processed_Files++; $script:Bytes_Downloaded+=$t.Size; Update-StatusLine
    }
    if($todo.Count -eq 0){ $script:Plan_TotalFiles=0; Update-StatusLine }
  } else {
    $script:Plan_TotalFiles=$allFiles.Count; Update-StatusLine
    foreach($f in $allFiles){
      try{ Get-PnPProperty -ClientObject $f -Property Length,TimeLastModified | Out-Null }catch{ $script:Processed_Files++; Update-StatusLine; continue }
      $rel=$f.ServerRelativeUrl; $after=($rel -split "/$FolderSiteRelativeUrl/")[1]
      $dir=Join-Path $Destination (Split-Path $after -Parent); $name=(Split-Path $after -Leaf)
      if(!(Test-Path $dir)){ New-Item -ItemType Directory -Path $dir -Force | Out-Null }
      $size=[int64]$f.Length; $rt=$f.TimeLastModified.ToUniversalTime(); $local=Join-Path $dir $name
      $need=$true; if(Test-Path $local){ $loc=Get-Item $local; if(([int64]$loc.Length -eq $size) -and ($loc.LastWriteTimeUtc -ge $rt)){$need=$false} }
      if($need){
        $sw=[Diagnostics.Stopwatch]::StartNew()
        try{ Get-PnPFileWithRetry -Url $rel -Path $dir -FileName $name }catch{ $script:Processed_Files++; Update-StatusLine; continue }
        $sw.Stop(); try{ [IO.File]::SetLastWriteTimeUtc($local,$rt) }catch{}
        $elapsed=[Math]::Max($sw.Elapsed.TotalSeconds,0.001); Add-SampleRate -bytes $size -seconds $elapsed
        $script:Downloaded_Files++; $script:Bytes_Downloaded+=$size
      }
      $script:Processed_Files++; Update-StatusLine
    }
  }
  Write-Host ""
}

# access + auto-add Site Admin (PnP -> SPO fallback)
function Ensure-Access-And-Connect {
  param([string]$SiteUrl, [string]$Label)
  try{
    Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Tenant $Tenant -DeviceLogin
    $null = Get-PnPWeb
    return $true
  }catch{
    $msg = $_.Exception.Message
    if(($msg -match 'unauthorized' -or $msg -match '403') -and -not [string]::IsNullOrWhiteSpace($AdminUPN)){
      Write-Warn "No access to '$Label'. Trying to add $AdminUPN as Site Admin…"
      # 1) PnP
      $ok = $false
      try{
        $adminConn = Ensure-AdminConnection
        Set-PnPTenantSite -Url $SiteUrl -Owners $AdminUPN -Connection $adminConn -ErrorAction Stop
        $ok = $true
      }catch{ Write-Warn "PnP add failed: $($_.Exception.Message)" }
      # 2) SPO fallback
      if(-not $ok){
        try{
          if (-not (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
            Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser -Force -AllowClobber
          }
          Import-Module Microsoft.Online.SharePoint.PowerShell -Force
          Connect-SPOService -Url $script:AdminUrl
          Set-SPOUser -Site $SiteUrl -LoginName $AdminUPN -IsSiteCollectionAdmin $true -ErrorAction Stop
          Write-Ok "Site admin added (SPO): $AdminUPN"
          $ok = $true
        }catch{ Write-Warn "SPO add failed: $($_.Exception.Message)" }
      }
      if($ok){
        Start-Sleep -Seconds 3
        Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Tenant $Tenant -DeviceLogin
        try { $null = Get-PnPWeb; return $true } catch { return $false }
      } else { return $false }
    } else { return $false }
  }
}

# find channel sites for given team (TEAMCHANNEL#0 + fallback prefix)
function Get-ChannelSitesForTeam {
  param([string]$TeamSiteUrl, $AdminConnection)
  $prefix = ($TeamSiteUrl -split "/sites/")[1]
  if([string]::IsNullOrWhiteSpace($prefix)){ return @() }
  $list1 = Get-PnPTenantSite -Template "TEAMCHANNEL#0" -Connection $AdminConnection |
           Where-Object { $_.Url -like ("*/sites/$prefix-*") }
  $list2 = Get-PnPTenantSite -Connection $AdminConnection |
           Where-Object { $_.Url -like ("*/sites/$prefix-*") }
  return ($list1 + $list2 | Sort-Object Url -Unique)
}

# backup a single site
function Backup-TeamSite {
  param([string]$SiteUrl, [string]$TeamDest, [string]$TeamNameForStatus)
  Write-Info "Connecting to site: $TeamNameForStatus"
  if(-not (Ensure-Access-And-Connect -SiteUrl $SiteUrl -Label $TeamNameForStatus)){
    Write-Warn "ERROR: $TeamNameForStatus – insufficient permissions (use -AdminUPN or add me as Site Admin)."
    return
  }
  New-Item -ItemType Directory -Path $TeamDest -Force | Out-Null

  $libs = @()
  if($AllLibraries){
    $libs = Get-DocLibraries
  }else{
    $internal,$title = Get-PrimaryDocLibName
    $obj = New-Object psobject -Property @{ Title=$title; RootFolder = New-Object psobject -Property @{ ServerRelativeUrl="/$internal" } }
    $libs = ,$obj
  }

  foreach($lib in $libs){
    $libTitle    = if([string]::IsNullOrWhiteSpace($lib.Title)){"Documents"}else{$lib.Title}
    $libInternal = (Split-Path $lib.RootFolder.ServerRelativeUrl -Leaf)
    $destLib     = Join-Path $TeamDest (Sanitize $libTitle)
    Write-Info "Library: $libTitle"
    Download-FolderRecursive -FolderSiteRelativeUrl $libInternal -Destination $destLib -FullScanMode:$FullScan
    Write-Ok   "OK: $libInternal -> $destLib (downloaded: $($script:Downloaded_Files) files)"
  }
}

# ========================= RUN =========================
Write-Info "Getting list of team sites (GROUP#0)…"
$adminConn = Ensure-AdminConnection
$teamSites = Get-PnPTenantSite -Template "GROUP#0" -Connection $adminConn | Sort-Object Url
if([string]::IsNullOrWhiteSpace($OnlySiteContains) -eq $false){
  $teamSites = $teamSites | Where-Object {
    $_.Url -like ("*" + $OnlySiteContains + "*") -or
    ($_.Title -and ($_.Title -like ("*" + $OnlySiteContains + "*")))
  }
  Write-Info ("Filtered by '{0}': {1}" -f $OnlySiteContains, ($teamSites | Measure-Object).Count)
}
Write-Ok ("Found team sites: {0}" -f $teamSites.Count)

foreach($site in $teamSites){
  try{
    $teamName   = if([string]::IsNullOrWhiteSpace($site.Title)) { ($site.Url -split "/")[-1] } else { $site.Title }
    $teamFolder = Join-Path $BackupRoot (Sanitize $teamName)

    # 1) main team (also downloads standard channels in "Documents")
    Backup-TeamSite -SiteUrl $site.Url -TeamDest $teamFolder -TeamNameForStatus $teamName

    # 2) channel sites (private/shared)
    if($IncludePrivateChannels){
      $chanSites = Get-ChannelSitesForTeam -TeamSiteUrl $site.Url -AdminConnection $adminConn
      if($chanSites.Count -gt 0){
        Write-Info ("Found channel sites for team '{0}': {1}" -f $teamName, $chanSites.Count)
        foreach($cs in $chanSites){
          try{
            $label = "$teamName – " + (($cs.Url -split "/")[-1])
            if(-not (Ensure-Access-And-Connect -SiteUrl $cs.Url -Label $label)){ Write-Warn "ERROR: $label – permissions."; continue }

            $web = Get-PnPWeb
            $team2,$chan = $web.Title -split "\s*-\s*", 2
            if([string]::IsNullOrWhiteSpace($team2)){ $team2 = $teamName }
            if([string]::IsNullOrWhiteSpace($chan)){  $chan  = ($cs.Url -split "/")[-1] }

            $teamDest = Join-Path $BackupRoot (Sanitize $team2)
            $destRoot = Join-Path $teamDest ("_private_channels\" + (Sanitize $chan))
            New-Item -ItemType Directory -Path $destRoot -Force | Out-Null

            # for channel sites, we default to only "Documents" (channel files live there)
            if($AllLibraries){
              $libs = Get-DocLibraries
            }else{
              $internal,$title = Get-PrimaryDocLibName
              $obj = New-Object psobject -Property @{ Title=$title; RootFolder = New-Object psobject -Property @{ ServerRelativeUrl="/$internal" } }
              $libs = ,$obj
            }

            foreach($lib in $libs){
              $libTitle    = if([string]::IsNullOrWhiteSpace($lib.Title)){"Documents"}else{$lib.Title}
              $libInternal = (Split-Path $lib.RootFolder.ServerRelativeUrl -Leaf)
              $destLib     = Join-Path $destRoot (Sanitize $libTitle)
              Write-Info "Library (channel): $libTitle"
              Download-FolderRecursive -FolderSiteRelativeUrl $libInternal -Destination $destLib -FullScanMode:$FullScan
              Write-Ok   "OK: $libInternal -> $destLib (downloaded: $($script:Downloaded_Files) files)"
            }
          }catch{
            Write-Warn "ERROR (channel site): $($cs.Url) – $($_.Exception.Message)"
          }
        }
      } else {
        Write-Info ("No channel sites found for team '{0}' (OK)." -f $teamName)
      }
    }
  }catch{
    Write-Warn "ERROR: $($site.Url) – $($_.Exception.Message)"
  }
}

Stop-Transcript | Out-Null
Write-Ok "`nDONE. Log: $logPath"
