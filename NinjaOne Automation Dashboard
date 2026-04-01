<#
PowerShell 5.1 compatible - NinjaOne Automation Dashboard
Writes HTML to an ORGANIZATION-level WYSIWYG custom field via API.

NinjaOne Script Variables (configure in the script editor under Parameters):
  - startDate : String   - Start date yyyy-MM-dd (e.g. 2026-01-01)
  - endDate   : String   - End date yyyy-MM-dd   (e.g. 2026-03-31)
  - toToday   : Checkbox - If checked, end date is overridden with today
#>

$ErrorActionPreference = "Stop"

# -----------------------------
# CONFIG
# -----------------------------
$BaseUrl          = 'https://eu.ninjarmm.com'
$TokenUrl         = "$BaseUrl/ws/oauth/token"
$DevicesUrl       = "$BaseUrl/v2/devices"
$DeviceDashboard  = "$BaseUrl/#/deviceDashboard"
$ClientId         = 'XXXX
$ClientSecret     = 'XXXX'
$WysiwygFieldName = 'automationGraph'

# Org ID — injected automatically when running on a device
$OrgId = if ($env:NINJA_ORGANIZATION_ID) { [int]$env:NINJA_ORGANIZATION_ID } else { 0 }
if ($OrgId -eq 0) { throw "Could not determine Organization ID." }
Write-Output "Target Organization ID: $OrgId"

# -----------------------------
# DATE RANGE FROM NINJA SCRIPT VARIABLES
# In NinjaOne script editor, add these Parameters:
#   Name: startDate  Type: String   Label: "Start Date (yyyy-MM-dd)"
#   Name: endDate    Type: String   Label: "End Date (yyyy-MM-dd)"
#   Name: toToday    Type: Checkbox Label: "To Today (ignore End Date)"
#
# NinjaOne passes them as environment variables at runtime.
# Date/time variables are passed as Unix timestamps (seconds since epoch).
# Checkbox variables are passed as "true" or "false" strings.
# -----------------------------
# NinjaOne script variable types (from official docs):
# Date     -> ISO 8601 string: "YYYY-MM-ddT00:00:00.000+00:00"
# DateTime -> ISO 8601 string: "YYYY-MM-ddTHH:MM:SS.SSSZ"
# Checkbox -> "true" or "false"
$paramStartDate = $env:startDate
$paramEndDate   = $env:endDate
$paramToToday   = $env:toToday
Write-Output "Raw startDate='$paramStartDate' endDate='$paramEndDate' toToday='$paramToToday'"

# epoch for Unix timestamp calculations
$epoch    = [datetime]::new(1970, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)
$useToday = ($paramToToday -eq 'true')

# Helper: extract yyyy-MM-dd directly from NinjaOne ISO string via regex.
# NinjaOne Date type sends: "2026-01-30T00:00:00.000Z" or "2026-01-30T08:00:00.000+01:00"
# We just grab the first 10 characters (the date part) — no timezone conversion needed.
function Get-NinjaDateString {
  param([string]$val)
  if ([string]::IsNullOrWhiteSpace($val)) { return $null }
  if ($val.Length -ge 10 -and $val.Substring(0,10) -match '^\d{4}-\d{2}-\d{2}$') {
    return $val.Substring(0,10)
  }
  return $null
}

function DateStringToUnixStart {
  param([string]$dateStr)  # "yyyy-MM-dd"
  $parts = $dateStr -split '-'
  # Use DateTimeOffset to guarantee UTC with no local timezone influence
  $dto = [System.DateTimeOffset]::new([int]$parts[0], [int]$parts[1], [int]$parts[2], 0, 0, 0, [System.TimeSpan]::Zero)
  return $dto.ToUnixTimeSeconds()
}

function DateStringToUnixEnd {
  param([string]$dateStr)  # "yyyy-MM-dd"
  $parts = $dateStr -split '-'
  $dto = [System.DateTimeOffset]::new([int]$parts[0], [int]$parts[1], [int]$parts[2], 23, 59, 59, 0, [System.TimeSpan]::Zero)
  return $dto.ToUnixTimeSeconds()
}

# Resolve end date string
if ($useToday) {
  $endDateStr = (Get-Date).ToString("yyyy-MM-dd")
  Write-Output "toToday checked - end set to today: $endDateStr"
} else {
  $endDateStr = Get-NinjaDateString $paramEndDate
  if ($null -eq $endDateStr) {
    $endDateStr = (Get-Date).ToString("yyyy-MM-dd")
    Write-Output "No valid end date - defaulting to today: $endDateStr"
  } else {
    Write-Output "End date: $endDateStr"
  }
}

# Resolve start date string
$startDateStr = Get-NinjaDateString $paramStartDate
if ($null -eq $startDateStr) {
  $startDateStr = (Get-Date).AddDays(-30).ToString("yyyy-MM-dd")
  Write-Output "No valid start date - defaulting to last 30 days: $startDateStr"
} else {
  Write-Output "Start date: $startDateStr"
}

# Sanity check — swap if end < start
if ($endDateStr -lt $startDateStr) {
  $tmp = $startDateStr; $startDateStr = $endDateStr; $endDateStr = $tmp
  Write-Output "Warning: end was before start - swapped."
}

Write-Output "Date range: $startDateStr to $endDateStr"

# Convert to Unix timestamps (UTC midnight start, UTC 23:59:59 end)
$afterUnix  = DateStringToUnixStart $startDateStr
$beforeUnix = DateStringToUnixEnd   $endDateStr
Write-Output "Unix range: after=$afterUnix before=$beforeUnix"

# Keep effectiveStart/effectiveEnd as DateTime for any downstream display use
$effectiveStart = [datetime]::ParseExact($startDateStr, "yyyy-MM-dd", $null)
$effectiveEnd   = [datetime]::ParseExact($endDateStr,   "yyyy-MM-dd", $null)

# Activities URL with date range filter
$ActivitiesUrl = "$BaseUrl/v2/activities?type=ACTION&status=in%28STARTED%2CIN_PROCESS%2CCOMPLETED%29&after=$afterUnix&before=$beforeUnix"
$ds = $effectiveStart.ToString("yyyy-MM-dd"); $de = $effectiveEnd.ToString("yyyy-MM-dd"); Write-Output "Fetching activities from $ds to $de"

# -----------------------------
# HELPERS
# -----------------------------
function Get-Prop {
  param($Obj, [string]$Name)
  if ($null -eq $Obj) { return $null }
  $p = $Obj.PSObject.Properties[$Name]
  if ($null -eq $p) { return $null }
  return $p.Value
}

function Get-ActivityResult {
  param($A)
  $r = Get-Prop $A 'activityResult'
  if ($r) { return $r }
  try {
    $pars = Get-Prop (Get-Prop (Get-Prop $A 'data') 'message') 'params'
    return Get-Prop $pars 'result'
  } catch { return $null }
}

function Get-ScriptName {
  param($A)
  $n = Get-Prop $A 'sourceName'
  if ($n) { return $n }
  try {
    $pars = Get-Prop (Get-Prop (Get-Prop $A 'data') 'message') 'params'
    return Get-Prop $pars 'action_name'
  } catch { return $null }
}

function Get-OutputText {
  param($A)
  try {
    $pars = Get-Prop (Get-Prop (Get-Prop $A 'data') 'message') 'params'
    $out = Get-Prop $pars 'output'
    if ($out) { return $out }
    return Get-Prop $pars 'output_message'
  } catch { return '' }
}

function Convert-UnixToDateTime {
  param($UnixVal)
  try {
    $ms = [long]([double]$UnixVal * 1000)
    return [DateTimeOffset]::FromUnixTimeMilliseconds($ms).LocalDateTime.ToString("yyyy-MM-dd HH:mm")
  } catch { return $UnixVal }
}

function Encode-Html {
  param([string]$s)
  return [System.Web.HttpUtility]::HtmlEncode($s)
}

function Truncate-Text {
  param([string]$s, [int]$max = 80)
  if (-not $s) { return '' }
  $firstLine = ($s -split "`n")[0].Trim()
  if ($firstLine.Length -gt $max) { return $firstLine.Substring(0, $max) + '...' }
  return $firstLine
}

function To-Invariant {
  param([double]$n)
  return $n.ToString("0.####", [System.Globalization.CultureInfo]::InvariantCulture)
}

# -----------------------------
# 1) TOKEN
# -----------------------------
Write-Output "Getting OAuth token..."
$tokenResponse = Invoke-RestMethod `
  -Uri $TokenUrl -Method POST `
  -ContentType "application/x-www-form-urlencoded" `
  -Body @{
    grant_type    = 'client_credentials'
    client_id     = $ClientId
    client_secret = $ClientSecret
    scope         = 'monitoring management'
  }
$accessToken = Get-Prop $tokenResponse 'access_token'
if (-not $accessToken) { throw "No access_token returned." }
Write-Output "Token OK."

$authHeaders = @{
  Accept        = 'application/json'
  Authorization = "Bearer $accessToken"
}

# -----------------------------
# 2) DEVICES
# -----------------------------
Write-Output "Getting devices..."
$devicesResponse = Invoke-RestMethod -Uri $DevicesUrl -Headers $authHeaders
$deviceMap  = @{}
$deviceList = if ($devicesResponse -is [System.Array]) { $devicesResponse } else { Get-Prop $devicesResponse 'devices' }
foreach ($d in $deviceList) {
  $id   = Get-Prop $d 'id'
  $name = Get-Prop $d 'systemName'
  if (-not $name) { $name = Get-Prop $d 'dnsName' }
  if (-not $name) { $name = Get-Prop $d 'hostname' }
  if ($id -and $name) { $deviceMap["$id"] = $name }
}
Write-Output ("Devices loaded: {0}" -f $deviceMap.Count)

# -----------------------------
# 3) ACTIVITIES
# -----------------------------
Write-Output "Getting activities (paginated)..."

# NinjaOne /v2/activities API (confirmed from working example):
# - &after=<unixTimestamp>  : return activities AFTER this time
# - &before=<unixTimestamp> : return activities BEFORE this time
# - &newerThan=<activityId> : pagination — return activities with ID older than this
# - &pageSize=200           : max per page
# - Activities returned newest-first
# Strategy: pass after/before for the date window, paginate with newerThan until no more results

# URL matches the working example format exactly — no status filter (fetch all, filter in PS)
$BaseActivitiesUrl = "$BaseUrl/v2/activities?type=ACTION&pageSize=200&after=$afterUnix&before=$beforeUnix"
[System.Collections.Generic.List[PSCustomObject]]$allActivities = @()
$newerThan = $null
$pageNum   = 0
$done      = $false

do {
  $pageNum++
  $pageUrl = $BaseActivitiesUrl
  if ($newerThan) { $pageUrl += "&newerThan=$newerThan" }

  $pageResponse = Invoke-RestMethod -Uri $pageUrl -Headers $authHeaders
  $page = Get-Prop $pageResponse 'activities'

  if (-not $page -or @($page).Count -eq 0) {
    Write-Output "Page $pageNum - no more items."
    $done = $true
    break
  }

  $pageCount = @($page).Count

  # API filters by date server-side; we still filter by status client-side
  foreach ($a in $page) {
    $sc = Get-Prop $a 'statusCode'
    if ($sc -in @('STARTED','IN_PROCESS','COMPLETED')) {
      $allActivities.Add($a)
    }
  }

  $totalCount = $allActivities.Count
  Write-Output "Page $pageNum - $pageCount items fetched (total: $totalCount)"

  # If this page is full, there may be more — paginate using min ID
  if ($pageCount -lt 200) {
    Write-Output "Last page received (less than 200 items). Done."
    $done = $true
  } else {
    $minId = ($page | ForEach-Object { [long](Get-Prop $_ 'id') } | Measure-Object -Minimum).Minimum
    if ($null -ne $minId -and $minId -gt 0) {
      $newerThan = $minId
    } else {
      $done = $true
    }
  }

} while (-not $done)

$activities = $allActivities
$actCount = $activities.Count
Write-Output "Total activities in date range: $actCount"

# If no activities found, build an empty dashboard (don't throw)
if ($activities.Count -eq 0) {
  $rangeStart = $effectiveStart.ToString("yyyy-MM-dd")
  $rangeEnd = $effectiveEnd.ToString("yyyy-MM-dd")
  Write-Output "No activities found in range $rangeStart to $rangeEnd - writing empty dashboard."
}

# -----------------------------
# 4) GROUP BY seriesUid
# -----------------------------
$seriesObjects = @()
$groups = @()
if ($activities.Count -gt 0) {
  $groups = $activities |
    Where-Object { $_ -and (Get-Prop $_ 'seriesUid') } |
    Group-Object -Property seriesUid
}

foreach ($g in $groups) {
  $events    = $g.Group
  $latest    = $events | Sort-Object activityTime -Descending | Select-Object -First 1
  $completed = $events |
    Where-Object { (Get-Prop $_ 'statusCode') -eq 'COMPLETED' } |
    Sort-Object activityTime -Descending | Select-Object -First 1

  $ref        = if ($completed) { $completed } else { $latest }
  $deviceId   = Get-Prop $ref 'deviceId'
  $deviceName = if ($deviceId -and $deviceMap.ContainsKey("$deviceId")) { $deviceMap["$deviceId"] } else { $null }

  $seriesObjects += [pscustomobject]@{
    SeriesUid     = $g.Name
    CurrentStatus = (Get-Prop $latest 'statusCode')
    Result        = Get-ActivityResult $ref
    ScriptName    = Get-ScriptName $ref
    DeviceId      = $deviceId
    DeviceName    = $deviceName
    Output        = Get-OutputText $ref
    ActivityTime  = (Get-Prop $latest 'activityTime')
  }
}

# -----------------------------
# 5) COUNTS
# -----------------------------
[int]$startedCount   = ($seriesObjects | Where-Object { $_.CurrentStatus -eq 'STARTED' }).Count
[int]$inProcCount    = ($seriesObjects | Where-Object { $_.CurrentStatus -eq 'IN_PROCESS' }).Count
[int]$completedCount = ($seriesObjects | Where-Object { $_.CurrentStatus -eq 'COMPLETED' }).Count
[int]$successCount   = ($seriesObjects | Where-Object { $_.CurrentStatus -eq 'COMPLETED' -and $_.Result -eq 'SUCCESS' }).Count
[int]$failureCount   = ($seriesObjects | Where-Object { $_.CurrentStatus -eq 'COMPLETED' -and $_.Result -eq 'FAILURE' }).Count

$stamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
Write-Output "Counts => STARTED=$startedCount IN_PROCESS=$inProcCount COMPLETED=$completedCount SUCCESS=$successCount FAILURE=$failureCount"

# -----------------------------
# 6) CHART SIZES (normalised 0..1)
# -----------------------------
$maxVal = [Math]::Max(1, [Math]::Max($startedCount, [Math]::Max($inProcCount, [Math]::Max($completedCount, [Math]::Max($successCount, $failureCount)))))

$startedSize   = To-Invariant ([Math]::Round($startedCount   / [double]$maxVal, 4))
$inProcSize    = To-Invariant ([Math]::Round($inProcCount    / [double]$maxVal, 4))
$completedSize = To-Invariant ([Math]::Round($completedCount / [double]$maxVal, 4))
$successSize   = To-Invariant ([Math]::Round($successCount   / [double]$maxVal, 4))
$failureSize   = To-Invariant ([Math]::Round($failureCount   / [double]$maxVal, 4))

# -----------------------------
# 7) FAILURE TABLE ROWS
# -----------------------------
$failedRuns  = $seriesObjects | Where-Object { $_.CurrentStatus -eq 'COMPLETED' -and $_.Result -eq 'FAILURE' }
$failureRows = ''

foreach ($f in $failedRuns) {
  $scriptName  = if ($f.ScriptName) { Encode-Html $f.ScriptName } else { '<em style="color:#bbb">Unknown</em>' }
  $shortOutput = Encode-Html (Truncate-Text $f.Output 80)
  $titleOutput = Encode-Html $f.Output
  $time        = if ($f.ActivityTime) { Convert-UnixToDateTime $f.ActivityTime } else { '-' }

  if ($f.DeviceName -and $f.DeviceId) {
    $deviceHtml = "<a href=""$DeviceDashboard/$($f.DeviceId)/overview"" target=""_blank"" style=""color:#3b82f6;text-decoration:none;font-weight:600;font-size:14px;"">$(Encode-Html $f.DeviceName)</a>"
  } elseif ($f.DeviceId) {
    $deviceHtml = "<a href=""$DeviceDashboard/$($f.DeviceId)/overview"" target=""_blank"" style=""color:#3b82f6;text-decoration:none;font-size:14px;"">Device #$($f.DeviceId)</a>"
  } else {
    $deviceHtml = '<em style="color:#bbb">-</em>'
  }

  $failureRows += "<tr>"
  $failureRows += "<td style=""padding:10px 14px;border-bottom:1px solid #e5e7eb;vertical-align:middle;white-space:nowrap;font-weight:600;font-size:14px;color:#111827;"">$scriptName</td>"
  $failureRows += "<td style=""padding:10px 14px;border-bottom:1px solid #e5e7eb;vertical-align:middle;white-space:nowrap;"">$deviceHtml</td>"
  $failureRows += "<td style=""padding:10px 14px;border-bottom:1px solid #e5e7eb;vertical-align:middle;color:#9ca3af;font-size:11px;"" title=""$titleOutput"">$shortOutput</td>"
  $failureRows += "<td style=""padding:10px 14px;border-bottom:1px solid #e5e7eb;vertical-align:middle;white-space:nowrap;font-size:14px;font-weight:500;color:#374151;"">$time</td>"
  $failureRows += "</tr>"
}

if (-not $failureRows) {
  $failureRows = "<tr><td colspan=""4"" style=""padding:20px 14px;text-align:center;color:#16a34a;font-weight:600;"">No failures found</td></tr>"
}

# -----------------------------
# 8) BUILD HTML
# -----------------------------
$dashboardHtml = @"
<style>
  .stat-card { flex:1; text-align:center; padding:18px 10px; border:1px solid #e5e7eb; border-radius:8px; margin:4px; background:#fff; }
  .stat-label { font-size:15px; font-weight:600; margin-bottom:6px; letter-spacing:0.03em; }
  .stat-value { font-size:32px; font-weight:800; line-height:1.1; }
  .fail-table { width:100%; border-collapse:collapse; font-size:13px; border:1px solid #e5e7eb; table-layout:fixed; }
  .fail-table th { background:#f9fafb; color:#6b7280; font-weight:700; padding:10px 14px; text-align:left; font-size:11px; text-transform:uppercase; letter-spacing:0.06em; border-bottom:1px solid #e5e7eb; white-space:nowrap; }
  .fail-table tbody tr:hover td { background:#fef2f2; }
  #ninja-chart { height:200px; max-width:100%; margin:0 0 16px 0; }
</style>

<div style="display:flex; flex-wrap:wrap; gap:4px; margin-bottom:16px;">
  <div class="stat-card">
    <div class="stat-label" style="color:#f59e0b;">Started</div>
    <div class="stat-value" style="color:#f59e0b;">$startedCount</div>
  </div>
  <div class="stat-card">
    <div class="stat-label" style="color:#3b82f6;">In Process</div>
    <div class="stat-value" style="color:#3b82f6;">$inProcCount</div>
  </div>
  <div class="stat-card">
    <div class="stat-label" style="color:#8b5cf6;">Completed</div>
    <div class="stat-value" style="color:#8b5cf6;">$completedCount</div>
  </div>
  <div class="stat-card">
    <div class="stat-label" style="color:#16a34a;">Success</div>
    <div class="stat-value" style="color:#16a34a;">$successCount</div>
  </div>
  <div class="stat-card">
    <div class="stat-label" style="color:#dc2626;">Failure</div>
    <div class="stat-value" style="color:#dc2626;">$failureCount</div>
  </div>
</div>

<table id="ninja-chart" class="charts-css bar show-labels show-primary-axis show-data-on-hover">
  <caption style="font-size:12px;font-weight:700;color:#6b7280;text-transform:uppercase;letter-spacing:0.05em;margin-bottom:8px;">Automation Overview</caption>
  <thead><tr><th scope="col">Status</th><th scope="col">Count</th></tr></thead>
  <tbody>
    <tr>
      <th scope="row" style="font-size:11px;color:#6b7280;width:80px;">Started</th>
      <td style="--size:$startedSize; --color:#f59e0b; background-color:#f59e0b !important;">
        <span class="data">$startedCount</span>
      </td>
    </tr>
    <tr>
      <th scope="row" style="font-size:11px;color:#6b7280;width:80px;">In Process</th>
      <td style="--size:$inProcSize; --color:#3b82f6; background-color:#3b82f6 !important;">
        <span class="data">$inProcCount</span>
      </td>
    </tr>
    <tr>
      <th scope="row" style="font-size:11px;color:#6b7280;width:80px;">Completed</th>
      <td style="--size:$completedSize; --color:#8b5cf6; background-color:#8b5cf6 !important;">
        <span class="data">$completedCount</span>
      </td>
    </tr>
    <tr>
      <th scope="row" style="font-size:11px;color:#6b7280;width:80px;">Success</th>
      <td style="--size:$successSize; --color:#16a34a; background-color:#16a34a !important;">
        <span class="data">$successCount</span>
      </td>
    </tr>
    <tr>
      <th scope="row" style="font-size:11px;color:#6b7280;width:80px;">Failure</th>
      <td style="--size:$failureSize; --color:#dc2626; background-color:#dc2626 !important;">
        <span class="data">$failureCount</span>
      </td>
    </tr>
  </tbody>
</table>

<div style="font-size:12px;font-weight:700;color:#dc2626;text-transform:uppercase;letter-spacing:0.06em;margin-bottom:8px;">Failed Automations</div>
<table class="fail-table">
  <thead>
    <tr>
      <th style="width:190px;">Script Name</th>
      <th style="width:240px;">Device</th>
      <th>Output / Error</th>
      <th style="width:140px;">Time</th>
    </tr>
  </thead>
  <tbody>$failureRows</tbody>
</table>

<div style="font-size:11px;color:#9ca3af;margin-top:10px;">Last updated: $stamp</div>
"@

# -----------------------------
# 9) WRITE TO ORG CUSTOM FIELD VIA API
# Endpoint: PATCH /v2/organization/{id}/custom-fields
# WYSIWYG fields MUST be sent as an object: { "fieldName": { "html": "<content>" } }
# Source: https://docs.mspp.io/ninjaone-auto-documentation/enhanced-ticketing-reports
# -----------------------------
Write-Output "Writing to organization custom field '$WysiwygFieldName' on org $OrgId..."

# Decode any HTML entities first (same as the ticketing report script)
$decodedHtml = [System.Web.HttpUtility]::HtmlDecode($dashboardHtml)

# Build body: field value must be @{ html = '...' } for WYSIWYG fields
$updateBody = @{
  $WysiwygFieldName = @{ 'html' = $decodedHtml }
}

# Serialize to JSON — use -Depth 10 to avoid truncation of nested objects
$bodyJson = $updateBody | ConvertTo-Json -Depth 10 -Compress

try {
  $response = Invoke-WebRequest `
    -Uri "$BaseUrl/v2/organization/$OrgId/custom-fields" `
    -Method PATCH `
    -Headers $authHeaders `
    -ContentType "application/json" `
    -Body ([System.Text.Encoding]::UTF8.GetBytes($bodyJson))

  Write-Output "Field updated successfully. HTTP $($response.StatusCode)"
} catch {
  $errBody = $_.Exception.Response
  if ($errBody) {
    try {
      $reader = New-Object System.IO.StreamReader($errBody.GetResponseStream())
      Write-Output "API error response: $($reader.ReadToEnd())"
    } catch {}
  }
  Write-Output "ERROR writing custom field: $_"
  throw
}
