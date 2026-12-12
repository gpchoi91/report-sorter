/**
 * 실행기 자동 작업 runbook(PowerShell 5.1, 모듈 없이 관리 ID 토큰으로 Graph·SharePoint REST를 부른다).
 * 메일 그룹 runbook(rs-mail-group-members, Exchange)과 섞지 않고 따로 둔다(권한 범위가 다름).
 *
 * 매개변수: Task(au|folder|graduates|calendar|duty|center|check), InputB64(base64 JSON, 작업마다 다름), Scheduled('1' = 예약 실행)
 * 설정: Automation 변수 RsTaskConfig(JSON, 구독 소유자·기여자만 바꿀 수 있음). 기능을 끄면(features.X.on=false) 그 작업은 하지 않는다.
 * 결과: 출력 마지막 줄 'RS_GRAPH:{json}' + '관리자 기록/실행기 결과 - {Task}.json'(예약 실행도 화면에서 볼 수 있게).
 *
 * 이 글 안에서는 PowerShell 역따옴표(`)와 '$' 다음 '{'를 쓰지 않는다(TS 템플릿 문자열이라서).
 */
import { AU_MARK } from './classPassword';
import { CAL_FILE } from './schoolCal';
import { SETTINGS_FILE } from './config';
import { DUTY_KINDS, KIND_SHEET_ROWS, TEACHER_SHEET, dutyFileOf } from './duty';

/** 담임 비밀번호 권한 목표(앱이 쓰고 실행기가 읽음, 관리자 기록 폴더) */
export const AU_WANT_FILE = '담임 비밀번호 권한 목표.json';
/** 관리자가 확인한 졸업생 정리 명단(관리자 기록 폴더) */
export const GRAD_FILE = '졸업생 계정 정리.json';

export const GRAPH_RUNBOOK_NAME = 'rs-graph-tasks';
/** 메일 그룹 runbook(1~5)과 겹치지 않게 6부터 */
export const GRAPH_RUNBOOK_VERSION = 9;

const SCRIPT = String.raw`<#
  __NAME__  RS_RUNBOOK_VERSION=__VERSION__
  Created by the report-sorter app (Admin > Runner tasks). Do not edit: the app overwrites it.
  Tasks: au (homeroom password rights), folder (admin record folder rights), graduates (approved graduate accounts),
         calendar (public ICS -> settings file), duty (duty excel teacher lists from groups),
         center (guarded Graph writes for the M365 center), check.
#>
param(
  [Parameter(Mandatory = $true)][string]$Task,
  [string]$InputB64 = '',
  [string]$Scheduled = '0'
)
function K([string]$b) { return [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b)) }
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$GRAPH = 'https://graph.microsoft.com'
$AU_MARK = (K '__K_AUMARK__')
$AU_ROLES = @('966707d0-3269-4727-9be2-8c3a10f19b9d', '729827e3-9c14-49f7-bb1b-9608f156bbb8', 'fe930be7-5e62-47db-91af-98c3a49a38b1')
$FILE_AU = (K '__K_FILEAU__')
$FILE_GRAD = (K '__K_FILEGRAD__')
$FILE_CAL = (K '__K_FILECAL__')
$RESULT_PREFIX = (K '__K_RESULT__')
$K_STUDENT = (K '__K_STUDENT__')
$K_GRADE = (K '__K_GRADE__')
$K_CLASS = (K '__K_CLASS__')
$FILE_SETTINGS = (K '__K_FILESETTINGS__')
$K_TEACHER = (K '__K_TEACHER__')
$K_NAMEHEAD = (K '__K_NAMEHEAD__')
$DUTY_KINDS = @(ConvertFrom-Json -InputObject (K '__K_DUTYKINDS__'))
$DUTY_ROWS = __DUTY_ROWS__
$MAX_CENTER_OPS = 400
$MAX_GRAD = 600

function Out-Result($obj) { Write-Output ('RS_GRAPH:' + ($obj | ConvertTo-Json -Compress -Depth 10)) }
function Low([string]$s) { if ($null -eq $s) { return '' }; return $s.Trim().ToLower() }
function Kst() { return [DateTime]::UtcNow.AddHours(9) }
function IsoNow() { return [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ') }

# ---------------------------------------------------------------- tokens and HTTP
$script:tokens = @{}
function Get-Token([string]$res) {
  if ($script:tokens.ContainsKey($res) -and $script:tokens[$res].exp -gt [DateTime]::UtcNow) { return $script:tokens[$res].t }
  $uri = $env:IDENTITY_ENDPOINT + '?resource=' + [uri]::EscapeDataString($res) + '&api-version=2019-08-01'
  $r = Invoke-RestMethod -Method Get -Uri $uri -Headers @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER; 'Metadata' = 'True' }
  $sec = 3000
  try { $sec = [int]$r.expires_in - 300 } catch { }
  if ($sec -lt 300) { $sec = 300 }
  $script:tokens[$res] = @{ t = [string]$r.access_token; exp = [DateTime]::UtcNow.AddSeconds($sec) }
  return [string]$r.access_token
}

function Read-ErrorText($err) {
  $msg = [string]$err.Exception.Message
  $txt = ''
  try { if ($err.ErrorDetails -and $err.ErrorDetails.Message) { $txt = [string]$err.ErrorDetails.Message } } catch { }
  if (-not $txt) {
    try {
      $resp = $err.Exception.Response
      if ($resp -and $resp.GetResponseStream) { $sr = New-Object IO.StreamReader($resp.GetResponseStream()); $txt = $sr.ReadToEnd() }
    } catch { }
  }
  if ($txt) {
    try {
      $j = ConvertFrom-Json -InputObject $txt
      if ($j.error -and $j.error.message) {
        if ($j.error.message.value) { return [string]$j.error.message.value }
        return [string]$j.error.message
      }
      if ($j.'odata.error' -and $j.'odata.error'.message) { return [string]$j.'odata.error'.message.value }
    } catch { }
    return $txt.Substring(0, [Math]::Min(300, $txt.Length))
  }
  return $msg
}

# Returns @{ s = status; b = parsed json (or $null); raw = text; e = error message }
function Invoke-Api([string]$method, [string]$url, $body, [string]$res, [hashtable]$extra) {
  for ($t = 0; $t -lt 4; $t++) {
    $h = @{ 'Authorization' = ('Bearer ' + (Get-Token $res)) }
    $ct = 'application/json; charset=utf-8'
    if ($extra) { foreach ($k in $extra.Keys) { if ($k -eq 'Content-Type') { $ct = [string]$extra[$k] } else { $h[$k] = $extra[$k] } } }
    $p = @{ Method = $method; Uri = $url; Headers = $h; UseBasicParsing = $true }
    if ($null -ne $body) {
      $text = $body
      if (-not ($body -is [string])) { $text = ($body | ConvertTo-Json -Depth 10 -Compress) }
      $p.Body = [Text.Encoding]::UTF8.GetBytes([string]$text)
      $p.ContentType = $ct
    }
    try {
      $r = Invoke-WebRequest @p
      $txt = ''
      if ($null -ne $r.Content) {
        if ($r.Content -is [byte[]]) { $txt = [Text.Encoding]::UTF8.GetString($r.Content) } else { $txt = [string]$r.Content }
      }
      if ($txt.Length -gt 0 -and [int][char]$txt[0] -eq 65279) { $txt = $txt.Substring(1) }
      $obj = $null
      $tt = $txt.TrimStart()
      if ($tt.StartsWith('{') -or $tt.StartsWith('[')) { try { $obj = ConvertFrom-Json -InputObject $txt } catch { $obj = $null } }
      return @{ s = [int]$r.StatusCode; b = $obj; raw = $txt }
    } catch {
      $s = 0
      try { $s = [int]$_.Exception.Response.StatusCode } catch { $s = 0 }
      $msg = Read-ErrorText $_
      $wait = 0
      try { $wait = [int]([string]$_.Exception.Response.Headers['Retry-After']) } catch { $wait = 0 }
      $again = ($s -eq 429) -or (($s -eq 502 -or $s -eq 503 -or $s -eq 504 -or $s -eq 0) -and $method -ne 'POST')
      if ($again -and $t -lt 3) {
        $w = 5 * ($t + 1)
        if ($wait -gt 0) { $w = [Math]::Min(60, $wait) }
        Start-Sleep -Seconds $w
        continue
      }
      return @{ s = $s; b = $null; raw = ''; e = $msg }
    }
  }
  return @{ s = 0; b = $null; raw = ''; e = 'retry limit' }
}

function G([string]$method, [string]$path, $body) {
  $url = $path
  if (-not $path.StartsWith('https://')) { $url = $GRAPH + '/v1.0' + $path }
  return Invoke-Api $method $url $body $GRAPH $null
}

# All pages of a GET list. Throws on error.
function G-All([string]$path) {
  $out = New-Object System.Collections.ArrayList
  $next = $path
  $guard = 0
  while ($next -and $guard -lt 300) {
    $guard++
    $r = G 'GET' $next $null
    if ($r.s -ge 400 -or $r.s -eq 0) { throw ('GET ' + $path + ': ' + $r.s + ' ' + $r.e) }
    foreach ($v in @($r.b.value)) { if ($null -ne $v) { [void]$out.Add($v) } }
    $next = [string]$r.b.'@odata.nextLink'
  }
  return ,$out.ToArray()
}

# not 'Sp': in Windows PowerShell 'sp' is an alias of Set-ItemProperty and aliases win over functions
function Sp-Call([string]$siteUrl, [string]$method, [string]$path, $body) {
  $origin = ([uri]$siteUrl).GetLeftPart([UriPartial]::Authority)
  $extra = @{ 'Accept' = 'application/json;odata=nometadata'; 'Content-Type' = 'application/json;odata=nometadata' }
  return Invoke-Api $method ($siteUrl.TrimEnd('/') + '/_api/' + $path) $body $origin $extra
}

# ---------------------------------------------------------------- config and files
$script:cfg = $null
function Load-Config() {
  $raw = [string](Get-AutomationVariable -Name 'RsTaskConfig')
  $c = ConvertFrom-Json -InputObject $raw
  if ($c -is [string]) { $c = ConvertFrom-Json -InputObject $c }
  if (-not $c -or -not $c.driveId -or -not $c.adminFolderId) { throw 'config incomplete' }
  $script:cfg = $c
}
function Feature-On([string]$k) {
  if (-not $script:cfg.features) { return $false }
  $f = $script:cfg.features.$k
  return ($f -and $f.on -eq $true)
}
function People([string]$which) {
  $list = @()
  foreach ($x in @($script:cfg.$which)) { $v = Low ([string]$x); if ($v) { $list += $v } }
  return ,$list
}
function Allowed-Editors() {
  $a = People 'admins'
  $m = People 'managers'
  return ,(@($a) + @($m))
}

function Item-Path([string]$folderId, [string]$name) {
  return '/drives/' + $script:cfg.driveId + '/items/' + $folderId + ':/' + [uri]::EscapeDataString($name)
}

# The runner's own app id (from its Graph token), to tell files it wrote itself
function Own-AppId() {
  if ($script:ownApp) { return $script:ownApp }
  try {
    $p = (Get-Token $GRAPH).Split('.')[1].Replace('-', '+').Replace('_', '/')
    while ($p.Length % 4) { $p += '=' }
    $j = ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($p)))
    $script:ownApp = Low ([string]$j.appid)
  } catch { $script:ownApp = '' }
  return $script:ownApp
}

# Read a JSON file in a folder: @{ missing; by (last modified email, '' if an app); body; at }
function Read-JsonFile([string]$folderId, [string]$name) {
  $base = Item-Path $folderId $name
  $m = G 'GET' ($base + '?$select=id,lastModifiedBy,lastModifiedDateTime') $null
  if ($m.s -eq 404) { return @{ missing = $true } }
  if ($m.s -ge 400 -or $m.s -eq 0) { throw ('read ' + $name + ': ' + $m.s + ' ' + $m.e) }
  $by = ''
  try { if ($m.b.lastModifiedBy.user) { $by = Low ([string]$m.b.lastModifiedBy.user.email) } } catch { }
  $appOnly = $false
  # written by this runner: the application is the runner's own app id (SharePoint may also fill a 'user' display name)
  try { $own = Own-AppId; if ($own -and $m.b.lastModifiedBy.application -and (Low ([string]$m.b.lastModifiedBy.application.id)) -eq $own -and -not ($m.b.lastModifiedBy.user -and $m.b.lastModifiedBy.user.email)) { $appOnly = $true } } catch { }
  $c = G 'GET' ('/drives/' + $script:cfg.driveId + '/items/' + $m.b.id + '/content') $null
  if ($c.s -ge 400 -or $c.s -eq 0) { throw ('read ' + $name + ': ' + $c.s + ' ' + $c.e) }
  $obj = $c.b
  if ($null -eq $obj -and $c.raw) { $obj = ConvertFrom-Json -InputObject $c.raw }
  return @{ missing = $false; by = $by; appOnly = $appOnly; body = $obj; at = [string]$m.b.lastModifiedDateTime }
}

function Write-JsonFile([string]$folderId, [string]$name, $obj) {
  $json = $obj | ConvertTo-Json -Depth 10 -Compress
  $r = Invoke-Api 'PUT' ($GRAPH + '/v1.0' + (Item-Path $folderId $name) + ':/content') $json $GRAPH @{ 'Content-Type' = 'application/json' }
  if ($r.s -ge 400 -or $r.s -eq 0) { throw ('write ' + $name + ': ' + $r.s + ' ' + $r.e) }
}

function Save-Result([string]$task, $res) {
  try {
    $res.task = $task
    $res.at = IsoNow
    $res.scheduled = ($Scheduled -eq '1')
    Write-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + $task + '.json') $res
  } catch { }
}

# ---------------------------------------------------------------- guards
$script:tenantAdmins = $null
# principal ids holding a tenant-wide directory role (active or eligible)
function Tenant-Admins() {
  if ($null -ne $script:tenantAdmins) { return $script:tenantAdmins }
  $set = @{}
  foreach ($a in (G-All '/roleManagement/directory/roleAssignments')) { if ([string]$a.directoryScopeId -eq '/') { $set[[string]$a.principalId] = $true } }
  try { foreach ($a in (G-All '/roleManagement/directory/roleEligibilitySchedules')) { if ([string]$a.directoryScopeId -eq '/') { $set[[string]$a.principalId] = $true } } }
  catch { if (-not ([string]$_.Exception.Message -match 'licen|P2|AadPremium|PIM')) { throw } }
  $script:tenantAdmins = $set
  return $set
}

$script:userGuard = @{}
# app admins, managers and extra protected accounts (Azure owners etc.) from the config
function Is-Protected([string]$upn, [string]$mail) {
  $list = @((Allowed-Editors)) + @((People 'protect'))
  $a = Low $upn; $b = Low $mail
  return (($a -and $list -contains $a) -or ($b -and $list -contains $b))
}
# Why this user must not be changed by the runner ('' = ok). Unreadable -> refuse.
function User-Guard([string]$id) {
  if ($script:userGuard.ContainsKey($id)) { return $script:userGuard[$id] }
  $why = ''
  try {
    $u = G 'GET' ('/users/' + $id + '?$select=id,userPrincipalName,mail,onPremisesSyncEnabled') $null
    if ($u.s -eq 404) { $why = 'user not found' }
    elseif ($u.s -ge 400 -or $u.s -eq 0) { $why = 'user unreadable: ' + $u.e }
    elseif ($u.b.onPremisesSyncEnabled -eq $true) { $why = 'synced from on-premises' }
    elseif (Is-Protected ([string]$u.b.userPrincipalName) ([string]$u.b.mail)) { $why = 'app admin or manager' }
    elseif ($script:myId -and $id -eq $script:myId) { $why = 'runner itself' }
    else {
      $adm = Tenant-Admins
      if ($adm.ContainsKey($id)) { $why = 'admin role' }
      else {
        $viaGroup = G-All ('/users/' + $id + '/transitiveMemberOf/microsoft.graph.directoryRole?$select=id')
        if (@($viaGroup).Count -gt 0) { $why = 'admin role' }
      }
    }
  } catch { $why = 'guard check failed: ' + [string]$_.Exception.Message }
  $script:userGuard[$id] = $why
  return $why
}

$script:groupGuard = @{}
$script:groupInfo = @{}
function Group-Guard([string]$id) {
  if ($script:groupGuard.ContainsKey($id)) { return $script:groupGuard[$id] }
  $why = ''
  $g = G 'GET' ('/groups/' + $id + '?$select=id,isAssignableToRole,groupTypes,membershipRule,onPremisesSyncEnabled,createdDateTime') $null
  if ($g.s -eq 404) { $why = 'group not found' }
  elseif ($g.s -ge 400 -or $g.s -eq 0) { $why = 'group unreadable: ' + $g.e }
  elseif ($g.b.isAssignableToRole -eq $true) { $why = 'role-assignable group' }
  elseif ($g.b.membershipRule -or (@($g.b.groupTypes) -contains 'DynamicMembership')) { $why = 'dynamic group' }
  elseif ($g.b.onPremisesSyncEnabled -eq $true) { $why = 'synced group' }
  if ($g.s -lt 300 -and $g.s -gt 0) { $script:groupInfo[$id] = $g.b }
  $script:groupGuard[$id] = $why
  return $why
}

function Who-Am-I() {
  try {
    $t = Get-Token $GRAPH
    $part = $t.Split('.')[1].Replace('-', '+').Replace('_', '/')
    while ($part.Length % 4) { $part += '=' }
    $j = ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($part)))
    return @{ oid = [string]$j.oid; roles = @($j.roles) }
  } catch { return @{ oid = ''; roles = @() } }
}

# ---------------------------------------------------------------- au: homeroom password rights
function Parse-AuClass([string]$desc) {
  if (-not $desc -or -not $desc.StartsWith($AU_MARK)) { return $null }
  $m = [regex]::Match($desc, '(\d)-(\d{1,2})\s*$')
  if (-not $m.Success) { return $null }
  $g = [int]$m.Groups[1].Value; $c = [int]$m.Groups[2].Value
  if ($g -lt 1 -or $g -gt 3 -or $c -lt 1) { return $null }
  return ([string]$g + '-' + [string]$c)
}

# Pure planner (tested): want classes, current AUs, id map, tenant admins -> plan
function Plan-Au($classes, $aus, [hashtable]$idOf, [hashtable]$admins, [string]$roleId, [string]$studentRe) {
  $byClass = @{}
  $dups = @()
  foreach ($a in $aus) { if (-not $byClass.ContainsKey($a.key)) { $byClass[$a.key] = $a } elseif ($dups -notcontains $a.key) { $dups += $a.key } }
  $seen = @{}
  $plan = New-Object System.Collections.ArrayList
  foreach ($w in $classes) {
    $k = [string]([int]$w.grade) + '-' + [string]([int]$w.cls)
    if ($seen.ContainsKey($k)) { continue }
    $seen[$k] = $true
    $cur = $null
    if ($byClass.ContainsKey($k)) { $cur = $byClass[$k] }
    $wantIds = @{}
    $missing = @()
    $refused = @()
    foreach ($e in @($w.students)) {
      $e = Low ([string]$e)
      if (-not $e) { continue }
      if (-not ($e -match $studentRe)) { $refused += $e; continue }
      if ($idOf.ContainsKey($e)) {
        $id = $idOf[$e]
        if ($admins.ContainsKey($id)) { $refused += $e } else { $wantIds[$id] = $e }
      } else { $missing += $e }
    }
    $has = @{}
    if ($cur) { foreach ($m in $cur.members) { $has[$m] = $true } }
    $add = @(); foreach ($id in $wantIds.Keys) { if (-not $has.ContainsKey($id)) { $add += $id } }
    $removeAll = @(); if ($cur) { foreach ($m in $cur.members) { if (-not $wantIds.ContainsKey($m)) { $removeAll += $m } } }
    $blank = 0; try { $blank = [int]$w.blankEmail } catch { }
    $hold = ($wantIds.Count -eq 0 -or $missing.Count -gt 0 -or $blank -gt 0 -or $refused.Count -gt 0)
    $remove = @(); if (-not $hold) { $remove = $removeAll }
    $tIds = @{}
    $tMissing = @()
    foreach ($e in @($w.teachers)) {
      $e = Low ([string]$e)
      if (-not $e) { continue }
      if ($idOf.ContainsKey($e)) { $tIds[$idOf[$e]] = $e } else { $tMissing += $e }
    }
    $curRoles = @(); if ($cur) { $curRoles = @($cur.roles | Where-Object { $AU_ROLES -contains [string]$_.roleDefinitionId }) }
    $hasRole = @{}
    foreach ($r in $curRoles) { if ([string]$r.roleDefinitionId -eq $roleId) { $hasRole[[string]$r.principalId] = $true } }
    $addRoles = @(); foreach ($id in $tIds.Keys) { if (-not $hasRole.ContainsKey($id)) { $addRoles += $id } }
    $removeRoles = @()
    # no teacher (or a teacher account not found): keep the current homeroom rights instead of taking them all away
    if ($tIds.Count -gt 0 -and $tMissing.Count -eq 0) { foreach ($r in $curRoles) { if (-not $tIds.ContainsKey([string]$r.principalId) -or [string]$r.roleDefinitionId -ne $roleId) { $removeRoles += [string]$r.id } } }
    $auId = ''; if ($cur) { $auId = $cur.id }
    [void]$plan.Add(@{ key = $k; grade = [int]$w.grade; cls = [int]$w.cls; auId = $auId; create = ($null -eq $cur); add = $add; remove = $remove; held = ($removeAll.Count - $remove.Count); addRoles = $addRoles; removeRoles = $removeRoles; missing = ($missing + $tMissing); refused = $refused })
  }
  foreach ($a in $aus) {
    if ($seen.ContainsKey($a.key) -or $byClass[$a.key] -ne $a) { continue }
    $rr = @(); foreach ($r in @($a.roles | Where-Object { $AU_ROLES -contains [string]$_.roleDefinitionId })) { $rr += [string]$r.id }
    if ($rr.Count -gt 0) { [void]$plan.Add(@{ key = $a.key; auId = $a.id; create = $false; add = @(); remove = @(); held = 0; addRoles = @(); removeRoles = $rr; missing = @(); refused = @(); orphan = $true }) }
  }
  return @{ classes = $plan.ToArray(); duplicates = $dups }
}

function Task-Au($inp) {
  $f = Read-JsonFile $script:cfg.adminFolderId $FILE_AU
  if ($f.missing) { return @{ ok = $false; error = 'want file missing' } }
  if ((Allowed-Editors) -notcontains $f.by) { return @{ ok = $false; error = 'want file edited by someone who is not an admin or manager'; by = $f.by } }
  $w = $f.body
  $roleId = [string]$w.roleId
  if ($AU_ROLES -notcontains $roleId) { return @{ ok = $false; error = 'role not allowed' } }
  $classes = @($w.classes)
  if ($classes.Count -eq 0) { return @{ ok = $false; error = 'no classes in want file' } }
  $studentRe = [string]$script:cfg.studentPattern
  if (-not $studentRe) { $studentRe = '^(?:\d{2}_)?\d{3,5}@' }
  $idOf = @{}
  $all = G-All '/users?$select=id,userPrincipalName,mail&$top=999'
  foreach ($u in $all) { $up = Low ([string]$u.userPrincipalName); if ($up -and -not $idOf.ContainsKey($up)) { $idOf[$up] = [string]$u.id } }
  foreach ($u in $all) { $ml = Low ([string]$u.mail); if ($ml -and -not $idOf.ContainsKey($ml)) { $idOf[$ml] = [string]$u.id } }
  $admins = Tenant-Admins
  $aus = @()
  foreach ($a in (G-All '/directory/administrativeUnits?$select=id,displayName,description&$top=999')) {
    $k = Parse-AuClass ([string]$a.description)
    if (-not $k) { continue }
    $members = @()
    foreach ($m in (G-All ('/directory/administrativeUnits/' + $a.id + '/members?$select=id&$top=999'))) {
      $t = [string]$m.'@odata.type'
      if (-not $t -or $t -match 'user') { $members += [string]$m.id }
    }
    $roles = G-All ('/roleManagement/directory/roleAssignments?$filter=' + [uri]::EscapeDataString("directoryScopeId eq '/administrativeUnits/" + $a.id + "'"))
    $aus += @{ key = $k; id = [string]$a.id; members = $members; roles = @($roles) }
  }
  $p = Plan-Au $classes $aus $idOf $admins $roleId $studentRe
  $force = $false
  try { if ($inp -and $inp.force -eq $true) { $force = $true } } catch { }
  $curTotal = 0; foreach ($a in $aus) { $curTotal += @($a.members).Count }
  $removeTotal = 0; $roleOut = 0; $curRolesN = 0
  foreach ($c in $p.classes) { $removeTotal += @($c.remove).Count; $roleOut += @($c.removeRoles).Count }
  foreach ($a in $aus) { $curRolesN += @($a.roles).Count }
  $bigMove = ($removeTotal -gt 30 -and $removeTotal -gt [Math]::Floor($curTotal * 0.3)) -or ($roleOut -gt 5 -and $roleOut -gt [Math]::Floor($curRolesN * 0.3))
  $res = @{ ok = $true; created = 0; added = 0; removed = 0; rolesAdded = 0; rolesRemoved = 0; heldRemove = 0; missing = 0; refused = 0; failed = @(); duplicates = @($p.duplicates); heldClasses = @() }
  foreach ($c in $p.classes) { if ([int]$c.held -gt 0) { $res.heldClasses += $c.key } }
  if ($bigMove -and -not $force) {
    # a big change (usually right after the new school year roster): change nothing until an admin confirms
    $res.bigMoveHeld = $removeTotal
    $res.bigMoveRoles = $roleOut
    $res.wantAt = $f.at
    return $res
  }
  foreach ($c in $p.classes) {
    $res.missing += @($c.missing).Count
    $res.refused += @($c.refused).Count
    $res.heldRemove += [int]$c.held
    $auId = [string]$c.auId
    if ($c.create) {
      $grade = [int]$c.grade; $cls = [int]$c.cls
      $r = G 'POST' '/directory/administrativeUnits' @{ displayName = ($K_STUDENT + $grade + $K_GRADE + $cls + $K_CLASS); description = ($AU_MARK + ' ' + $grade + '-' + $cls) }
      if ($r.s -ge 400 -or $r.s -eq 0) { $res.failed += ($c.key + ' create: ' + $r.e); continue }
      $auId = [string]$r.b.id; $res.created++
    }
    foreach ($id in @($c.add)) {
      $r = G 'POST' ('/directory/administrativeUnits/' + $auId + '/members/$ref') @{ '@odata.id' = ($GRAPH + '/v1.0/directoryObjects/' + $id) }
      if ($r.s -lt 300 -and $r.s -gt 0) { $res.added++ } elseif ($r.e -match 'already exist') { } else { $res.failed += ($c.key + ' add ' + $id + ': ' + $r.e) }
    }
    foreach ($id in @($c.remove)) {
      $r = G 'DELETE' ('/directory/administrativeUnits/' + $auId + '/members/' + $id + '/$ref') $null
      if (($r.s -lt 300 -and $r.s -gt 0) -or $r.s -eq 404) { $res.removed++ } else { $res.failed += ($c.key + ' remove ' + $id + ': ' + $r.e) }
    }
    foreach ($id in @($c.addRoles)) {
      $r = G 'POST' '/roleManagement/directory/roleAssignments' @{ roleDefinitionId = $roleId; principalId = $id; directoryScopeId = ('/administrativeUnits/' + $auId) }
      if ($r.s -lt 300 -and $r.s -gt 0) { $res.rolesAdded++ } elseif ($r.e -match 'already exist|conflict') { } else { $res.failed += ($c.key + ' role ' + $id + ': ' + $r.e) }
    }
    foreach ($id in @($c.removeRoles)) {
      $r = G 'DELETE' ('/roleManagement/directory/roleAssignments/' + $id) $null
      if (($r.s -lt 300 -and $r.s -gt 0) -or $r.s -eq 404) { $res.rolesRemoved++ } else { $res.failed += ($c.key + ' unrole ' + $id + ': ' + $r.e) }
    }
  }
  if (@($res.failed).Count -gt 0) { $res.ok = $false; $res.failed = @($res.failed | Select-Object -First 50) }
  $res.wantAt = $f.at
  return $res
}

# ---------------------------------------------------------------- folder: admin record folder rights
function Task-Folder() {
  $allowed = Allowed-Editors
  if (@($allowed).Count -eq 0) { return @{ ok = $false; error = 'no admins in config' } }
  $it = G 'GET' ('/drives/' + $script:cfg.driveId + '/items/' + $script:cfg.adminFolderId + '?$select=sharepointIds') $null
  if ($it.s -ge 400 -or $it.s -eq 0) { return @{ ok = $false; error = ('folder unreadable: ' + $it.e) } }
  $site = [string]$it.b.sharepointIds.siteUrl
  $item = "web/lists(guid'" + [string]$it.b.sharepointIds.listId + "')/items(" + [string]$it.b.sharepointIds.listItemId + ')'
  $owner = Sp-Call $site 'GET' 'web/associatedownergroup?$select=Id' $null
  $full = Sp-Call $site 'GET' 'web/roledefinitions/getbytype(5)?$select=Id' $null
  $edit = Sp-Call $site 'GET' 'web/roledefinitions/getbytype(3)?$select=Id' $null
  foreach ($x in @($owner, $full, $edit)) { if ($x.s -ge 400 -or $x.s -eq 0) { return @{ ok = $false; error = ('site unreadable: ' + $x.e) } } }
  $res = @{ ok = $true; broke = $false; added = @(); removed = @(); failed = @() }
  $u = Sp-Call $site 'GET' ($item + '?$select=HasUniqueRoleAssignments') $null
  if ($u.s -ge 400 -or $u.s -eq 0) { return @{ ok = $false; error = ('item unreadable: ' + $u.e) } }
  if (-not $u.b.HasUniqueRoleAssignments) {
    $b = Sp-Call $site 'POST' ($item + '/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)') $null
    if ($b.s -ge 400 -or $b.s -eq 0) { return @{ ok = $false; error = ('break inheritance: ' + $b.e) } }
    $res.broke = $true
  }
  $ra = Sp-Call $site 'GET' ($item + '/roleassignments?$expand=Member&$select=PrincipalId,Member/Email,Member/PrincipalType,Member/LoginName') $null
  if ($ra.s -ge 400 -or $ra.s -eq 0) { return @{ ok = $false; error = ('rights unreadable: ' + $ra.e) } }
  $now = @($ra.b.value)
  $ownerId = [int]$owner.b.Id
  if (-not ($now | Where-Object { [int]$_.PrincipalId -eq $ownerId })) {
    $x = Sp-Call $site 'POST' ($item + '/roleassignments/addroleassignment(principalid=' + $ownerId + ',roledefid=' + [int]$full.b.Id + ')') $null
    if ($x.s -ge 400 -or $x.s -eq 0) {
      Start-Sleep -Seconds 5
      $x = Sp-Call $site 'POST' ($item + '/roleassignments/addroleassignment(principalid=' + $ownerId + ',roledefid=' + [int]$full.b.Id + ')') $null
      if ($x.s -ge 400 -or $x.s -eq 0) { $res.failed += ('owner group: ' + $x.e); $res.ownerMissing = $true }
    }
  }
  # who already has rights (match e-mail or the login name tail)
  $kept = @()
  $drop = @()
  foreach ($r in $now) {
    if ([int]$r.PrincipalId -eq $ownerId) { continue }
    $isPerson = ($r.Member -and [int]$r.Member.PrincipalType -eq 1)
    $mail = ''; $login = ''
    if ($r.Member) { $mail = Low ([string]$r.Member.Email); $login = Low (([string]$r.Member.LoginName).Split('|')[-1]) }
    if ($isPerson -and (($mail -and $allowed -contains $mail) -or ($login -and $allowed -contains $login))) { if ($mail) { $kept += $mail }; if ($login) { $kept += $login }; continue }
    $drop += $r
  }
  # add first; take anyone away only when every admin and manager has rights (never lock everyone out)
  $addFailed = $false
  foreach ($mail in $allowed) {
    if ($kept -contains $mail) { continue }
    $eu = Sp-Call $site 'POST' 'web/ensureuser' @{ logonName = ('i:0#.f|membership|' + $mail) }
    if ($eu.s -ge 400 -or $eu.s -eq 0) { $res.failed += ('ensure ' + $mail + ': ' + $eu.e); $addFailed = $true; continue }
    $x = Sp-Call $site 'POST' ($item + '/roleassignments/addroleassignment(principalid=' + [int]$eu.b.Id + ',roledefid=' + [int]$edit.b.Id + ')') $null
    if ($x.s -ge 400 -or $x.s -eq 0) { $res.failed += ('add ' + $mail + ': ' + $x.e); $addFailed = $true } else { $res.added += $mail }
  }
  if ($addFailed) { $res.heldRemove = @($drop).Count }
  else {
    foreach ($r in $drop) {
      $who = ''
      if ($r.Member) { $who = [string]$r.Member.Email; if (-not $who) { $who = [string]$r.Member.LoginName } }
      $x = Sp-Call $site 'DELETE' ($item + '/roleassignments/getbyprincipalid(' + [int]$r.PrincipalId + ')') $null
      if ($x.s -ge 400 -or $x.s -eq 0) { $res.failed += ('remove ' + $who + ': ' + $x.e) } else { $res.removed += $who }
    }
  }
  if (@($res.failed).Count -gt 0) { $res.ok = $false }
  return $res
}

# ---------------------------------------------------------------- graduates: approved list only
function Direct-Licenses($u) {
  $out = @()
  foreach ($s in @($u.licenseAssignmentStates)) {
    if ($null -eq $s) { continue }
    if (-not $s.assignedByGroup -and [string]$s.state -ne 'Error' -and $out -notcontains [string]$s.skuId) { $out += [string]$s.skuId }
  }
  if (@($u.licenseAssignmentStates).Count -eq 0) { foreach ($l in @($u.assignedLicenses)) { if ($l) { $out += [string]$l.skuId } } }
  return ,$out
}

function Task-Graduates() {
  # previous per-account state: trusted only when the runner itself wrote it
  $prev = @{}
  $prevItems = @{}
  try {
    $old = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'graduates.json')
    if (-not $old.missing -and $old.appOnly -and $old.body.items) { $prevItems = $old.body.items; foreach ($p in $old.body.items.PSObject.Properties) { $prev[$p.Name] = $p.Value } }
  } catch { }
  $f = Read-JsonFile $script:cfg.adminFolderId $FILE_GRAD
  if ($f.missing) { return @{ ok = $true; note = 'no list'; items = $prevItems } }
  if ((People 'admins') -notcontains $f.by) { return @{ ok = $false; error = 'graduate list edited by someone who is not an admin'; by = $f.by; items = $prevItems } }
  $studentRe = [string]$script:cfg.studentPattern
  if (-not $studentRe) { $studentRe = '^(?:\d{2}_)?\d{3,5}@' }
  $now = Kst
  $today = $now.ToString('yyyy-MM-dd')
  $items = @{}
  $count = 0
  $done = @{ blocked = 0; deleted = 0; failed = 0; waiting = 0; skipped = 0 }
  foreach ($b in @($f.body.batches)) {
    if (-not $b -or $b.cancelled -eq $true) { continue }
    $blockOn = [string]$b.blockOn; $deleteOn = [string]$b.deleteOn
    if (-not ($blockOn -match '^\d{4}-\d{2}-\d{2}$') -or -not ($deleteOn -match '^\d{4}-\d{2}-\d{2}$')) { continue }
    # only batches an app admin approved
    if ((People 'admins') -notcontains (Low ([string]$b.approvedByMail))) { continue }
    # at least 7 days between blocking and deleting (checked here too, not only in the app); a bad date skips only this batch
    $minDelete = ''
    try { $minDelete = [DateTime]::ParseExact($blockOn, 'yyyy-MM-dd', $null).AddDays(7).ToString('yyyy-MM-dd'); [void][DateTime]::ParseExact($deleteOn, 'yyyy-MM-dd', $null) } catch { continue }
    if ($deleteOn -lt $minDelete) { continue }
    $off = @{}; foreach ($x in @($b.removed)) { $off[[string]$x] = $true }
    foreach ($s in @($b.users)) {
      if (-not $s) { continue }
      $id = [string]$s.id
      if (-not ($id -match '^[0-9a-fA-F-]{36}$') -or $off.ContainsKey($id) -or $items.ContainsKey($id)) { continue }
      $st = @{ upn = Low ([string]$s.upn); batch = [string]$b.id }
      if ($prev.ContainsKey($id)) { foreach ($k in @('blockedAt', 'licAt', 'deletedAt', 'goneAt', 'lic')) { if ($prev[$id].$k) { $st[$k] = $prev[$id].$k } } }
      $items[$id] = $st
      if ($st.deletedAt -or $st.goneAt) { continue }
      $count++
      if ($count -gt $MAX_GRAD) { $st.error = 'over the limit'; continue }
      if ($today -lt $blockOn) { $done.waiting++; continue }
      $u = G 'GET' ('/users/' + $id + '?$select=id,userPrincipalName,accountEnabled,assignedLicenses,licenseAssignmentStates,onPremisesSyncEnabled') $null
      if ($u.s -eq 404) { $st.goneAt = IsoNow; continue }
      if ($u.s -ge 400 -or $u.s -eq 0) { $st.error = ('read: ' + $u.e); $done.failed++; continue }
      $upn = Low ([string]$u.b.userPrincipalName)
      if ($upn -ne $st.upn) { $st.error = 'address changed since approval'; $done.skipped++; continue }
      if (-not ($upn -match $studentRe)) { $st.error = 'not a student account'; $done.skipped++; continue }
      $why = User-Guard $id
      if ($why) { $st.error = $why; $done.skipped++; continue }
      # someone signed the account back in after the runner blocked it: stop and let an admin look
      if ($st.blockedAt -and $u.b.accountEnabled -eq $true) { $st.error = 're-enabled after block'; $done.skipped++; continue }
      $st.Remove('error')
      if (-not $st.blockedAt) {
        $r = G 'PATCH' ('/users/' + $id) @{ accountEnabled = $false }
        if ($r.s -ge 400 -or $r.s -eq 0) { $st.error = ('block: ' + $r.e); $done.failed++; continue }
        [void](G 'POST' ('/users/' + $id + '/revokeSignInSessions') $null)
        $st.blockedAt = IsoNow; $done.blocked++
      }
      if (-not $st.licAt) {
        $lic = Direct-Licenses $u.b
        if (@($lic).Count -gt 0) {
          $r = G 'POST' ('/users/' + $id + '/assignLicense') @{ addLicenses = @(); removeLicenses = @($lic) }
          if ($r.s -ge 400 -or $r.s -eq 0) { $st.error = ('license: ' + $r.e); $done.failed++; continue }
          $st.lic = @($lic)
        }
        $st.licAt = IsoNow
      }
      # delete only on or after the delete day AND at least 7 days after the runner really blocked it
      $deleteFrom = ''
      try { $deleteFrom = [DateTime]::Parse([string]$st.blockedAt).ToUniversalTime().AddHours(9).AddDays(7).ToString('yyyy-MM-dd') } catch { $deleteFrom = '9999-12-31' }
      if ($today -lt $deleteOn -or $today -lt $deleteFrom) { $done.waiting++ }
      else {
        $r = G 'DELETE' ('/users/' + $id) $null
        if ($r.s -eq 404) { $st.goneAt = IsoNow }
        elseif ($r.s -ge 400 -or $r.s -eq 0) { $st.error = ('delete: ' + $r.e); $done.failed++ }
        else { $st.deletedAt = IsoNow; $done.deleted++ }
      }
    }
  }
  # keep the state of accounts no longer in the list (removed after a restore etc.)
  foreach ($k in $prev.Keys) { if (-not $items.ContainsKey($k)) { $items[$k] = $prev[$k] } }
  $res = @{ ok = ($done.failed -eq 0); items = $items; counts = $done; listAt = $f.at }
  if ($count -gt $MAX_GRAD) { $res.ok = $false; $res.error = 'too many accounts (max ' + $MAX_GRAD + ')' }
  return $res
}

# ---------------------------------------------------------------- calendar: public ICS -> settings file
# Read the school calendar account directly (app permission Calendars.Read); private events are left out
function Cal-FromMailbox() {
  $mb = Low ([string]$script:cfg.calMailbox)
  if (-not ($mb -match '^[^@\s/]+@[^@\s/]+$')) { return @{ ok = $false; error = 'no calendar account' } }
  $base = '/users/' + [uri]::EscapeDataString($mb) + '/calendar'
  $cid = [string]$script:cfg.calId
  if ($cid) { if (-not ($cid -match '^[A-Za-z0-9_=+/-]+$')) { return @{ ok = $false; error = 'bad calendar id' } }; $base = '/users/' + [uri]::EscapeDataString($mb) + '/calendars/' + [uri]::EscapeDataString($cid) }
  $now = Kst
  $from = $now.AddDays(-180).ToString('yyyy-MM-dd') + 'T00:00:00'
  $to = $now.AddDays(400).ToString('yyyy-MM-dd') + 'T00:00:00'
  $next = $GRAPH + '/v1.0' + $base + '/calendarView?startDateTime=' + $from + '&endDateTime=' + $to + '&$select=subject,isAllDay,isCancelled,start,end,sensitivity&$top=500'
  $events = New-Object System.Collections.ArrayList
  $guard = 0
  while ($next -and $guard -lt 60) {
    $guard++
    $r = Invoke-Api 'GET' $next $null $GRAPH @{ 'Prefer' = 'outlook.timezone="Korea Standard Time"' }
    if ($r.s -ge 400 -or $r.s -eq 0) { return @{ ok = $false; error = ('calendar read: ' + $r.s + ' ' + $r.e) } }
    foreach ($e in @($r.b.value)) {
      if (-not $e -or -not $e.subject -or $e.isCancelled -eq $true) { continue }
      if ($e.sensitivity -and [string]$e.sensitivity -ne 'normal') { continue }
      $st = ([string]$e.start.dateTime).Substring(0, 10)
      $en = ([string]$e.end.dateTime)
      if ($en.Length -ge 10) { $en = $en.Substring(0, 10) } else { $en = $st }
      if ($e.isAllDay -eq $true -and $en -gt $st) { $en = [DateTime]::ParseExact($en, 'yyyy-MM-dd', $null).AddDays(-1).ToString('yyyy-MM-dd') }
      elseif ($en -gt $st -and ([string]$e.end.dateTime).Substring(11, 8) -eq '00:00:00') { $en = [DateTime]::ParseExact($en, 'yyyy-MM-dd', $null).AddDays(-1).ToString('yyyy-MM-dd') }
      if ($en -lt $st) { $en = $st }
      [void]$events.Add(@{ start = $st; end = $en; name = ([string]$e.subject).Trim() })
    }
    $next = [string]$r.b.'@odata.nextLink'
  }
  if ($events.Count -eq 0) { return @{ ok = $false; error = 'calendar has no events' } }
  Write-JsonFile $script:cfg.settingsFolderId $FILE_CAL @{ v = 1; source = 'runner'; from = 'account'; at = (IsoNow); by = 'runner'; events = @($events) }
  return @{ ok = $true; events = $events.Count; from = 'account' }
}

function Task-Calendar() {
  if (-not $script:cfg.settingsFolderId) { return @{ ok = $false; error = 'no settings folder' } }
  $url = [string]$script:cfg.icsUrl
  $hasIcs = ($url -match '^https://[^\s]+$')
  $acct = $null
  if ($script:cfg.calMailbox) {
    $acct = Cal-FromMailbox
    if ($acct.ok -or -not $hasIcs) { return $acct }
  }
  if (-not $hasIcs) { return @{ ok = $false; error = 'no ics url' } }
  $res = Cal-FromIcs $url
  if ($acct -and $res.ok) { $res.accountError = $acct.error }
  return $res
}

function Cal-FromIcs([string]$url) {
  try { $r = Invoke-WebRequest -Uri $url -UseBasicParsing -MaximumRedirection 3 -TimeoutSec 60 } catch { return @{ ok = $false; error = ('ics fetch: ' + [string]$_.Exception.Message) } }
  try { if ($r.BaseResponse.ResponseUri -and $r.BaseResponse.ResponseUri.Scheme -ne 'https') { return @{ ok = $false; error = 'ics fetch: redirected away from https' } } } catch { }
  # read the bytes as UTF-8 (PowerShell 5.1 decodes text without a charset as ISO-8859-1)
  $txt = ''
  try { $ms = New-Object IO.MemoryStream; $r.RawContentStream.Position = 0; $r.RawContentStream.CopyTo($ms); $txt = [Text.Encoding]::UTF8.GetString($ms.ToArray()) } catch { $txt = '' }
  if (-not $txt) { if ($r.Content -is [byte[]]) { $txt = [Text.Encoding]::UTF8.GetString($r.Content) } else { $txt = [string]$r.Content } }
  if ($txt.Length -gt 0 -and [int][char]$txt[0] -eq 65279) { $txt = $txt.Substring(1) }
  if ($txt.Length -gt 8000000) { return @{ ok = $false; error = 'ics too large' } }
  if ($txt.IndexOf('BEGIN:VCALENDAR') -lt 0 -or $txt.IndexOf('END:VCALENDAR') -lt 0) { return @{ ok = $false; error = 'not a calendar' } }
  $n = ([regex]::Matches($txt, 'BEGIN:VEVENT')).Count
  # never replace a good file with an empty calendar
  if ($n -eq 0) { return @{ ok = $false; error = 'calendar has no events' } }
  Write-JsonFile $script:cfg.settingsFolderId $FILE_CAL @{ v = 1; source = 'runner'; from = 'ics'; at = (IsoNow); ics = $txt }
  return @{ ok = $true; events = $n; from = 'ics' }
}

# ---------------------------------------------------------------- duty: teacher lists of the duty excel files
# Same rules as the app (Admin > duty teachers): groups + added - removed, only t-number accounts, never write an empty list,
# only the teacher sheet (A:B) of each kind's file, the duty roster itself is never touched.
$USER_SEL = '$select=id,displayName,mail,userPrincipalName,accountEnabled'
function Name-Norm([string]$n) { if ($null -eq $n) { return '' }; return $n.Replace([string][char]0xFF08, '(').Replace([string][char]0xFF09, ')') }
function Name-Base([string]$n) { return ((Name-Norm $n) -replace ('\(.*\)|' + $K_TEACHER + '|\s'), '') }
function Name-Paren([string]$n) { $m = [regex]::Match((Name-Norm $n), '\(([^)]*)\)'); if ($m.Success) { return ($m.Groups[1].Value -replace '\s', '') }; return '' }
function Name-Key([string]$n) { $b = Name-Base $n; $p = Name-Paren $n; if ($p) { return ($b + '(' + $p + ')') }; return $b }
function Short-Name([string]$d) {
  $t = ([string]$d) -replace ('\s*[(\[{' + [string][char]0xFF08 + '].*$'), ''
  $t = $t.Trim()
  if ($t) { return $t }
  return ([string]$d).Trim()
}
function U-Mail($u) { if ($u.mail) { return [string]$u.mail }; return [string]$u.userPrincipalName }
function Duty-Key($t) { $m = Low ([string]$t.email); if ($m) { return $m }; return (Low ([string]$t.name)) }

function Duty-File($k, $links) {
  $link = ''
  try { if ($links) { $link = ([string]$links.($k.key)).Trim() } } catch { $link = '' }
  if ($link) {
    # a shared link is trusted only as saved by the subscription owner (RsTaskConfig), never resolved from the settings file
    $ref = $null
    try { if ($script:cfg.dutyFiles) { $ref = $script:cfg.dutyFiles.($k.key) } } catch { $ref = $null }
    if ($ref -and ([string]$ref.link).Trim() -eq $link -and $ref.driveId -and $ref.itemId) { return @{ d = [string]$ref.driveId; i = [string]$ref.itemId } }
    throw 'link changed'
  }
  $r = G 'GET' ((Item-Path $script:cfg.settingsFolderId $k.file) + '?$select=id') $null
  if ($r.s -eq 404) { throw 'no file' }
  if ($r.s -ge 400 -or $r.s -eq 0) { throw ('read file: ' + $r.s + ' ' + $r.e) }
  return @{ d = [string]$script:cfg.driveId; i = [string]$r.b.id }
}

function Duty-Range($f, [string]$addr) {
  return ('/drives/' + $f.d + '/items/' + $f.i + '/workbook/worksheets/' + [uri]::EscapeDataString($K_TEACHER) + '/range(address=''' + $addr + ''')')
}

# teacher sheet rows: @{ rows = @(@{ name; email }); span = last used data row count }
function Duty-Sheet($f) {
  $r = G 'GET' ((Duty-Range $f ('A1:B' + [string]($DUTY_ROWS + 1))) + '?$select=values') $null
  if ($r.s -eq 404) { throw ('no sheet: ' + $r.e) }
  if ($r.s -ge 400 -or $r.s -eq 0) { throw ('read sheet: ' + $r.s + ' ' + $r.e) }
  $vals = @($r.b.values)
  # the app writes from row 2 under the header; a sheet without it is not touched
  if ($vals.Count -eq 0 -or ([string]@($vals[0])[0]).Trim() -ne $K_NAMEHEAD) { throw 'no header' }
  $start = 1
  $rows = New-Object System.Collections.ArrayList
  $span = 0
  for ($i = $start; $i -lt $vals.Count; $i++) {
    $row = @($vals[$i])
    $nm = ''
    $em = ''
    if ($row.Count -gt 0 -and $null -ne $row[0]) { $nm = ([string]$row[0]).Trim() }
    if ($row.Count -gt 1 -and $null -ne $row[1]) { $em = ([string]$row[1]).Trim() }
    if ($nm -or $em) { $span = $i - $start + 1 }
    if ($nm) { [void]$rows.Add(@{ name = $nm; email = $em }) }
  }
  return @{ rows = $rows.ToArray(); span = $span }
}

function Duty-Members($p) {
  $users = New-Object System.Collections.ArrayList
  $groups = @(@($p.groups) | Where-Object { $_ -and $_.mail })
  # a group entry without an address must not turn into 'every account in the school'
  if (@(@($p.groups) | Where-Object { $_ }).Count -gt $groups.Count) { throw 'group without mail' }
  if ($groups.Count -gt 0) {
    foreach ($g in $groups) {
      $mail = ([string]$g.mail).Trim()
      $q = G 'GET' ('/groups?$select=id&$filter=' + [uri]::EscapeDataString("mail eq '" + $mail.Replace("'", "''") + "'")) $null
      if ($q.s -ge 400 -or $q.s -eq 0) { throw ('group read: ' + $q.s + ' ' + $q.e) }
      $gs = @(@($q.b.value) | Where-Object { $_ -and $_.id })
      if ($gs.Count -eq 0) { throw ('group not found: ' + $mail) }
      foreach ($u in (G-All ('/groups/' + $gs[0].id + '/transitiveMembers/microsoft.graph.user?' + $USER_SEL + '&$top=999'))) { [void]$users.Add($u) }
    }
  } else {
    foreach ($u in (G-All ('/users?' + $USER_SEL + '&$top=999'))) { [void]$users.Add($u) }
  }
  $seen = @{}
  $uniq = New-Object System.Collections.ArrayList
  foreach ($u in $users) { $id = [string]$u.id; if ($id -and -not $seen.ContainsKey($id)) { $seen[$id] = $true; [void]$uniq.Add($u) } }
  $inc = @()
  foreach ($x in @($p.include)) { if ($x) { $e = Low ([string]$x.email); if ($e) { $inc += $e } } }
  foreach ($e in $inc) {
    $have = $false
    foreach ($u in $uniq) { if ((Low (U-Mail $u)) -eq $e) { $have = $true; break } }
    if ($have) { continue }
    $r = G 'GET' ('/users/' + [uri]::EscapeDataString($e) + '?' + $USER_SEL) $null
    # a deleted account is skipped; any other error stops this kind (never drop someone because a read failed)
    if ($r.s -eq 404) { continue }
    if ($r.s -ge 400 -or $r.s -eq 0) { throw ('user read: ' + $r.s + ' ' + $r.e) }
    if ($r.b -and $r.b.id -and -not $seen.ContainsKey([string]$r.b.id)) { $seen[[string]$r.b.id] = $true; [void]$uniq.Add($r.b) }
  }
  $ex = @()
  foreach ($x in @($p.exclude)) { $e = Low ([string]$x); if ($e) { $ex += $e } }
  $out = New-Object System.Collections.ArrayList
  foreach ($u in $uniq) {
    $mail = U-Mail $u
    $lm = Low $mail
    $upn = Low ([string]$u.userPrincipalName)
    if ($inc -notcontains $lm) {
      if ($u.accountEnabled -eq $false) { continue }
      if ($upn.IndexOf('@') -lt 0 -or $upn.IndexOf('#ext#') -ge 0 -or $upn -match '^\d') { continue }
    }
    if ($ex -contains $lm) { continue }
    if ($lm -and $lm -notmatch '^t\d+@') { continue }
    [void]$out.Add(@{ name = (Short-Name ([string]$u.displayName)); email = $mail })
  }
  return ,$out.ToArray()
}

# a paren name ('Kim(Korean)') written for this account in the rows
function Find-Paren([string]$mail, [string]$base, $rows) {
  if (-not $mail) { return '' }
  foreach ($x in @($rows)) {
    if (-not $x) { continue }
    $n = [string]$x.name
    if ((Low ([string]$x.email)) -eq $mail -and (Name-Base $n) -eq $base -and (Name-Paren $n)) { return (Name-Key $n) }
  }
  return ''
}

# names to write: keep the paren name already in the sheets for that account; same-name teachers take it from the link table;
# unknown same-name teachers keep the plain name and are reported
function Duty-Names($list, $sheet, $links) {
  $byBase = @{}
  foreach ($t in @($list)) {
    $b = Name-Base $t.name
    $m = Low ([string]$t.email)
    if (-not $byBase.ContainsKey($b)) { $byBase[$b] = @() }
    if ($m -and $byBase[$b] -notcontains $m) { $byBase[$b] += $m }
  }
  $paren = @{}
  foreach ($x in (@($sheet) + @($links))) {
    if (-not $x) { continue }
    $n = [string]$x.name
    $pp = Name-Paren $n
    if (-not $pp) { continue }
    $b = Name-Base $n
    if (-not $paren.ContainsKey($b)) { $paren[$b] = @() }
    if ($paren[$b] -notcontains $pp) { $paren[$b] += $pp }
  }
  $unresolved = New-Object System.Collections.ArrayList
  $people = New-Object System.Collections.ArrayList
  foreach ($t in @($list)) {
    $b = Name-Base $t.name
    $m = Low ([string]$t.email)
    $name = [string]$t.name
    $fs = Find-Paren $m $b $sheet
    if ($fs) { $name = $fs }
    elseif (-not (Name-Paren $name) -and ((@($byBase[$b]).Count -gt 1) -or ($paren.ContainsKey($b) -and @($paren[$b]).Count -ge 2))) {
      $fl = Find-Paren $m $b $links
      if ($fl) { $name = $fl }
      else { $un = $name + '(' + [string]$t.email + ')'; if ($unresolved -notcontains $un) { [void]$unresolved.Add($un) } }
    }
    [void]$people.Add(@{ name = $name; email = [string]$t.email })
  }
  $sorted = @($people.ToArray() | Sort-Object -Culture 'ko-KR' -Property @{ Expression = { [string]$_.name } })
  return @{ people = $sorted; unresolved = $unresolved.ToArray() }
}

function Duty-Write($f, $people, [int]$span) {
  $rows = New-Object System.Collections.ArrayList
  foreach ($t in @($people | Select-Object -First $DUTY_ROWS)) { [void]$rows.Add(@([string]$t.name, [string]$t.email)) }
  $n = [Math]::Min($DUTY_ROWS, [Math]::Max($rows.Count, $span))
  while ($rows.Count -lt $n) { [void]$rows.Add(@('', '')) }
  $r = G 'PATCH' (Duty-Range $f ('A2:B' + [string]($n + 1))) @{ values = $rows.ToArray() }
  if ($r.s -ge 400 -or $r.s -eq 0) { throw ('write sheet: ' + $r.s + ' ' + $r.e) }
}

function Task-Duty($inp) {
  if (-not $script:cfg.settingsFolderId) { return @{ ok = $false; error = 'no settings file (folder)' } }
  $st = $null
  try { $st = Read-JsonFile $script:cfg.settingsFolderId $FILE_SETTINGS } catch { return @{ ok = $false; error = ('no settings file: ' + [string]$_.Exception.Message) } }
  if ($st.missing -or $null -eq $st.body) { return @{ ok = $false; error = 'no settings file' } }
  $set = $st.body
  $pools = $null
  $links = $null
  $hom = @()
  try { if ($set.duty) { $pools = $set.duty.pool } } catch { }
  try { if ($set.files) { $links = $set.files.duty } } catch { }
  try { $hom = @(@($set.homonyms) | Where-Object { $_ -and $_.name -and $_.email }) } catch { $hom = @() }
  $changes = New-Object System.Collections.ArrayList
  $skipped = New-Object System.Collections.ArrayList
  $kindErrors = New-Object System.Collections.ArrayList
  $unres = New-Object System.Collections.ArrayList
  $held = New-Object System.Collections.ArrayList
  # 'force' lifts the big-drop stop only for the kinds the admin confirmed
  $forceKinds = @()
  try { if ($inp -and $inp.force -eq $true) { $forceKinds = @(@($inp.kinds) | ForEach-Object { [string]$_ }) } } catch { $forceKinds = @() }
  $work = New-Object System.Collections.ArrayList
  $files = @{}
  foreach ($k in $DUTY_KINDS) {
    $p = $null
    try { if ($pools) { $p = $pools.($k.key) } } catch { $p = $null }
    if (-not $p -or (@(@($p.groups) | Where-Object { $_ }).Count -eq 0 -and @(@($p.include) | Where-Object { $_ }).Count -eq 0)) { continue }
    try {
      $f = Duty-File $k $links
      $fk = $f.d + '/' + $f.i
      # two kinds pointing at one file would overwrite each other every run
      if ($files.ContainsKey($fk)) { throw ('same file: ' + $files[$fk]) }
      $files[$fk] = $k.key
      $sh = Duty-Sheet $f
      [void]$work.Add(@{ k = $k; p = $p; f = $f; old = @($sh.rows); span = [int]$sh.span })
    } catch {
      $msg = [string]$_.Exception.Message
      if ($msg -eq 'no file') { [void]$skipped.Add(@{ kind = $k.key; why = 'no file' }) }
      else { [void]$kindErrors.Add(@{ kind = $k.key; error = $msg }) }
    }
  }
  foreach ($w in $work) {
    try {
      $list = Duty-Members $w.p
      # this kind's own sheet first, so a paren name written for this duty wins over another duty's
      $ref = @($w.old)
      foreach ($o in $work) { if ($o.k.key -ne $w.k.key) { $ref += @($o.old) } }
      $named = Duty-Names $list $ref $hom
      foreach ($u in @($named.unresolved)) { if ($u -and $unres -notcontains $u) { [void]$unres.Add($u) } }
      $people = @($named.people)
      # never empty a list because a group could not be read
      if ($people.Count -eq 0) { [void]$skipped.Add(@{ kind = $w.k.key; why = 'empty' }); continue }
      $old = @($w.old)
      $oldKeys = @($old | ForEach-Object { Duty-Key $_ })
      $newKeys = @($people | ForEach-Object { Duty-Key $_ })
      $added = @($people | Where-Object { $oldKeys -notcontains (Duty-Key $_) } | ForEach-Object { [string]$_.name })
      $removed = @($old | Where-Object { $newKeys -notcontains (Duty-Key $_) } | ForEach-Object { [string]$_.name })
      $renamed = 0
      foreach ($t in $people) { foreach ($o in $old) { if ((Duty-Key $o) -eq (Duty-Key $t) -and ([string]$o.name) -cne ([string]$t.name)) { $renamed++ } } }
      if ($added.Count -eq 0 -and $removed.Count -eq 0 -and $renamed -eq 0) { continue }
      # a wrong group can shrink the list at once: stop unless confirmed ('force')
      if (($forceKinds -notcontains $w.k.key) -and $removed.Count -ge 5 -and $removed.Count -gt [Math]::Floor($old.Count * 0.3)) {
        [void]$held.Add(@{ kind = $w.k.key; removed = $removed.Count; before = $old.Count; after = $people.Count })
        continue
      }
      Duty-Write $w.f $people $w.span
      [void]$changes.Add(@{ kind = $w.k.key; added = $added; removed = $removed; renamed = $renamed; total = $people.Count })
    } catch { [void]$kindErrors.Add(@{ kind = $w.k.key; error = [string]$_.Exception.Message }) }
  }
  # keep the last 30 runs that changed something (the app used to keep this log)
  $hist = New-Object System.Collections.ArrayList
  if ($changes.Count -gt 0) { [void]$hist.Add(@{ at = (IsoNow); changes = $changes.ToArray() }) }
  try {
    $prev = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'duty.json')
    if (-not $prev.missing -and $prev.appOnly -and $prev.body.history) { foreach ($h in @($prev.body.history)) { if ($h -and $hist.Count -lt 30) { [void]$hist.Add($h) } } }
  } catch { [void]$hist.Add(@{ at = (IsoNow); note = 'history unreadable' }) }
  return @{ ok = ($kindErrors.Count -eq 0); kinds = ($work.Count + $kindErrors.Count + @($skipped | Where-Object { $_.why -eq 'no file' }).Count); changes = $changes.ToArray(); skipped = $skipped.ToArray(); kindErrors = $kindErrors.ToArray(); held = $held.ToArray(); unresolved = $unres.ToArray(); history = $hist.ToArray() }
}

# ---------------------------------------------------------------- center: guarded Graph writes
$PATCH_KEYS = @('usageLocation', 'accountEnabled', 'passwordProfile', 'department', 'jobTitle', 'businessPhones', 'mobilePhone', 'officeLocation', 'givenName', 'surname', 'displayName', 'country')
$CREATE_USER_KEYS = @('accountEnabled', 'displayName', 'mailNickname', 'userPrincipalName', 'usageLocation', 'passwordProfile', 'department', 'jobTitle', 'surname', 'givenName', 'officeLocation', 'businessPhones', 'mobilePhone', 'country')
$CREATE_GROUP_KEYS = @('displayName', 'mailNickname', 'mailEnabled', 'securityEnabled', 'groupTypes', 'visibility', 'description', 'owners@odata.bind', 'members@odata.bind')
$GUID = '([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})'

function Keys-Of($b) { if ($null -eq $b) { return @() }; return @($b.PSObject.Properties | ForEach-Object { $_.Name }) }
function Ref-Id($b) {
  $v = [string]$b.'@odata.id'
  $m = [regex]::Match($v, ('^https://graph\.microsoft\.com/v1\.0/(?:directoryObjects|users)/' + $GUID + '\z'))
  if ($m.Success) { return $m.Groups[1].Value }
  return ''
}

# Security groups can carry Azure or app rights: members other than students only in Microsoft 365 groups or groups made in the last 30 days
function Member-Rule([string]$gid, [string]$uid) {
  $g = $script:groupInfo[$gid]
  if (-not $g) { return 'group unreadable' }
  if (@($g.groupTypes) -contains 'Unified') { return '' }
  try { if (([DateTime]::UtcNow - [DateTime]::Parse([string]$g.createdDateTime).ToUniversalTime()).TotalDays -le 30) { return '' } } catch { }
  $u = G 'GET' ('/users/' + $uid + '?$select=userPrincipalName') $null
  $re = [string]$script:cfg.studentPattern
  if (-not $re) { $re = '^(?:\d{2}_)?\d{3,5}@' }
  if ($u.s -lt 300 -and $u.s -gt 0 -and ((Low ([string]$u.b.userPrincipalName)) -match $re)) { return '' }
  return 'security group member must be a student'
}

# '' = allowed, else the reason. Pure apart from the guard lookups.
function Check-Op($o) {
  $m = ([string]$o.m).ToUpper()
  $p = [string]$o.p
  $b = $o.b
  if ($p -match '[?#]' -or $p -match '\.\.') { return 'bad path' }
  $x = [regex]::Match($p, ('^/users/' + $GUID + '\z'))
  if ($x.Success) {
    $id = $x.Groups[1].Value
    if ($m -eq 'PATCH') {
      foreach ($k in (Keys-Of $b)) { if ($PATCH_KEYS -notcontains $k) { return ('field not allowed: ' + $k) } }
      return (User-Guard $id)
    }
    if ($m -eq 'DELETE') { return (User-Guard $id) }
    return 'method not allowed'
  }
  $x = [regex]::Match($p, ('^/users/' + $GUID + '/(assignLicense|revokeSignInSessions)\z'))
  if ($x.Success) { if ($m -ne 'POST') { return 'method not allowed' }; return (User-Guard $x.Groups[1].Value) }
  $x = [regex]::Match($p, ('^/users/' + $GUID + '/manager/\$ref\z'))
  if ($x.Success) {
    if ($m -eq 'PUT') { if (-not (Ref-Id $b)) { return 'bad manager' } } elseif ($m -ne 'DELETE') { return 'method not allowed' }
    return (User-Guard $x.Groups[1].Value)
  }
  $x = [regex]::Match($p, ('^/directory/deletedItems/' + $GUID + '/restore\z'))
  if ($x.Success) {
    if ($m -ne 'POST') { return 'method not allowed' }
    $d = G 'GET' ('/directory/deletedItems/' + $x.Groups[1].Value) $null
    if ($d.s -eq 404) { return '' }
    if ($d.s -ge 400 -or $d.s -eq 0) { return ('deleted item unreadable: ' + $d.e) }
    if (-not ([string]$d.b.'@odata.type' -match 'user')) { return 'only users can be restored' }
    if (Is-Protected ([string]$d.b.userPrincipalName) ([string]$d.b.mail)) { return 'app admin or manager' }
    if ((Tenant-Admins).ContainsKey($x.Groups[1].Value)) { return 'admin role' }
    return ''
  }
  if ($p -eq '/users') {
    if ($m -ne 'POST') { return 'method not allowed' }
    foreach ($k in (Keys-Of $b)) { if ($CREATE_USER_KEYS -notcontains $k) { return ('field not allowed: ' + $k) } }
    return ''
  }
  if ($p -eq '/groups') {
    if ($m -ne 'POST') { return 'method not allowed' }
    foreach ($k in (Keys-Of $b)) { if ($CREATE_GROUP_KEYS -notcontains $k) { return ('field not allowed: ' + $k) } }
    if ($b.isAssignableToRole -eq $true) { return 'role-assignable group' }
    foreach ($k in @('owners@odata.bind', 'members@odata.bind')) {
      foreach ($v in @($b.$k)) { if ($v -and -not ([string]$v -match ('^https://graph\.microsoft\.com/v1\.0/(?:users|directoryObjects)/' + $GUID + '\z'))) { return 'bad owner or member' } }
    }
    return ''
  }
  $x = [regex]::Match($p, ('^/groups/' + $GUID + '\z'))
  if ($x.Success) {
    if ($m -ne 'DELETE') { return 'method not allowed' }
    $why = Group-Guard $x.Groups[1].Value
    if ($why) { return $why }
    $g = G 'GET' ('/groups/' + $x.Groups[1].Value + '?$select=createdDateTime') $null
    try { if (([DateTime]::UtcNow - [DateTime]::Parse([string]$g.b.createdDateTime).ToUniversalTime()).TotalDays -gt 30) { return 'only groups made in the last 30 days can be deleted' } } catch { return 'group age unknown' }
    return ''
  }
  $x = [regex]::Match($p, ('^/groups/' + $GUID + '/members/\$ref\z'))
  if ($x.Success) {
    if ($m -ne 'POST') { return 'method not allowed' }
    $why = Group-Guard $x.Groups[1].Value
    if ($why) { return $why }
    $mid = Ref-Id $b
    if (-not $mid) { return 'bad member' }
    $why = User-Guard $mid
    if ($why) { return $why }
    return (Member-Rule $x.Groups[1].Value $mid)
  }
  $x = [regex]::Match($p, ('^/groups/' + $GUID + '/members/' + $GUID + '/\$ref\z'))
  if ($x.Success) {
    if ($m -ne 'DELETE') { return 'method not allowed' }
    $why = Group-Guard $x.Groups[1].Value
    if ($why) { return $why }
    $why = User-Guard $x.Groups[2].Value
    if ($why) { return $why }
    return (Member-Rule $x.Groups[1].Value $x.Groups[2].Value)
  }
  return 'request not allowed'
}

function Task-Center($ops) {
  $list = @($ops)
  if ($list.Count -gt $MAX_CENTER_OPS) { return @{ ok = $false; error = ('too many (max ' + $MAX_CENTER_OPS + ')') } }
  $out = New-Object System.Collections.ArrayList
  for ($i = 0; $i -lt $list.Count; $i++) {
    $o = $list[$i]
    $why = ''
    try { $why = Check-Op $o } catch { $why = 'guard failed: ' + [string]$_.Exception.Message }
    if ($why) { [void]$out.Add(@{ i = $i; s = 422; e = ('runner refused: ' + $why) }); continue }
    $r = G ([string]$o.m) ([string]$o.p) $o.b
    $item = @{ i = $i; s = [int]$r.s }
    if ($r.e) { $item.e = [string]$r.e }
    if ($r.b -and $r.b.id -and ([string]$o.m).ToUpper() -eq 'POST' -and ($o.p -eq '/users' -or $o.p -eq '/groups')) {
      $item.b = @{ id = [string]$r.b.id; userPrincipalName = [string]$r.b.userPrincipalName; createdDateTime = [string]$r.b.createdDateTime }
      # a new account or group made by the runner is not an admin: allow the next steps without a slow check
      $script:userGuard[[string]$r.b.id] = ''
      $script:groupGuard[[string]$r.b.id] = ''
      if ($o.p -eq '/groups') { $script:groupInfo[[string]$r.b.id] = @{ groupTypes = @($o.b.groupTypes); createdDateTime = (IsoNow) } }
    }
    if ($script:userGuard.Count -gt 5000) { $script:userGuard = @{} }
    [void]$out.Add($item)
  }
  return @{ ok = $true; results = $out.ToArray() }
}

# ---------------------------------------------------------------- check
function Task-Check() {
  $me = Who-Am-I
  $res = @{ ok = $true; graphRoles = @($me.roles); site = ''; pim = 'ok' }
  try { [void](Tenant-Admins) } catch { $res.pim = [string]$_.Exception.Message; $res.ok = $false }
  try { $kids = G 'GET' ('/drives/' + $script:cfg.driveId + '/items/' + $script:cfg.adminFolderId + '/children?$select=name&$top=5') $null; if ($kids.s -ge 400 -or $kids.s -eq 0) { $res.folder = $kids.e; $res.ok = $false } else { $res.folder = 'ok' } } catch { $res.folder = [string]$_.Exception.Message; $res.ok = $false }
  try {
    $it = G 'GET' ('/drives/' + $script:cfg.driveId + '/items/' + $script:cfg.adminFolderId + '?$select=id,sharepointIds') $null
    if ($it.s -ge 400 -or $it.s -eq 0) { $res.site = ('graph: ' + $it.e); $res.ok = $false }
    else {
      $w = Sp-Call ([string]$it.b.sharepointIds.siteUrl) 'GET' 'web?$select=Title' $null
      if ($w.s -ge 400 -or $w.s -eq 0) { $res.site = ('sharepoint: ' + $w.e); $res.ok = $false } else { $res.site = 'ok' }
    }
  } catch { $res.site = [string]$_.Exception.Message; $res.ok = $false }
  return $res
}

# ---------------------------------------------------------------- main
function Main() {
  try { Load-Config } catch { Out-Result @{ ok = $false; stage = 'config'; error = ('config: ' + [string]$_.Exception.Message) }; return }
  $known = @('au', 'folder', 'graduates', 'calendar', 'duty', 'center', 'check')
  if ($known -notcontains $Task) { Out-Result @{ ok = $false; stage = 'input'; error = 'unknown task' }; return }
  if ($Task -ne 'check' -and -not (Feature-On $Task)) {
    $off = @{ ok = $false; stage = 'off'; error = 'feature off' }
    Out-Result $off
    return
  }
  $inp = $null
  if ($InputB64) {
    try { $inp = ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($InputB64))) } catch { Out-Result @{ ok = $false; stage = 'input'; error = 'bad input' }; return }
  }
  $script:myId = (Who-Am-I).oid
  $res = $null
  try {
    switch ($Task) {
      'au' { $res = Task-Au $inp }
      'folder' { $res = Task-Folder }
      'graduates' { $res = Task-Graduates }
      'calendar' { $res = Task-Calendar }
      'duty' { $res = Task-Duty $inp }
      'center' { $res = Task-Center $inp }
      'check' { $res = Task-Check }
    }
  } catch { $res = @{ ok = $false; stage = 'run'; error = [string]$_.Exception.Message } }
  if ($Task -eq 'graduates' -and $null -eq $res.items) {
    try { $old = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'graduates.json'); if (-not $old.missing -and $old.appOnly -and $old.body.items) { $res.items = $old.body.items } } catch { }
  }
  if ($Task -eq 'duty' -and $null -eq $res.history) {
    try { $old = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'duty.json'); if (-not $old.missing -and $old.appOnly -and $old.body.history) { $res.history = @($old.body.history) } } catch { }
  }
  if ($Task -ne 'center' -and $Task -ne 'check') { Save-Result $Task $res }
  # the log stays in the result file; the job output carries only this run
  if ($Task -eq 'duty' -and $res.history) { $res.Remove('history') }
  Out-Result $res
}

if (-not $env:RS_RUNBOOK_TEST) { Main }
`;

/** runbook 내용(버전 표시 포함) */
/** runbook 안 한글은 깨지지 않게 base64로 넣는다(PowerShell 5.1이 BOM 없는 UTF-8을 ANSI로 읽을 수 있음) */
export const RUNBOOK_TEXT: { [k: string]: string } = {
  AUMARK: AU_MARK,
  FILEAU: AU_WANT_FILE,
  FILEGRAD: GRAD_FILE,
  FILECAL: CAL_FILE,
  RESULT: '실행기 결과 - ',
  STUDENT: '학생 ',
  GRADE: '학년 ',
  CLASS: '반',
  FILESETTINGS: SETTINGS_FILE,
  TEACHER: TEACHER_SHEET,
  NAMEHEAD: '이름',
  DUTYKINDS: JSON.stringify(DUTY_KINDS.map((k) => ({ key: k.key, file: dutyFileOf(k) })))
};

function b64Utf8(s: string): string {
  const bytes = unescape(encodeURIComponent(s));
  return btoa(bytes);
}

/** runbook 내용(버전 표시 포함, ASCII만) */
export function graphRunbookScript(): string {
  let out = SCRIPT.replace('__NAME__', GRAPH_RUNBOOK_NAME).replace('__VERSION__', String(GRAPH_RUNBOOK_VERSION)).replace('__DUTY_ROWS__', String(KIND_SHEET_ROWS));
  Object.keys(RUNBOOK_TEXT).forEach((k) => {
    out = out.split(`__K_${k}__`).join(b64Utf8(RUNBOOK_TEXT[k]));
  });
  return out.replace(/\r?\n/g, '\r\n');
}
