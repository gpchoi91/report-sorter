/* eslint-disable max-lines */
/**
 * 실행기 자동 작업 runbook(PowerShell 5.1, 모듈 없이 관리 ID 토큰으로 Graph·SharePoint REST를 부른다).
 * 메일 그룹 runbook(rs-mail-group-members, Exchange)과 섞지 않고 따로 둔다(권한 범위가 다름).
 *
 * 매개변수: Task(au|folder|graduates|calendar|duty|roster|center|check), InputB64(base64 JSON, 작업마다 다름), Scheduled('1' = 예약 실행)
 * 설정: Automation 변수 RsTaskConfig(JSON, 구독 소유자·기여자만 바꿀 수 있음). 기능을 끄면(features.X.on=false) 그 작업은 하지 않는다.
 * 결과: 출력 마지막 줄 'RS_GRAPH:{json}' + '관리자 기록/실행기 결과 - {Task}.json'(예약 실행도 화면에서 볼 수 있게).
 *
 * 이 글 안에서는 PowerShell 역따옴표(`)와 '$' 다음 '{'를 쓰지 않는다(TS 템플릿 문자열이라서).
 */
import { AU_MARK } from './classPassword';
import { CAL_FILE } from './schoolCal';
import { DEFAULT_CONFIG, LEGACY_CONFIG_VALUES, SETTINGS_FILE } from './config';
import { ROLE_RECORD_FILE } from './adminRecord';
import { DUTY_KINDS, KIND_SHEET_ROWS, TEACHER_SHEET, dutyFileOf } from './duty';
import { IN_KINDS, OUT_KINDS } from './enrollment';
import { FORMAL_RULE } from './studentName';
import { ALWAYS_BLOCKED_TEAMS, STUDENT_UPN_RE } from './noStudentGroups';

/** ⑦ 학생 명단 맞추기: 학적변동에 이 구분으로 빠진 학생은 명단에 그대로 둔다(돌아올 학생, 계정도 그대로) */
export const ROSTER_KEEP_KINDS = ['휴학'];

/** 담임 비밀번호 권한 목표(앱이 쓰고 실행기가 읽음, 관리자 기록 폴더) */
export const AU_WANT_FILE = '담임 비밀번호 권한 목표.json';
/** 관리자가 확인한 졸업생 정리 명단(관리자 기록 폴더) */
export const GRAD_FILE = '졸업생 계정 정리.json';

export const GRAPH_RUNBOOK_NAME = 'rs-graph-tasks';
/**
 * 메일 그룹 runbook(1~5)과 겹치지 않게 6부터.
 * 25(12회차 g1): 그룹·팀 구성원 넣기(POST /groups/{id}/members/$ref)에 No-Student-Rule. 학생을 넣을 수 없는 팀
 *     (늘 막는 '대진고등학교' 팀 + 설정 noStudentTeams + 권한 명단 보호값)에 학생 모양 계정을 넣지 않음. 배포 뒤 '자동 작업 다시 준비하기' 한 번
 *     13회차 g2(R13F-6): 설정 파일 noStudentTeams를 실제로 읽어 합침(전에는 보호값만 봄).
 * 26(14회차 g3, R14F-3·R14C-5·R14C-6): 25는 운영에 나간 적이 없지만 내용이 두 번 바뀌어 숫자를 올림(개발 중 준비한 v25도 앱이 알아봄).
 *     설정 파일 목록을 못 읽으면 빈 목록으로 기억하지 않고 다음에 다시 읽으며, 그동안 학생 계정은 팀(메일 그룹 아님)에 넣지 않음.
 *     학생 판정은 앱 isStudentUpn과 같은 모양(STUDENT_UPN_RE)을 늘 쓰고, 실행기 설정 studentPattern은 막는 쪽으로만 더함
 * 27(15회차 g3, R15C-7·R15C-6·R15F-8): 보안 그룹 넣기(Member-Rule)·담임 비밀번호(Plan-Au)·졸업생 정리·학생 명단 맞추기 계정 찾기도
 *     같은 학생 판정(Is-Student-Upn: 앱 모양은 늘 학생, studentPattern은 더하기만)을 씀. 권한 명단(보호값)을 읽지 못하면
 *     실패를 기억하지 않고(한 실행에 3번까지 다시 읽음) 그동안 학생 계정은 팀(또는 팀인지 모르는 그룹)에 넣지 않음(메일 그룹은 그대로)
 * 28(6회차 전체 점검 R6D-2·3·4): PowerShell에서 @(return ,$목록 하는 함수)는 목록을 한 겹 더 싸므로 @((함수))로 고침.
 *     전에는 권한 명단 버전 기록을 못 읽어 기본 관리자만 믿었고(다른 관리자가 저장한 일을 거절, 보호값도 안 씀), 지도 당번 선생님 명단은 어느 지도도
 *     맞추지 않았고, 학생 명단 맞추기의 지난 기록이 기다릴 때마다 한 겹씩 싸였음. M365 담당자가 고친 M365 담당자 명단은 앱처럼 받지 않음(관리자만).
 *     사용 중지된 계정은 '더한 분'에 남아 있어도 지도 당번 명단에 넣지 않음(앱과 같음, R7A-2)
 */
export const GRAPH_RUNBOOK_VERSION = 28;

const SCRIPT = String.raw`<#
  __NAME__  RS_RUNBOOK_VERSION=__VERSION__
  Created by the report-sorter app (Admin > Runner tasks). Do not edit: the app overwrites it.
  Tasks: au (homeroom password rights), folder (admin record folder rights), graduates (approved graduate accounts),
         calendar (public ICS -> settings file), duty (duty excel teacher lists from groups),
         roster (enrollment changes -> student roster sheet), center (guarded Graph writes for the M365 center), check.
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
$FILE_ROLES = (K '__K_FILEROLES__')
$DEF_ADMIN = (K '__K_DEFADMIN__').Trim().ToLower()
$K_TEACHER = (K '__K_TEACHER__')
$K_NAMEHEAD = (K '__K_NAMEHEAD__')
# @((command)): the extra parentheses unwrap a list that a command hands over as one object. ConvertFrom-Json (5.1) does that
# with a JSON array, and so do the functions below that 'return ,list'. @(command) alone would keep it as a list in a list (v28)
$DUTY_KINDS = @((ConvertFrom-Json -InputObject (K '__K_DUTYKINDS__')))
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
      # read the bytes as UTF-8: PowerShell 5.1 decodes a body without a charset (a stored JSON file) as ISO-8859-1,
      # which broke Korean names in the carried-over run history (and broke them again on every run)
      try { if ($r.RawContentStream) { $ms = New-Object IO.MemoryStream; $r.RawContentStream.Position = 0; $r.RawContentStream.CopyTo($ms); $txt = [Text.Encoding]::UTF8.GetString($ms.ToArray()) } } catch { $txt = '' }
      if (-not $txt -and $null -ne $r.Content) {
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
# user ids (lower case) of these mails, looked up once per run (accounts without a mailbox and UPN != mail)
$script:idOf = @{}
function Ids-Of($mails) {
  $out = @()
  foreach ($m in @($mails)) {
    $k = Low ([string]$m)
    if (-not $k) { continue }
    if (-not $script:idOf.ContainsKey($k)) {
      $v = ''
      try { $u = G 'GET' ('/users/' + [uri]::EscapeDataString($k) + '?$select=id') $null; if ($u.s -lt 400 -and $u.s -ne 0 -and $u.b.id) { $v = Low ([string]$u.b.id) } } catch { }
      $script:idOf[$k] = $v
    }
    if ($script:idOf[$k]) { $out += $script:idOf[$k] }
  }
  return ,$out
}
# the person who last saved a file ($f from Read-JsonFile) is one of these mails (by mail, or by user id)
function Who-Ok($f, $mails) {
  $list = @($mails)
  if ($f.by -and $list -contains $f.by) { return $true }
  if ($f.byId -and ((Ids-Of $list) -contains $f.byId)) { return $true }
  return $false
}
# this mail is one of these mails (same user id counts too)
function Same-Person([string]$mail, $mails) {
  $m = Low $mail
  if (-not $m) { return $false }
  $list = @($mails)
  if ($list -contains $m) { return $true }
  $one = @((Ids-Of @($m)))
  if ($one.Count -eq 0) { return $false }
  return ((Ids-Of $list) -contains $one[0])
}

# Admin and M365 manager lists the runner trusts (same rule as the app, services/adminRecord.ts trustRoles).
# The role record (the app's role list file in the settings folder) keeps a version history. Trust starts at the newest
# version saved by the default admin (runner config defAdmin, written by the app from its deployed config; the baked-in
# value only when an old config has none). Later versions saved by an admin of the list at that point are taken whole;
# versions by anyone else change nothing (v28: like the app, an M365 manager cannot change the manager list either). A version
# whose content names a different writer than the version history is skipped (forged). A missing file (not moved yet, or deleted) trusts
# only the default admin, like the app (v21: the runner config lists are not trusted, so a deleted file cannot bring back
# someone removed). No default admin version (trimmed by a version limit) or a read error falls back to the runner config
# lists narrowed to the people still on the current role list (v20): an admin removed from the role list is not trusted
# again just because the chain could not be checked. The trusted version's guard (protected settings values) is kept too:
# the duty task uses its duty file links, name links and duty teacher pools instead of the settings file (v21, pools v22).
# While the role list is not trusted (missing, no default admin version, read error) tasks that take rights away only add
# (v22): the folder task does not remove anyone until the default admin confirms the role list move in the app.
$script:trusted = $null
$script:roleItemId = ''
function Def-Admin() {
  $d = ''
  try { $d = Low ([string]$script:cfg.defAdmin) } catch { }
  if (-not $d) { $d = $DEF_ADMIN }
  return $d
}
function Role-Mails($list) {
  $out = @()
  foreach ($p in @($list)) { if ($p) { $m = Low ([string]$p.email); if ($m) { $out += $m } } }
  return ,$out
}
function Role-Managers($rec) {
  if ($rec -and $rec.roles -and $rec.roles.m365) { return ,(Role-Mails $rec.roles.m365.managers) }
  return ,@()
}
# version author: @{ by; byId }
function Ver-Who($v) {
  $w = @{ by = ''; byId = '' }
  try { if ($v.lastModifiedBy.user) { $w.by = Low ([string]$v.lastModifiedBy.user.email); $w.byId = Low ([string]$v.lastModifiedBy.user.id) } } catch { }
  return $w
}
# the writer the app put in the content differs from the version history (both known, none matching)
function Ver-Forged($rec, $w) {
  $pairs = 0; $hit = 0
  $cb = ''; $ci = ''; $ca = ''
  try { $cb = Low ([string]$rec.by); $ci = Low ([string]$rec.byId); $ca = Low ([string]$rec.byAlt) } catch { }
  # byAlt: the writer's sign-in name when it differs from the mail (either may be in the version history)
  if ($cb -and $w.by) { $pairs++; if ($cb -eq $w.by -or ($ca -and $ca -eq $w.by)) { $hit++ } }
  if ($ci -and $w.byId) { $pairs++; if ($ci -eq $w.byId) { $hit++ } }
  return ($pairs -gt 0 -and $hit -eq 0)
}
# the version was saved by one of these mails (the record's ids table or a directory lookup for the user id)
function Ver-By($w, $mails, $rec) {
  $list = @($mails)
  if ($list.Count -eq 0) { return $false }
  if ($w.by -and $list -contains $w.by) { return $true }
  if (-not $w.byId) { return $false }
  try { foreach ($m in $list) { $i = Low ([string]$rec.ids.$m); if ($i -and $i -eq $w.byId) { return $true } } } catch { }
  return ((Ids-Of $list) -contains $w.byId)
}
function Role-Chain([string]$def) {
  $base = Item-Path $script:cfg.settingsFolderId $FILE_ROLES
  $m = G 'GET' ($base + '?$select=id,lastModifiedBy,lastModifiedDateTime') $null
  if ($m.s -eq 404) { return @{ why = 'role list missing'; missing = $true } }
  if ($m.s -ge 400 -or $m.s -eq 0) { throw ('read role list: ' + $m.s + ' ' + $m.e) }
  $id = [string]$m.b.id
  $script:roleItemId = $id
  $vers = @((G-All ('/drives/' + $script:cfg.driveId + '/items/' + $id + '/versions?$select=id,lastModifiedBy,lastModifiedDateTime')))
  if ($vers.Count -eq 0) { $vers = @(@{ id = ''; lastModifiedBy = $m.b.lastModifiedBy }) }
  $load = {
    param([int]$i)
    if ($i -eq 0) { $c = G 'GET' ('/drives/' + $script:cfg.driveId + '/items/' + $id + '/content') $null }
    else { $c = G 'GET' ('/drives/' + $script:cfg.driveId + '/items/' + $id + '/versions/' + [uri]::EscapeDataString([string]$vers[$i].id) + '/content') $null }
    if ($c.s -ge 400 -or $c.s -eq 0) { throw ('read role list version: ' + $c.s + ' ' + $c.e) }
    $o = $c.b
    if ($null -eq $o -and $c.raw) { try { $o = ConvertFrom-Json -InputObject $c.raw } catch { $o = $null } }
    # very old shape { admins: [...] }
    if ($o -and -not $o.roles -and $o.admins) { $o = @{ roles = @{ admins = @($o.admins) } } }
    if ($o -and $o.roles) { return $o }
    return $null
  }
  $start = -1; $cur = $null
  for ($i = 0; $i -lt $vers.Count -and $i -lt 500; $i++) {
    $w = Ver-Who $vers[$i]
    if (-not (Ver-By $w @($def) $null)) { continue }
    $r = & $load $i
    if ($r -and -not (Ver-Forged $r $w)) { $start = $i; $cur = $r; break }
  }
  if ($start -lt 0) {
    $lat = $null
    try { $lat = & $load 0 } catch { }
    return @{ why = 'no version saved by the default admin'; latest = $lat }
  }
  $admins = @((Role-Mails $cur.roles.admins))
  $mgrs = @((Role-Managers $cur))
  $loaded = 0
  for ($i = $start - 1; $i -ge 0; $i--) {
    $w = Ver-Who $vers[$i]
    $isDef = Ver-By $w @($def) $cur
    $isAdmin = (-not $isDef) -and (Ver-By $w $admins $cur)
    if (-not ($isDef -or $isAdmin)) { continue }
    $loaded++
    if ($loaded -gt 150) { throw 'role list has too many versions to check' }
    $r = & $load $i
    if (-not $r -or (Ver-Forged $r $w)) { continue }
    $cur = $r
    $admins = @((Role-Mails $r.roles.admins))
    $mgrs = @((Role-Managers $r))
  }
  if ($admins.Count -eq 0) { $admins = @($def) }
  $gd = $null
  try { $gd = $cur.guard } catch { $gd = $null }
  return @{ admins = $admins; managers = $mgrs; guard = $gd }
}
# The current content of the role list (not verified), or $null
function Role-Latest() {
  if (-not $script:roleItemId) { return $null }
  $c = G 'GET' ('/drives/' + $script:cfg.driveId + '/items/' + $script:roleItemId + '/content') $null
  if ($c.s -ge 400 -or $c.s -eq 0) { return $null }
  $o = $c.b
  if ($null -eq $o -and $c.raw) { try { $o = ConvertFrom-Json -InputObject $c.raw } catch { $o = $null } }
  if ($o -and -not $o.roles -and $o.admins) { $o = @{ roles = @{ admins = @($o.admins) } } }
  if ($o -and $o.roles) { return $o }
  return $null
}
# The runner config lists, kept only for people still on the current (unverified) role list. The default admin always stays.
# Narrowing only removes people, so an unverified role list can never add anyone.
function Narrow-To($t, $rec, [string]$def) {
  if (-not $rec -or -not $rec.roles) { return $t }
  $ra = @((Role-Mails $rec.roles.admins))
  $rm = @((Role-Managers $rec))
  $a = @(@($t.admins) | Where-Object { ($ra -contains (Low ([string]$_))) -or ((Low ([string]$_)) -eq $def) })
  if ($def -and -not ($a -contains $def)) { $a += $def }
  $g = @(@($t.managers) | Where-Object { $rm -contains (Low ([string]$_)) })
  return @{ admins = $a; managers = $g; source = ([string]$t.source + ' narrowed to the current role list') }
}
function Trusted-People() {
  if ($null -ne $script:trusted) { return $script:trusted }
  $t = @{ admins = @((People 'admins')); managers = @((People 'managers')); source = 'config' }
  $def = ''
  try {
    $def = Def-Admin
    if ($script:cfg.settingsFolderId -and $FILE_ROLES -and $def) {
      $c = Role-Chain $def
      if ($c.admins) { $t = @{ admins = @($c.admins); managers = @($c.managers); source = 'record'; guard = $c.guard } }
      elseif ($c.missing) { $t = @{ admins = @($def); managers = @(); source = 'default admin only (role list missing: the default admin confirms the role list move in the app)' } }
      else {
        $t.source = 'config (' + [string]$c.why + ')'
        if ($c.latest) { $t = Narrow-To $t $c.latest $def }
      }
    }
  } catch {
    $t.source = 'config (role list unreadable: ' + [string]$_.Exception.Message + ')'
    try { $t = Narrow-To $t (Role-Latest) $def } catch { }
    # a read error (not a missing list): the protected values are unknown, not empty (R15C-6)
    $t.unread = $true
  }
  $script:trusted = $t
  return $t
}
# The protected settings values of the trusted role list version ($null when not from the role list: missing, no default
# admin version, protection not started). When the role list could not be read this throws, so No-Student-Rule keeps students
# out of teams, and the failure is not remembered: the next call reads the role list again for the protected values only
# (the people lists stay as first read in this run), at most 3 times a run (R15C-6, R15F-8).
$script:guardRead = $null
$script:guardTries = 0
function Trusted-Guard() {
  $fresh = ($null -eq $script:trusted)
  $t = Trusted-People
  if (-not $t.unread) {
    if ($t.source -ne 'record') { return $null }
    return $t.guard
  }
  if ($null -ne $script:guardRead) { return $script:guardRead.guard }
  # just failed in Trusted-People above: do not read again at once
  if ($fresh) { throw 'role list unreadable' }
  if ($script:guardTries -ge 3) { throw 'role list unreadable' }
  $script:guardTries += 1
  $c = Role-Chain (Def-Admin)
  $g = $null
  if ($c.admins) { $g = $c.guard }
  $script:guardRead = @{ guard = $g }
  return $g
}
function Has-Key($o, [string]$k) {
  if ($null -eq $o) { return $false }
  if ($o -is [System.Collections.IDictionary]) { return $o.Contains($k) }
  return (@($o.PSObject.Properties | ForEach-Object { $_.Name }) -contains $k)
}
function Trusted-Admins() {
  $t = Trusted-People
  return ,@($t.admins)
}
function Allowed-Editors() {
  $t = Trusted-People
  return ,(@($t.admins) + @($t.managers))
}
# the role list is trusted (not the default admin only / config fallback): only then may a task remove rights (v22)
function Roles-Confirmed() {
  $t = Trusted-People
  return ([string]$t.source -eq 'record')
}
# where the trusted lists came from (the app shows why the role list is not confirmed yet, v23)
function Roles-Source() {
  try { return [string](Trusted-People).source } catch { return '' }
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
  $byId = ''
  try { if ($m.b.lastModifiedBy.user) { $by = Low ([string]$m.b.lastModifiedBy.user.email); $byId = Low ([string]$m.b.lastModifiedBy.user.id) } } catch { }
  $appOnly = $false
  # written by this runner: the application is the runner's own app id (SharePoint may also fill a 'user' display name)
  try { $own = Own-AppId; if ($own -and $m.b.lastModifiedBy.application -and (Low ([string]$m.b.lastModifiedBy.application.id)) -eq $own -and -not ($m.b.lastModifiedBy.user -and $m.b.lastModifiedBy.user.email)) { $appOnly = $true } } catch { }
  $c = G 'GET' ('/drives/' + $script:cfg.driveId + '/items/' + $m.b.id + '/content') $null
  if ($c.s -ge 400 -or $c.s -eq 0) { throw ('read ' + $name + ': ' + $c.s + ' ' + $c.e) }
  $obj = $c.b
  if ($null -eq $obj -and $c.raw) { $obj = ConvertFrom-Json -InputObject $c.raw }
  return @{ missing = $false; by = $by; byId = $byId; appOnly = $appOnly; body = $obj; at = [string]$m.b.lastModifiedDateTime }
}

# Run history carried from the last result file. Runners before v14 read that UTF-8 file as ISO-8859-1 and
# saved it again, so Korean names in old entries look like runs of accented Latin letters. Turn each run of Latin-1 / Windows-1252
# letters back into bytes and keep it only when it reads as strict UTF-8, again until nothing changes (at most 20).
# Done once: the saved result carries textFixed = true, and later runs leave the history alone.
$script:cp1252 = @{ 0x20AC = 0x80; 0x201A = 0x82; 0x0192 = 0x83; 0x201E = 0x84; 0x2026 = 0x85; 0x2020 = 0x86; 0x2021 = 0x87; 0x02C6 = 0x88; 0x2030 = 0x89; 0x0160 = 0x8A; 0x2039 = 0x8B; 0x0152 = 0x8C; 0x017D = 0x8E; 0x2018 = 0x91; 0x2019 = 0x92; 0x201C = 0x93; 0x201D = 0x94; 0x2022 = 0x95; 0x2013 = 0x96; 0x2014 = 0x97; 0x02DC = 0x98; 0x2122 = 0x99; 0x0161 = 0x9A; 0x203A = 0x9B; 0x0153 = 0x9C; 0x017E = 0x9E; 0x0178 = 0x9F }
$script:mojiRun = '[\u0080-\u00FF\u20AC\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u017D\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u017E\u0178]+'
$script:utf8Strict = New-Object System.Text.UTF8Encoding($false, $true)
function Fix-Run([string]$run) {
  $bytes = New-Object byte[] $run.Length
  for ($k = 0; $k -lt $run.Length; $k++) {
    $c = [int][char]$run[$k]
    if ($c -ge 0x80 -and $c -le 0xFF) { $bytes[$k] = [byte]$c }
    elseif ($script:cp1252.ContainsKey($c)) { $bytes[$k] = [byte]$script:cp1252[$c] }
    else { return $run }
  }
  try { return $script:utf8Strict.GetString($bytes) } catch { return $run }
}
function Fix-Text([string]$s) {
  if (-not $s -or $s -notmatch '[\u0080-\u00FF]') { return $s }
  $cur = $s
  $eval = [System.Text.RegularExpressions.MatchEvaluator]{ param($m) Fix-Run $m.Value }
  for ($i = 0; $i -lt 20; $i++) {
    $next = [regex]::Replace($cur, $script:mojiRun, $eval)
    if ($next -ceq $cur) { break }
    $cur = $next
  }
  return $cur
}
function Fix-Deep($v) {
  if ($null -eq $v) { return $null }
  if ($v -is [string]) { return (Fix-Text $v) }
  if ($v -is [System.Collections.IDictionary]) { foreach ($k in @($v.Keys)) { $v[$k] = Fix-Deep $v[$k] }; return $v }
  if ($v -is [System.Management.Automation.PSCustomObject]) { foreach ($p in @($v.PSObject.Properties)) { $p.Value = Fix-Deep $p.Value }; return $v }
  if ($v -is [System.Collections.IEnumerable]) { $out = New-Object System.Collections.ArrayList; foreach ($x in $v) { [void]$out.Add((Fix-Deep $x)) }; return ,$out.ToArray() }
  return $v
}
# the history array of a result file body, repaired once (see above)
function Prev-History($body) {
  $out = New-Object System.Collections.ArrayList
  $fix = ($body.textFixed -ne $true)
  foreach ($x in @($body.history)) {
    $y = $x
    if ($fix) { try { $y = Fix-Deep $x } catch { $y = $x } }
    [void]$out.Add($y)
  }
  return ,$out.ToArray()
}

function Write-JsonFile([string]$folderId, [string]$name, $obj) {
  $json = $obj | ConvertTo-Json -Depth 10 -Compress
  # UTF-8 bytes with the charset named, so readers do not guess another encoding
  $r = Invoke-Api 'PUT' ($GRAPH + '/v1.0' + (Item-Path $folderId $name) + ':/content') $json $GRAPH @{ 'Content-Type' = 'application/json; charset=utf-8' }
  if ($r.s -ge 400 -or $r.s -eq 0) { throw ('write ' + $name + ': ' + $r.s + ' ' + $r.e) }
}

# '' = saved, else why not. A lost result means the next run trusts an older state, so the caller puts the reason in the job output
function Save-Result([string]$task, $res) {
  try {
    $res.task = $task
    $res.at = IsoNow
    $res.scheduled = ($Scheduled -eq '1')
    Write-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + $task + '.json') $res
    return ''
  } catch { return ('result not saved: ' + [string]$_.Exception.Message) }
}

# center runs change accounts with the app identity: keep a server-side log (method, path, status, job id; no bodies, so no passwords)
function Save-CenterLog($ops, $res) {
  $list = @($ops)
  $st = @{}
  foreach ($r in @($res.results)) { if ($r) { $st[[int]$r.i] = [int]$r.s } }
  $rows = New-Object System.Collections.ArrayList
  for ($i = 0; $i -lt $list.Count -and $i -lt 300; $i++) {
    $s = 0; if ($st.ContainsKey($i)) { $s = $st[$i] }
    [void]$rows.Add(@{ m = ([string]$list[$i].m).ToUpper(); p = [string]$list[$i].p; s = $s })
  }
  $jid = ''
  try { $jid = [string]$PSPrivateMetadata.JobId.Guid } catch { }
  $hist = New-Object System.Collections.ArrayList
  [void]$hist.Add(@{ at = (IsoNow); job = $jid; ok = [bool]$res.ok; count = $list.Count; error = [string]$res.error; ops = $rows.ToArray() })
  try {
    $old = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'center.json')
    if (-not $old.missing -and $old.appOnly -and $old.body.history) { foreach ($h in @($old.body.history)) { if ($h -and $hist.Count -lt 30) { [void]$hist.Add($h) } } }
  } catch { }
  return (Save-Result 'center' @{ ok = [bool]$res.ok; history = $hist.ToArray() })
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
  # trusted lists and the runner config lists together (protect more, never less)
  $list = @((Allowed-Editors)) + @((People 'admins')) + @((People 'managers')) + @((People 'protect'))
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
  $g = G 'GET' ('/groups/' + $id + '?$select=id,isAssignableToRole,groupTypes,membershipRule,onPremisesSyncEnabled,createdDateTime,resourceProvisioningOptions') $null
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
function Plan-Au($classes, $aus, [hashtable]$idOf, [hashtable]$admins, [string]$roleId) {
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
      if (-not (Is-Student-Upn $e)) { $refused += $e; continue }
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
  if (-not (Who-Ok $f (Allowed-Editors))) { return @{ ok = $false; error = 'want file edited by someone who is not an admin or manager'; by = $f.by; rolesPending = (-not (Roles-Confirmed)); people = (Roles-Source) } }
  $w = $f.body
  $roleId = [string]$w.roleId
  if ($AU_ROLES -notcontains $roleId) { return @{ ok = $false; error = 'role not allowed' } }
  $classes = @($w.classes)
  if ($classes.Count -eq 0) { return @{ ok = $false; error = 'no classes in want file' } }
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
  $p = Plan-Au $classes $aus $idOf $admins $roleId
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
  if (-not $u.b.HasUniqueRoleAssignments -and -not (Roles-Confirmed)) {
    # still inheriting and the role list is not confirmed: breaking inheritance would drop every other admin and manager (v23)
    return @{ ok = $true; rolesPending = $true; waitInherit = $true; heldRemove = 0; added = @(); removed = @(); failed = @(); people = (Roles-Source) }
  }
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
  elseif (-not (Roles-Confirmed)) {
    # role list not confirmed yet (missing or untrusted): add only, never remove (v22)
    $res.heldRemove = @($drop).Count
    $res.rolesPending = $true
    $res.people = (Roles-Source)
  }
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
  $trustedAdmins = Trusted-Admins
  if (-not (Who-Ok $f $trustedAdmins)) { return @{ ok = $false; error = 'graduate list edited by someone who is not an admin'; by = $f.by; items = $prevItems; rolesPending = (-not (Roles-Confirmed)); people = (Roles-Source) } }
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
    if (-not (Same-Person ([string]$b.approvedByMail) $trustedAdmins)) { continue }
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
      if (-not (Is-Student-Upn $upn)) { $st.error = 'not a student account'; $done.skipped++; continue }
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
  }
  # no group: only the people added one by one below (never 'every account in the school')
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
    # a disabled account is left out even when added one by one (same as the app)
    if ($u.accountEnabled -eq $false) { continue }
    if ($inc -notcontains $lm) {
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
  # protected values from the role list win over the settings file (anyone can edit it): duty file links, name links (v21), duty teacher pools (v22)
  $tg = $null
  try { $tg = Trusted-Guard } catch { $tg = $null }
  if ($tg) {
    try { if (Has-Key $tg 'dutyFiles') { $links = $tg.dutyFiles } } catch { }
    try { if (Has-Key $tg 'dutyPool') { $pools = $tg.dutyPool } } catch { }
    try {
      if (Has-Key $tg 'homonyms') {
        $hk = @(@($tg.homonyms) | ForEach-Object { [string]$_ })
        $hom = @($hom | Where-Object { $hk -contains (([string]$_.name).Trim() + [string][char]1 + (Low ([string]$_.email))) })
      }
    } catch { }
  }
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
    if (-not $prev.missing -and $prev.appOnly -and $prev.body.history) { foreach ($h in (Prev-History $prev.body)) { if ($h -and $hist.Count -lt 30) { [void]$hist.Add($h) } } }
  } catch { [void]$hist.Add(@{ at = (IsoNow); note = 'history unreadable' }) }
  return @{ ok = ($kindErrors.Count -eq 0); kinds = ($work.Count + $kindErrors.Count + @($skipped | Where-Object { $_.why -eq 'no file' }).Count); changes = $changes.ToArray(); skipped = $skipped.ToArray(); kindErrors = $kindErrors.ToArray(); held = $held.ToArray(); unresolved = $unres.ToArray(); history = $hist.ToArray() }
}

# ---------------------------------------------------------------- roster: enrollment changes -> student roster sheet
$RW = (ConvertFrom-Json -InputObject (K '__K_ROSTERWORDS__'))
function Sq($s) { if ($null -eq $s) { return '' }; return (([string]$s) -replace '\s', '') }
# v24 like the app (studentName.ts): NKey = name key; Formal-Of = the note's formal name ('' if none or blank); Same-Student = an enroll name is the sheet or formal name
function NKey($s) { if ($null -eq $s) { return '' }; return ((([string]$s).Normalize([Text.NormalizationForm]::FormC)) -replace '\s', '').ToLowerInvariant() }
function Formal-Of($note) {
  $m = [regex]::Match((Cell-Text $note), [string]$RW.formalRe); if (-not $m.Success) { return '' }
  $v = (([regex]::Split($m.Groups[1].Value, [string]$RW.formalEnd))[0] -replace '\s+', ' ').Trim(); $k = NKey $v
  if (-not $k -or (@($RW.formalBlank) -contains $k) -or -not [regex]::IsMatch($k, [string]$RW.formalLetter)) { return '' }; return $v
}
function Same-Student($x, $name) { $k = NKey $name; if (-not $k) { return $false }; return ((NKey $x.name) -eq $k -or ([bool]$x.formal -and (NKey $x.formal) -eq $k)) }
function Cell-Text($v) { if ($null -eq $v) { return '' }; return ([string]$v).Trim() }
function Cell-Num($v) { $t = Cell-Text $v; $n = 0; if ([int]::TryParse($t, [ref]$n)) { return $n }; $d = 0.0; if ([double]::TryParse($t, [ref]$d)) { return [int][Math]::Floor($d) }; return 0 }
function Cell-Date($v) {
  if ($null -eq $v) { return '' }
  if ($v -is [double] -or $v -is [int] -or $v -is [long] -or $v -is [decimal]) {
    if ([double]$v -gt 1) { return ([DateTime]'1899-12-30').AddDays([Math]::Floor([double]$v)).ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
    return ''
  }
  $m = [regex]::Match(([string]$v).Trim(), '(\d{4})\D+(\d{1,2})\D+(\d{1,2})')
  if ($m.Success) { return ([int]$m.Groups[1].Value).ToString('0000') + '-' + ([int]$m.Groups[2].Value).ToString('00') + '-' + ([int]$m.Groups[3].Value).ToString('00') }
  return ''
}
function Col-Name([int]$n) { $s = ''; while ($n -gt 0) { $r = ($n - 1) % 26; $s = [string][char](65 + $r) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }; return $s }
function Addr-Start([string]$a) {
  $x = $a.Substring($a.LastIndexOf('!') + 1).Split(':')[0].Replace('$', '')
  $m = [regex]::Match($x, '^([A-Z]+)(\d+)')
  $col = 0
  foreach ($ch in $m.Groups[1].Value.ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
  return @{ col = $col; row = [int]$m.Groups[2].Value }
}
function Wb-Sheet($f, [string]$sheet) { return ('/drives/' + $f.driveId + '/items/' + $f.itemId + '/workbook/worksheets/' + [uri]::EscapeDataString($sheet)) }
# a sheet protected without a password: lift it for the writes, then put the same protection back
function Wb-Unlock($f, [string]$sheet) {
  $p = G 'GET' ((Wb-Sheet $f $sheet) + '/protection') $null
  if ($p.s -ge 400 -or $p.s -eq 0 -or -not $p.b -or -not $p.b.protected) { return $null }
  $u = G 'POST' ((Wb-Sheet $f $sheet) + '/protection/unprotect') @{}
  if ($u.s -ge 400 -or $u.s -eq 0) {
    $again = G 'GET' ((Wb-Sheet $f $sheet) + '/protection') $null
    if ($again.s -ge 400 -or $again.s -eq 0 -or -not $again.b -or $again.b.protected) { throw ('roster sheet protected: ' + $u.s + ' ' + $u.e) }
  }
  $o = @{}
  if ($p.b.options) { foreach ($q in $p.b.options.PSObject.Properties) { $o[$q.Name] = $q.Value } }
  return @{ options = $o }
}
function Wb-Relock($f, [string]$sheet, $lock) {
  if (-not $lock) { return $true }
  $r = G 'POST' ((Wb-Sheet $f $sheet) + '/protection/protect') @{ options = $lock.options }
  if ($r.s -ge 400 -or $r.s -eq 0) { $r = G 'POST' ((Wb-Sheet $f $sheet) + '/protection/protect') @{} }
  return -not ($r.s -ge 400 -or $r.s -eq 0)
}
function Wb-Used($f, [string]$sheet, [string]$what) {
  $r = G 'GET' ((Wb-Sheet $f $sheet) + '/usedRange(valuesOnly=true)?$select=address,values') $null
  if ($r.s -eq 404) { throw ('no ' + $what + ' sheet') }
  if ($r.s -ge 400 -or $r.s -eq 0) { throw ('read ' + $what + ': ' + $r.s + ' ' + $r.e) }
  return $r.b
}
function Wb-Do($f, [string]$sheet, [string]$method, [string]$tail, $body, [string]$what) {
  $r = G $method ((Wb-Sheet $f $sheet) + $tail) $body
  if ($r.s -ge 400 -or $r.s -eq 0) { throw ($what + ': ' + $r.s + ' ' + $r.e) }
}
function School-Year() { $k = Kst; if ($k.Month -ge 3) { return $k.Year }; return ($k.Year - 1) }
function Five([int]$g, [int]$c, [int]$n) { return ([string]$g + $c.ToString('00') + $n.ToString('00')) }

# the year's input sheet of the enrollment workbook (same rule as the app)
function Enroll-Sheet($f, [int]$year) {
  $r = G 'GET' ('/drives/' + $f.driveId + '/items/' + $f.itemId + '/workbook/worksheets?$select=name') $null
  if ($r.s -ge 400 -or $r.s -eq 0) { throw ('read enroll: ' + $r.s + ' ' + $r.e) }
  $names = @(@($r.b.value) | ForEach-Object { [string]$_.name })
  foreach ($n in $names) { if (($n.Trim() -replace '\s+', ' ') -eq ([string]$year + $RW.yearWord + ' ' + $RW.enrollWord)) { return $n } }
  $cand = @($names | Where-Object { (Sq $_).StartsWith([string]$year + $RW.yearWord) -and (Sq $_).IndexOf($RW.enrollWord) -gt 0 } | Sort-Object)
  if ($cand.Count -gt 0) { return $cand[0] }
  return ''
}

# latest effective record per student (id|name): @{ id; name; dir (in|out); kind; date }
function Enroll-Latest($vals) {
  $hr = -1; $ci = @{}
  for ($r = 0; $r -lt [Math]::Min($vals.Count, 15) -and $hr -lt 0; $r++) {
    $row = @($vals[$r])
    $c0 = -1
    for ($c = 0; $c -lt $row.Count; $c++) { if ((Sq $row[$c]) -eq $RW.kind) { $c0 = $c; break } }
    if ($c0 -lt 0) { continue }
    $found = @{ kind = $c0 }
    for ($c = $c0; $c -lt [Math]::Min($row.Count, $c0 + 14); $c++) {
      $t = Sq $row[$c]
      if ($t -eq $RW.id -and -not $found.ContainsKey('id')) { $found.id = $c }
      elseif (($t -eq $RW.name -or $t -eq $RW.name2) -and -not $found.ContainsKey('name')) { $found.name = $c }
      elseif (($t.IndexOf($RW.outDate) -ge 0 -or $t.IndexOf($RW.outDate2) -ge 0) -and -not $found.ContainsKey('od')) { $found.od = $c }
      elseif ($t.IndexOf($RW.inDate) -ge 0 -and -not $found.ContainsKey('dt')) { $found.dt = $c }
    }
    if ($found.ContainsKey('id') -and $found.ContainsKey('name')) { $hr = $r; $ci = $found }
  }
  if ($hr -lt 0) { throw 'no enroll header' }
  $latest = @{}
  for ($r = $hr + 1; $r -lt $vals.Count; $r++) {
    $row = @($vals[$r])
    $kind = Sq $row[$ci.kind]
    $dir = ''
    if (@($RW.inKinds) -contains $kind) { $dir = 'in' } elseif (@($RW.outKinds) -contains $kind) { $dir = 'out' } else { continue }
    $id = ((Cell-Text $row[$ci.id]) -replace '\D', '')
    if ($id.Length -gt 5) { $id = $id.Substring($id.Length - 5) }
    if ($id -notmatch '^[1-3]\d{4}$') { continue }
    $name = Cell-Text $row[$ci.name]
    if (-not $name) { continue }
    $od = ''; $id2 = ''
    if ($ci.ContainsKey('od')) { $od = Cell-Date $row[$ci.od] }
    if ($ci.ContainsKey('dt')) { $id2 = Cell-Date $row[$ci.dt] }
    $date = $od; if ($dir -eq 'in') { $date = $id2; if (-not $date) { $date = $od } } elseif (-not $date) { $date = $id2 }
    $key = $id + '|' + (Sq $name)
    $p = $latest[$key]
    $dk = $date; if (-not $dk) { $dk = '0000' }
    if ($p) { $pk = $p.date; if (-not $pk) { $pk = '0000' }; if ($dk -lt $pk) { continue } }
    $latest[$key] = @{ id = $id; name = $name; dir = $dir; kind = $kind; date = $date; i = $r }
  }
  return $latest
}

# student rows of the roster sheet: @{ start; cols; rows = @(@{ r (sheet row); g; c; n; name; email; formal (note's formal name, v24) }) }
# an id column (5 digits) fills grade/class/number when those cells are blank
function Roster-Rows($used) {
  $vals = @($used.values)
  $st = Addr-Start ([string]$used.address)
  $hr = -1; $ci = @{}
  for ($r = 0; $r -lt [Math]::Min($vals.Count, 30) -and $hr -lt 0; $r++) {
    $row = @($vals[$r]); $f = @{}
    for ($c = 0; $c -lt $row.Count; $c++) {
      $t = Sq $row[$c]
      if ($t -eq $RW.id -and -not $f.ContainsKey('i')) { $f.i = $c }
      elseif ($t -eq $RW.grade -and -not $f.ContainsKey('g')) { $f.g = $c }
      elseif ($t -eq $RW.cls -and -not $f.ContainsKey('c')) { $f.c = $c }
      elseif ($t -eq $RW.num -and -not $f.ContainsKey('n')) { $f.n = $c }
      elseif (($t -eq $RW.name2 -or $t -eq $RW.name) -and -not $f.ContainsKey('nm')) { $f.nm = $c }
      elseif (($t -eq $RW.acctMs -or $t -eq $RW.acct -or $t -eq $RW.mail) -and -not $f.ContainsKey('e')) { $f.e = $c }
      elseif ($t -eq $RW.note -and -not $f.ContainsKey('b')) { $f.b = $c }
    }
    if ($f.ContainsKey('g') -and $f.ContainsKey('c') -and $f.ContainsKey('n') -and $f.ContainsKey('nm')) { $hr = $r; $ci = $f }
  }
  if ($hr -lt 0) { throw 'no roster header' }
  $rows = New-Object System.Collections.ArrayList
  for ($r = $hr + 1; $r -lt $vals.Count; $r++) {
    $row = @($vals[$r])
    $g = Cell-Num $row[$ci.g]; $c = Cell-Num $row[$ci.c]; $n = Cell-Num $row[$ci.n]; $nm = Cell-Text $row[$ci.nm]
    if ($ci.ContainsKey('i') -and ($g -lt 1 -or $c -lt 1 -or $n -lt 1)) {
      $sid = ((Cell-Text $row[$ci.i]) -replace '\D', '')
      if ($sid -match '^[1-3]\d{4}$') { $g = [int]$sid.Substring(0, 1); $c = [int]$sid.Substring(1, 2); $n = [int]$sid.Substring(3, 2) }
    }
    if ($g -lt 1 -or $g -gt 3 -or $c -lt 1 -or $n -lt 1 -or -not $nm) { continue }
    $em = ''; if ($ci.ContainsKey('e')) { $em = Cell-Text $row[$ci.e] }
    $fn = ''; if ($ci.ContainsKey('b')) { $fn = Formal-Of $row[$ci.b] }
    [void]$rows.Add(@{ r = $st.row + $r; g = $g; c = $c; n = $n; name = $nm; email = $em; formal = $fn })
  }
  return @{ start = $st; cols = $ci; head = $st.row + $hr; rows = $rows }
}

# the student's school account: the usual address first, then a name search (one clear match only)
function Find-StudentAcct([string]$id, [string]$name, $rows) {
  $fits = { param($u) $d = NKey $u.displayName; $n = NKey $name; return ($d -and $n -and $d.IndexOf($n) -ge 0 -and (Is-Student-Upn ([string]$u.userPrincipalName))) }
  $count = @{}
  foreach ($x in $rows) {
    $m = [regex]::Match((Low $x.email), '^([^@\s]*?)(\d{5})@([^@\s]+)$')
    if (-not $m.Success -or $m.Groups[2].Value -ne (Five $x.g $x.c $x.n)) { continue }
    $k = $m.Groups[1].Value + '|' + $m.Groups[3].Value
    if ($count.ContainsKey($k)) { $count[$k]++ } else { $count[$k] = 1 }
  }
  $best = @($count.Keys | Sort-Object -Property @{ Expression = { $count[$_] }; Descending = $true }, @{ Expression = { $_ } }) | Select-Object -First 1
  if ($best) {
    $p = $best.Split('|')
    $q = G 'GET' ('/users/' + [uri]::EscapeDataString($p[0] + $id + '@' + $p[1]) + '?$select=displayName,mail,userPrincipalName') $null
    if ($q.s -eq 200 -and (& $fits $q.b)) { if ($q.b.mail) { return [string]$q.b.mail }; return [string]$q.b.userPrincipalName }
  }
  $flt = "startswith(displayName,'" + $name.Trim().Replace("'", "''") + "') or startswith(displayName,'" + $id + "')"
  $s = G 'GET' ('/users?$select=displayName,mail,userPrincipalName&$top=50&$filter=' + [uri]::EscapeDataString($flt)) $null
  if ($s.s -ge 400 -or $s.s -eq 0) { return '' }
  $hit = @(@($s.b.value) | Where-Object { $_ -and ((Low ([string]$_.userPrincipalName)).Split('@')[0].IndexOf($id) -ge 0) -and (& $fits $_) })
  if ($hit.Count -ne 1) { return '' }
  if ($hit[0].mail) { return [string]$hit[0].mail }
  return [string]$hit[0].userPrincipalName
}

# a roster file saved before the switch to the integrated file: never read or write it (only its name is looked at)
$LG = (ConvertFrom-Json -InputObject (K '__K_LEGACY__'))
function Is-LegacyRoster($rf) {
  if (@($LG.sheets) -contains ([string]$rf.sheet).Trim()) { return $true }
  $m = G 'GET' ('/drives/' + $rf.driveId + '/items/' + $rf.itemId + '?$select=name') $null
  if ($m.s -eq 200 -and $m.b -and (@($LG.files) -contains ([string]$m.b.name).Trim())) { return $true }
  return $false
}

# roster year marker the app writes on a new year apply (settings newYear.rosterYear).
# 0 when the settings file is missing (404) or holds no marker; -1 when it could not be read (any other error or unreadable content);
# -2 when the runner holds no settings folder id (set up again from the app)
function Roster-Year() {
  if (-not $script:cfg.settingsFolderId) { return -2 }
  try {
    $st = Read-JsonFile $script:cfg.settingsFolderId $FILE_SETTINGS
    if ($st.missing) { return 0 }
    if ($null -eq $st.body -or $st.body -is [string]) { return -1 }
    if ($null -eq $st.body.newYear) { return 0 }
    $v = $st.body.newYear.rosterYear
    if ($null -eq $v) { return 0 }
    $n = 0
    if (-not [int]::TryParse([string]$v, [ref]$n) -or $n -lt 0) { return -1 }
    return $n
  } catch { return -1 }
}

# roster year read from the files when the settings hold no marker (no new year apply in the app yet, as before the first switch).
# Same rule as the app (midYear.msAccountYear, then timetable.enrollSheetYear, review 10 K1):
# the 'YY_' prefix of more than half of the filled account cells of the student sheet (2000+YY),
# else the most written year in the enroll sheet's year column (a tie takes the earlier year). 0 when neither tells.
function Acct-Year($ro) {
  if (-not $ro -or -not $ro.cols.ContainsKey('e')) { return 0 }
  $cnt = @{}; $total = 0
  foreach ($x in $ro.rows) {
    $t = Cell-Text $x.email
    if (-not $t) { continue }
    $total++
    $m = [regex]::Match($t, '^(\d{2})_\d{4,6}@')
    if ($m.Success) { $k = $m.Groups[1].Value; if ($cnt.ContainsKey($k)) { $cnt[$k]++ } else { $cnt[$k] = 1 } }
  }
  foreach ($k in @($cnt.Keys)) { if ($cnt[$k] * 2 -gt $total) { return (2000 + [int]$k) } }
  return 0
}
function Course-Year($rf) {
  try {
    $r = G 'GET' ('/drives/' + $rf.driveId + '/items/' + $rf.itemId + '/workbook/worksheets?$select=name') $null
    if ($r.s -ge 400 -or $r.s -eq 0) { return 0 }
    $names = @(@($r.b.value) | ForEach-Object { [string]$_.name })
    $want = Sq $RW.courseSheet
    $sh = @($names | Where-Object { (Sq $_) -eq $want }) | Select-Object -First 1
    if (-not $sh) { $sh = @($names | Where-Object { $q = Sq $_; $q.StartsWith($want) -and @($RW.courseSkip | Where-Object { $q.IndexOf($_) -ge 0 }).Count -eq 0 }) | Select-Object -First 1 }
    if (-not $sh) { return 0 }
    $vals = @((Wb-Used $rf ([string]$sh) 'course').values)
    $yc = -1
    for ($i = 0; $i -lt [Math]::Min($vals.Count, 30) -and $yc -lt 0; $i++) {
      $t = @(@($vals[$i]) | ForEach-Object { Sq $_ })
      if (($t -contains $RW.cls) -and ($t -contains $RW.num) -and (($t -contains $RW.name) -or ($t -contains $RW.name2)) -and ($t -contains $RW.yearWord)) {
        $yc = [array]::IndexOf($t, [string]$RW.yearWord); $hr = $i
      }
    }
    if ($yc -lt 0) { return 0 }
    $cnt = @{}
    for ($i = $hr + 1; $i -lt $vals.Count; $i++) {
      $m = [regex]::Match((Cell-Text (@($vals[$i])[$yc])), '\d+')
      if (-not $m.Success) { continue }
      $y = 0
      if (-not [int]::TryParse($m.Value, [ref]$y) -or $y -lt 2000 -or $y -gt 2999) { continue }
      if ($cnt.ContainsKey($y)) { $cnt[$y]++ } else { $cnt[$y] = 1 }
    }
    $best = 0
    foreach ($y in @($cnt.Keys)) { if ($best -eq 0 -or $cnt[$y] -gt $cnt[$best] -or ($cnt[$y] -eq $cnt[$best] -and $y -lt $best)) { $best = $y } }
    return $best
  } catch { return 0 }
}

function Task-Roster($inp) {
  $rf = $script:cfg.rosterFile
  $ef = $script:cfg.enrollFile
  if (-not $rf -or -not $rf.driveId -or -not $rf.itemId -or -not $rf.sheet) { return @{ ok = $false; error = 'no roster file' } }
  if (-not $ef -or -not $ef.driveId -or -not $ef.itemId) { return @{ ok = $false; error = 'no enroll file' } }
  if (Is-LegacyRoster $rf) { return @{ ok = $false; error = 'legacy roster file' } }
  $force = $false
  try { if ($inp -and $inp.force -eq $true) { $force = $true } } catch { $force = $false }
  $year = School-Year
  # the student sheet already holds next year's roster (February): last year's moves must not touch it before March 1
  $ry = Roster-Year
  # no marker yet (the app has not switched a roster since the marker came, as before the first switch in March):
  # read the year from the student sheet's accounts, else the enroll sheet, before any move is applied (review 10 K1).
  # The student sheet read here is kept for the moves below (read once).
  $roUsed = $null; $ryFrom = ''
  if ($ry -eq 0) {
    try { $roUsed = Wb-Used $rf ([string]$rf.sheet) 'roster' } catch { $roUsed = $null }
    $fy = 0
    if ($roUsed) { try { $fy = Acct-Year (Roster-Rows $roUsed) } catch { $fy = 0 } }
    if ($fy -gt 0) { $ryFrom = 'msAccount' } else { $fy = Course-Year $rf; if ($fy -gt 0) { $ryFrom = 'enrollSheet' } }
    if ($fy -gt 0) { $ry = $fy }
  }
  # settings could not be read: the roster year is unknown, so do not touch the sheet (like Task-Duty)
  if ($ry -lt 0) {
    $note = 'settingsUnreadable'; $why = 'settings unreadable'
    if ($ry -eq -2) { $note = 'noSettingsFolder'; $why = 'no settings folder' }
    $hist = New-Object System.Collections.ArrayList
    $prevH = @()
    try {
      $prev = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'roster.json')
      if (-not $prev.missing -and $prev.appOnly -and $prev.body.history) { $prevH = @((Prev-History $prev.body)) }
    } catch { $prevH = @() }
    # one line per streak, not one per run
    if ($prevH.Count -eq 0 -or [string]$prevH[0].note -ne $note) { [void]$hist.Add(@{ at = (IsoNow); note = $note; added = @(); removed = @() }) }
    foreach ($h in $prevH) { if ($h -and $hist.Count -lt 30) { [void]$hist.Add($h) } }
    return @{ ok = $false; error = $why; year = $year; added = @(); removed = @(); history = $hist.ToArray() }
  }
  if ($ry -gt $year) {
    $hist = New-Object System.Collections.ArrayList
    $prevH = @()
    try {
      $prev = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'roster.json')
      if (-not $prev.missing -and $prev.appOnly -and $prev.body.history) { $prevH = @((Prev-History $prev.body)) }
    } catch { $prevH = @() }
    # one line per wait, not one per day
    if ($prevH.Count -eq 0 -or [string]$prevH[0].note -ne 'newYearRoster' -or [int]$prevH[0].rosterYear -ne $ry) { [void]$hist.Add(@{ at = (IsoNow); note = 'newYearRoster'; rosterYear = $ry; added = @(); removed = @() }) }
    foreach ($h in $prevH) { if ($h -and $hist.Count -lt 30) { [void]$hist.Add($h) } }
    return @{ ok = $true; year = $year; rosterYear = $ry; rosterYearFrom = $ryFrom; waitNewYear = $true; added = @(); removed = @(); history = $hist.ToArray() }
  }
  # the student sheet still holds last year's roster (the app has not switched to the new year's roster yet):
  # this year's moves belong to the new roster, so do not add new-year students to last year's list
  if ($ry -gt 0 -and $ry -lt $year) {
    $hist = New-Object System.Collections.ArrayList
    $prevH = @()
    try {
      $prev = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'roster.json')
      if (-not $prev.missing -and $prev.appOnly -and $prev.body.history) { $prevH = @((Prev-History $prev.body)) }
    } catch { $prevH = @() }
    # one line per wait, not one per day
    if ($prevH.Count -eq 0 -or [string]$prevH[0].note -ne 'oldYearRoster' -or [int]$prevH[0].rosterYear -ne $ry) { [void]$hist.Add(@{ at = (IsoNow); note = 'oldYearRoster'; rosterYear = $ry; added = @(); removed = @() }) }
    foreach ($h in $prevH) { if ($h -and $hist.Count -lt 30) { [void]$hist.Add($h) } }
    return @{ ok = $true; year = $year; rosterYear = $ry; rosterYearFrom = $ryFrom; waitOldRoster = $true; added = @(); removed = @(); history = $hist.ToArray() }
  }
  $today = (Kst).ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
  $sheet = Enroll-Sheet $ef $year
  if (-not $sheet) { return @{ ok = $true; year = $year; noSheet = $true; added = @(); removed = @() } }
  $latest = Enroll-Latest @((Wb-Used $ef $sheet 'enroll').values)
  if (-not $roUsed) { $roUsed = Wb-Used $rf ([string]$rf.sheet) 'roster' }
  $ro = Roster-Rows $roUsed
  $rows = $ro.rows
  # v24: one roster student written with the sheet name and the formal name -> only the later record (date, then sheet order), like the app
  $win = @{}; foreach ($key in @($latest.Keys)) { $m = $latest[$key]; $s1 = @($rows | Where-Object { (Five $_.g $_.c $_.n) -eq $m.id -and (Same-Student $_ $m.name) }); if ($s1.Count -ne 1) { continue }; $w = [string]$s1[0].r; $o = $win[$w]; if ($o) { $p0 = $latest[$o]; $d1 = [string]$p0.date; if (-not $d1) { $d1 = '0000' }; $d2 = [string]$m.date; if (-not $d2) { $d2 = '0000' }; if ($d2 -lt $d1 -or ($d2 -eq $d1 -and $m.i -lt $p0.i)) { [void]$latest.Remove($key); continue }; [void]$latest.Remove($o) }; $win[$w] = $key }
  $adds = New-Object System.Collections.ArrayList
  $dels = New-Object System.Collections.ArrayList
  $kept = 0; $future = 0
  foreach ($key in @($latest.Keys | Sort-Object)) {
    $m = $latest[$key]
    if ($m.date -and $m.date -gt $today) { $future++; continue }
    # same student: same id and the sheet name or the note's formal name (v24, like the app); a row is deleted once
    $same = @($rows | Where-Object { (Five $_.g $_.c $_.n) -eq $m.id -and (Same-Student $_ $m.name) })
    if ($m.dir -eq 'out') {
      # leave of absence keeps the row (the student comes back and keeps the account)
      if (@($RW.keepKinds) -contains $m.kind) { if ($same.Count -gt 0) { $kept++ }; continue }
      foreach ($x in $same) { if (@($dels | Where-Object { $_.r -eq $x.r }).Count -eq 0) { [void]$dels.Add(@{ r = $x.r; id = $m.id; name = $x.name; kind = $m.kind; date = $m.date }) } }
    } elseif ($same.Count -eq 0) {
      [void]$adds.Add(@{ id = $m.id; name = $m.name; kind = $m.kind; date = $m.date; g = [int]$m.id.Substring(0, 1); c = [int]$m.id.Substring(1, 2); n = [int]$m.id.Substring(3, 2) })
    }
  }
  $label = { param($x) ($x.id + ' ' + $x.name) }
  if ($adds.Count -eq 0 -and $dels.Count -eq 0) { return @{ ok = $true; year = $year; added = @(); removed = @(); kept = $kept; future = $future } }
  # a wrong file or sheet can look like many changes at once: stop unless confirmed ('force')
  if (-not $force -and ($dels.Count -gt 10 -or $adds.Count -gt 20 -or ($rows.Count -gt 0 -and $dels.Count -gt [Math]::Floor($rows.Count * 0.1)))) {
    return @{ ok = $true; year = $year; added = @(); removed = @(); kept = $kept; future = $future; held = @{ adds = $adds.Count; removes = $dels.Count; rows = $rows.Count } }
  }
  $sh = [string]$rf.sheet
  $done = New-Object System.Collections.ArrayList
  $gone = New-Object System.Collections.ArrayList
  $noAcct = New-Object System.Collections.ArrayList
  $failed = New-Object System.Collections.ArrayList
  $relocked = $true
  $lock = Wb-Unlock $rf $sh
  try {
  # deletes from the bottom so the row numbers above stay right
  foreach ($d in @($dels | Sort-Object -Property @{ Expression = { [int]$_.r }; Descending = $true })) {
    try {
      Wb-Do $rf $sh 'POST' ('/range(address=''' + [string]$d.r + ':' + [string]$d.r + ''')/delete') @{ shift = 'Up' } 'delete row'
      [void]$gone.Add((& $label $d))
      $keep = New-Object System.Collections.ArrayList
      $dropped = $false
      foreach ($x in $rows) {
        if (-not $dropped -and $x.r -eq $d.r) { $dropped = $true; continue }
        if ($x.r -gt $d.r) { $x.r = $x.r - 1 }
        [void]$keep.Add($x)
      }
      $rows = $keep
    } catch { [void]$failed.Add((& $label $d) + ': ' + [string]$_.Exception.Message) }
  }
  $cols = $ro.cols
  $c0 = $ro.start.col
  $idx = @($cols.g, $cols.c, $cols.n, $cols.nm)
  if ($cols.ContainsKey('e')) { $idx += $cols.e }
  # id column: written as text (a leading apostrophe) so 01-style ids and the app's text match stay the same
  if ($cols.ContainsKey('i')) { $idx += $cols.i }
  $lo = ($idx | Measure-Object -Minimum).Minimum
  $hi = ($idx | Measure-Object -Maximum).Maximum
  foreach ($a in @($adds | Sort-Object -Property @{ Expression = { [string]$_.id } })) {
    try {
      # under the class's last smaller number (or the end of the class, or the end of the sheet)
      $cls = @($rows | Where-Object { $_.g -eq $a.g -and $_.c -eq $a.c })
      $after = @($cls | Where-Object { $_.n -lt $a.n } | Sort-Object -Property @{ Expression = { [int]$_.r } })
      $at = 0
      if ($after.Count -gt 0) { $at = [int]$after[$after.Count - 1].r + 1 }
      elseif ($cls.Count -gt 0) { $at = [int](@($cls | Sort-Object -Property @{ Expression = { [int]$_.r } })[0].r) }
      elseif ($rows.Count -gt 0) { $at = [int](($rows | ForEach-Object { [int]$_.r } | Measure-Object -Maximum).Maximum) + 1 }
      else { $at = [int]$ro.head + 1 }
      $mail = ''
      try { $mail = Find-StudentAcct $a.id $a.name $rows } catch { $mail = '' }
      if (-not $mail) { [void]$noAcct.Add((& $label $a)) }
      Wb-Do $rf $sh 'POST' ('/range(address=''' + [string]$at + ':' + [string]$at + ''')/insert') @{ shift = 'Down' } 'insert row'
      foreach ($x in $rows) { if ($x.r -ge $at) { $x.r = $x.r + 1 } }
      # id column: a text-format (@) cell keeps the apostrophe as a character, so write the bare id there (same as the app's new year apply)
      $idText = $false
      if ($cols.ContainsKey('i')) {
        $fa = (Col-Name ($c0 + $cols.i)) + [string]$at
        $fr = G 'GET' ((Wb-Sheet $rf $sh) + '/range(address=''' + $fa + ''')?$select=numberFormat') $null
        if ($fr.s -lt 400 -and $fr.s -ne 0 -and $fr.b -and $null -ne $fr.b.numberFormat) { $idText = ([string](@(@($fr.b.numberFormat)[0])[0]) -eq '@') }
      }
      $vals = @()
      for ($c = $lo; $c -le $hi; $c++) {
        if ($c -eq $cols.g) { $vals += $a.g } elseif ($c -eq $cols.c) { $vals += $a.c } elseif ($c -eq $cols.n) { $vals += $a.n }
        elseif ($c -eq $cols.nm) { $vals += $a.name } elseif ($cols.ContainsKey('e') -and $c -eq $cols.e) { if ($mail) { $vals += $mail } else { $vals += $null } }
        elseif ($cols.ContainsKey('i') -and $c -eq $cols.i) { if ($idText) { $vals += [string]$a.id } else { $vals += ("'" + [string]$a.id) } }
        else { $vals += $null }
      }
      $addr = (Col-Name ($c0 + $lo)) + [string]$at + ':' + (Col-Name ($c0 + $hi)) + [string]$at
      Wb-Do $rf $sh 'PATCH' ('/range(address=''' + $addr + ''')') @{ values = @(,$vals) } 'write row'
      [void]$rows.Add(@{ r = $at; g = $a.g; c = $a.c; n = $a.n; name = $a.name; email = $mail })
      [void]$done.Add((& $label $a))
    } catch { [void]$failed.Add((& $label $a) + ': ' + [string]$_.Exception.Message) }
  }
  } finally {
    # always put the protection back, even when a write failed midway
    $relocked = Wb-Relock $rf $sh $lock
  }
  $hist = New-Object System.Collections.ArrayList
  if ($done.Count -gt 0 -or $gone.Count -gt 0) { [void]$hist.Add(@{ at = (IsoNow); added = $done.ToArray(); removed = $gone.ToArray() }) }
  try {
    $prev = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'roster.json')
    if (-not $prev.missing -and $prev.appOnly -and $prev.body.history) { foreach ($h in (Prev-History $prev.body)) { if ($h -and $hist.Count -lt 30) { [void]$hist.Add($h) } } }
  } catch { }
  return @{ ok = ($failed.Count -eq 0); year = $year; added = $done.ToArray(); removed = $gone.ToArray(); noAccount = $noAcct.ToArray(); failed = $failed.ToArray(); kept = $kept; future = $future; unlocked = ($null -ne $lock); relockFailed = (-not $relocked); history = $hist.ToArray() }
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
  if ($u.s -lt 300 -and $u.s -gt 0 -and (Is-Student-Upn ([string]$u.b.userPrincipalName))) { return '' }
  return 'security group member must be a student'
}

# Students never join the school-wide team, a team on the trusted no-student list (the role list's protected copy)
# or a team on the settings file's no-student list (admin > files). Adding only; removing stays allowed.
$NO_STUDENT_TEAMS = @(__NO_STUDENT_TEAMS__)
# The settings file's list only adds blocking, so it needs no trusted check. Entries are ids or {id, name}.
# Remembered once read (a missing file or list is an empty list). A failed read throws and is not remembered: the next call reads again (R14C-5).
$script:settingsNoStudentRead = $false
$script:settingsNoStudent = @()
function Settings-NoStudent() {
  if ($script:settingsNoStudentRead) { return @($script:settingsNoStudent) }
  $out = @()
  if ($script:cfg.settingsFolderId) {
    $st = Read-JsonFile $script:cfg.settingsFolderId $FILE_SETTINGS
    if (-not $st.missing -and $null -ne $st.body -and -not ($st.body -is [string]) -and (Has-Key $st.body 'noStudentTeams')) {
      foreach ($x in @($st.body.noStudentTeams)) {
        $v = ''
        if ($x -is [string]) { $v = $x } elseif ($null -ne $x -and (Has-Key $x 'id')) { $v = [string]$x.id }
        $v = Low $v
        if ($v -match '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$') { $out += $v }
      }
    }
  }
  $script:settingsNoStudent = $out
  $script:settingsNoStudentRead = $true
  return @($out)
}
# Student accounts: the app's shape (isStudentUpn) always; the runner setting studentPattern only adds to it (R14C-6).
# Every task uses this one rule: no-student teams, security group members, homeroom rights, graduates, roster account lookup (R15C-7)
$NO_STUDENT_RE = '__NO_STUDENT_RE__'
function Is-Student-Upn([string]$upn) {
  $u = Low $upn
  if ($u -match $NO_STUDENT_RE) { return $true }
  $re = [string]$script:cfg.studentPattern
  if ($re) { try { if ($u -match $re) { return $true } } catch { } }
  return $false
}
function No-Student-Rule([string]$gid, [string]$uid) {
  $ids = @($NO_STUDENT_TEAMS)
  $unread = ''
  $gd = $null
  # the role list's protected list could not be read: like an unread settings file list (R15C-6, R15F-8)
  try { $gd = Trusted-Guard } catch { $unread = 'protected no-student list unreadable' }
  if ($gd -and (Has-Key $gd 'noStudentTeams')) { foreach ($x in @($gd.noStudentTeams)) { $ids += (Low ([string]$x)) } }
  try { $ids += @(Settings-NoStudent) } catch { $unread = 'no-student team list unreadable' }
  $listed = ($ids -contains (Low $gid))
  if (-not $listed) {
    if (-not $unread) { return '' }
    # a list could not be read: keep students out of every team and every group not known to be a non-team
    # (mail and other groups that are not teams stay open) until it reads again
    $g = $script:groupInfo[$gid]
    if ($g -and -not (@($g.resourceProvisioningOptions) -contains 'Team')) { return '' }
  }
  $u = G 'GET' ('/users/' + $uid + '?$select=userPrincipalName') $null
  if ($u.s -ge 300 -or $u.s -eq 0) { return 'member unreadable' }
  if (-not (Is-Student-Upn ([string]$u.b.userPrincipalName))) { return '' }
  if ($listed) { return 'students may not join this team' }
  return $unread
}

# A new account's address must use a verified domain that the school already uses for accounts (not some other or unverified domain).
# A verified domain that no account uses yet is allowed only when the admin confirmed that domain in the app (op field nd).
$NEW_DOMAIN_WHY = 'no account uses this domain yet'
$script:upnDomain = @{}
function Upn-Guard([string]$upn, [string]$newOk) {
  $u = Low $upn
  $x = [regex]::Match($u, '^[a-z0-9._''-]+@([a-z0-9-]+(?:\.[a-z0-9-]+)+)\z')
  if (-not $x.Success) { return 'bad userPrincipalName' }
  if (Is-Protected $u $u) { return 'app admin or manager' }
  $d = $x.Groups[1].Value
  if (-not $script:upnDomain.ContainsKey($d)) { $script:upnDomain[$d] = (Upn-Domain-Why $d) }
  $why = [string]$script:upnDomain[$d]
  if ($why -eq $NEW_DOMAIN_WHY -and $newOk -and (Low $newOk) -eq $d) { return '' }
  return $why
}

function Upn-Domain-Why([string]$d) {
  $why = ''
  $v = G 'GET' ('/domains/' + $d + '?$select=id,isVerified') $null
  if ($v.s -eq 404) { $why = 'domain not in this tenant' }
  elseif ($v.s -ge 400 -or $v.s -eq 0) { $why = 'domain unreadable: ' + $v.e }
  elseif ($v.b.isVerified -ne $true) { $why = 'domain not verified' }
  else {
    $q = Invoke-Api 'GET' ($GRAPH + '/v1.0/users?$filter=endswith(userPrincipalName,''@' + $d + ''')&$count=true&$top=1&$select=id') $null $GRAPH @{ 'ConsistencyLevel' = 'eventual' }
    if ($q.s -ge 400 -or $q.s -eq 0) { $why = 'domain use unreadable: ' + $q.e }
    elseif (@($q.b.value).Count -eq 0) { $why = $NEW_DOMAIN_WHY }
  }
  return $why
}

# Group create binds: members follow the member rule (User-Guard); an owner may also be an app admin or manager (the person creating it)
function Bind-Guard([string]$k, [string]$v) {
  $m = [regex]::Match($v, ('^https://graph\.microsoft\.com/v1\.0/(?:users|directoryObjects)/' + $GUID + '\z'))
  if (-not $m.Success) { return 'bad owner or member' }
  $id = $m.Groups[1].Value
  if ($k -eq 'owners@odata.bind') {
    $u = G 'GET' ('/users/' + $id + '?$select=userPrincipalName,mail') $null
    if ($u.s -lt 300 -and $u.s -gt 0) {
      $list = Allowed-Editors
      $a = Low ([string]$u.b.userPrincipalName); $b = Low ([string]$u.b.mail)
      if (($a -and $list -contains $a) -or ($b -and $list -contains $b)) { return '' }
    }
  }
  return (User-Guard $id)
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
    return (Upn-Guard ([string]$b.userPrincipalName) ([string]$o.nd))
  }
  if ($p -eq '/groups') {
    if ($m -ne 'POST') { return 'method not allowed' }
    foreach ($k in (Keys-Of $b)) { if ($CREATE_GROUP_KEYS -notcontains $k) { return ('field not allowed: ' + $k) } }
    if ($b.isAssignableToRole -eq $true) { return 'role-assignable group' }
    foreach ($k in @('owners@odata.bind', 'members@odata.bind')) {
      if (@($b.$k).Count -gt 20) { return 'too many owners or members' }
      foreach ($v in @($b.$k)) { if ($v) { $why = Bind-Guard $k ([string]$v); if ($why) { return $why } } }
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
    $why = No-Student-Rule $x.Groups[1].Value $mid; if ($why) { return $why }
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
  try { $res.people = [string](Trusted-People).source } catch { }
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
  $known = @('au', 'folder', 'graduates', 'calendar', 'duty', 'roster', 'center', 'check')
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
      'roster' { $res = Task-Roster $inp }
      'center' { $res = Task-Center $inp }
      'check' { $res = Task-Check }
    }
  } catch { $res = @{ ok = $false; stage = 'run'; error = [string]$_.Exception.Message } }
  if ($Task -eq 'graduates' -and $null -eq $res.items) {
    try { $old = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + 'graduates.json'); if (-not $old.missing -and $old.appOnly -and $old.body.items) { $res.items = $old.body.items } } catch { }
  }
  if (($Task -eq 'duty' -or $Task -eq 'roster') -and $null -eq $res.history) {
    try { $old = Read-JsonFile $script:cfg.adminFolderId ($RESULT_PREFIX + $Task + '.json'); if (-not $old.missing -and $old.appOnly -and $old.body.history) { $res.history = Prev-History $old.body } } catch { }
  }
  # the history saved with this result is proper UTF-8 now (Prev-History repaired it), so later runs skip the repair
  if ($Task -eq 'duty' -or $Task -eq 'roster') { $res.textFixed = $true }
  if ($Task -ne 'center' -and $Task -ne 'check') { $why = Save-Result $Task $res; if ($why) { $res.saveError = $why } }
  if ($Task -eq 'center' -and $null -ne $res) { $why = Save-CenterLog $inp $res; if ($why) { $res.saveError = $why } }
  # the log stays in the result file; the job output carries only this run
  if (($Task -eq 'duty' -or $Task -eq 'roster') -and $res.history) { $res.Remove('history') }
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
  // 권한 명단(2.4.x, v19~v22): 앱과 같은 판 사슬(기본 관리자 판에서 시작, 그 뒤 관리자 판)로 관리자·M365 담당자 명단을 정한다.
  // 기본 관리자는 실행기 설정의 defAdmin(앱이 배포된 구성에서 적음)을 먼저 쓰고, 없을 때만 이 값(R2C-12)
  FILEROLES: ROLE_RECORD_FILE,
  DEFADMIN: DEFAULT_CONFIG.feedbackEmail || '',
  TEACHER: TEACHER_SHEET,
  NAMEHEAD: '이름',
  DUTYKINDS: JSON.stringify(DUTY_KINDS.map((k) => ({ key: k.key, file: dutyFileOf(k) }))),
  // ⑦ 학생 명단 맞추기(2.3.2): 학적변동 시트·명단 시트 머리글과 구분 낱말
  ROSTERWORDS: JSON.stringify({
    yearWord: '학년도',
    enrollWord: '학적변동',
    kind: '구분',
    id: '학번',
    name: '성명',
    name2: '이름',
    outDate: '전출일',
    outDate2: '자퇴일',
    inDate: '전입일',
    inKinds: IN_KINDS,
    outKinds: OUT_KINDS,
    keepKinds: ROSTER_KEEP_KINDS,
    grade: '학년',
    cls: '반',
    num: '번호',
    // 'MS 계정'(새 머리글, 공백 없이 비교)과 예전 머리글 '계정'을 모두 안다. '센스쿨 계정' 열은 읽지도 쓰지도 않는다(줄 넣기·빼기는 줄 단위라 그대로)
    acctMs: 'MS계정',
    acct: '계정',
    mail: '이메일',
    // 학생 시트 비고의 '정식 이름: …'(v24): 학적변동 성명이 정식 이름이어도 같은 학생으로 본다(앱 studentName.ts와 같은 규칙)
    note: '비고', formalRe: FORMAL_RULE.re, formalEnd: FORMAL_RULE.end, formalBlank: FORMAL_RULE.blank, formalLetter: FORMAL_RULE.letter,
    // 설정 표시가 없을 때 학년도를 읽는 수강 시트(앱 기본 이름, '보관'·'인원'이 든 시트는 빼고. config.isEnrollSheetName과 같게, 검토 10회차 K1)
    courseSheet: DEFAULT_CONFIG.enrollSheetPrefix,
    courseSkip: ['보관', '인원']
  }),
  // 옛 파일 알아보기 전용(config.LEGACY_CONFIG_VALUES에서 만듦): 실행기에 옛 파일이 저장되어 있으면 고치지 않는다
  LEGACY: JSON.stringify({
    files: LEGACY_CONFIG_VALUES.filter((v) => /\.xlsx$/i.test(v)).map((v) => v.slice(v.lastIndexOf('/') + 1)).filter((n, i, a) => a.indexOf(n) === i && !/통합 자료\.xlsx$/.test(n)),
    sheets: LEGACY_CONFIG_VALUES.filter((v) => !/\.xlsx$/i.test(v))
  })
};

function b64Utf8(s: string): string {
  const bytes = unescape(encodeURIComponent(s));
  return btoa(bytes);
}

/** runbook 내용(버전 표시 포함, ASCII만) */
export function graphRunbookScript(): string {
  let out = SCRIPT.replace('__NAME__', GRAPH_RUNBOOK_NAME).replace('__VERSION__', String(GRAPH_RUNBOOK_VERSION)).replace('__DUTY_ROWS__', String(KIND_SHEET_ROWS))
    // 학생을 넣을 수 없는 팀(늘 막는 팀): 앱과 같은 목록(12회차 g1)
    .replace('__NO_STUDENT_TEAMS__', ALWAYS_BLOCKED_TEAMS.map((id) => `'${id.replace(/[^0-9a-fA-F-]/g, '')}'`).join(', '))
    // 학생 계정 모양: 앱 isStudentUpn과 같은 정규식(14회차 R14C-6). 작은따옴표가 없어 PowerShell 글에 그대로 넣는다(시험으로 확인)
    .replace('__NO_STUDENT_RE__', STUDENT_UPN_RE.source);
  Object.keys(RUNBOOK_TEXT).forEach((k) => {
    out = out.split(`__K_${k}__`).join(b64Utf8(RUNBOOK_TEXT[k]));
  });
  return out.replace(/\r?\n/g, '\r\n');
}
