import { graphRunbookScript } from './graphRunbook';
import { MAX_DAYS, PW_AU_NAME, PW_GRANT_NAME, PW_MARK, PW_NOTICE_FILE } from './pwGrant';
import { ROLES } from './classPassword';

/**
 * 학생 비밀번호 임시 권한을 주고 거두는 실행 프로그램(rs-password-grants).
 * 실행기 자동 작업(rs-graph-tasks)의 공통 부분(토큰·Graph 부르기·권한 명단 믿기·학생 계정 판정)을 글자 그대로 쓰고 이 작업 하나만 더한 별도 runbook이다.
 * 따로 두는 까닭: 자동 작업 runbook의 버전·동작(담임 권한 맞추기 등)을 하나도 바꾸지 않기 위해서다.
 *
 * 지키는 것
 *  - 권한 파일을 마지막으로 고친 분이 관리자일 때만 새로 준다. 아니면 주지 않고, 끝난 것만 거둔다
 *  - 끝 시각을 관리 단위 설명에도 적어 두어, 권한 파일이 지워지거나 읽히지 않아도 시각이 지나면 거둔다
 *  - 학생 계정 모양이 아니거나 관리자 역할이 있는 계정은 관리 단위에 넣지 않는다(선생님·관리자 비밀번호를 바꾸지 못하게)
 *  - 학생 계정에는 권한을 주지 않는다
 *
 * 아래 PowerShell은 psMiniRun이 아는 문법만 쓴다(시험에서 그대로 돌려 봄). 역따옴표와 '$' 다음 '{'는 쓰지 않는다.
 */
export const PW_RUNBOOK_NAME = 'rs-password-grants';
/**
 * 1: 처음(2.4.19). 방금 만든 관리 단위의 구성원을 바로 읽다가 404로 멈춰, 빈 단위만 만들고 권한을 주지 못했다(2026-12-25 첫 시험).
 * 2(2.4.20): 새로 만든 단위는 M365에 퍼질 때까지 기다리고(MS 문서: 새 개체는 복제되는 데 몇 분 걸릴 수 있고 그동안 404), 멈춘 까닭을 결과에 남긴다.
 * 3(6회차 전체 점검 R6D-2): 함께 쓰는 권한 명단 읽기를 고쳐, 기본 관리자 말고 다른 관리자가 저장한 권한도 준다(graphRunbook 28과 같은 고침).
 */
export const PW_RUNBOOK_VERSION = 3;
export const PW_RUN_TASK = 'pwgrant';

const b64 = (s: string): string => btoa(unescape(encodeURIComponent(s)));

export const PW_TASK = String.raw`# ---------------------------------------------------------------- pwgrant: temporary student password rights
$PW_FILE = (K '__PW_FILE__')
$PW_NOTICE = (K '__PW_NOTICE__')
$PW_MARK = (K '__PW_MARK__')
$PW_AU_NAME = (K '__PW_AU_NAME__')
$PW_ROLE = '__PW_ROLE__'
$PW_MAX_SECONDS = __PW_MAX_SECONDS__
$PW_WAIT = 2
function Pw-Now() { return [long][DateTimeOffset]::UtcNow.ToUnixTimeSeconds() }
function Pw-Accounts() {
  $map = @{}
  $all = G-All '/users?$select=id,userPrincipalName,mail&$top=999'
  foreach ($u in $all) { $up = Low ([string]$u.userPrincipalName); if ($up -and -not $map.ContainsKey($up)) { $map[$up] = [string]$u.id } }
  foreach ($u in $all) { $ml = Low ([string]$u.mail); if ($ml -and -not $map.ContainsKey($ml)) { $map[$ml] = [string]$u.id } }
  return $map
}
# --- pwgrant core
function Pw-Ok($r) { return ($r.s -lt 300 -and $r.s -gt 0) }
function Pw-RolesPath([string]$au) {
  return ('/roleManagement/directory/roleAssignments?$filter=' + (Pw-Esc ('directoryScopeId eq ''/administrativeUnits/' + $au + '''')))
}
# take every right on this unit away, then the unit itself. '' = done
function Pw-Drop([string]$au) {
  $bad = ''
  foreach ($a in (G-All (Pw-RolesPath $au))) {
    $r = G 'DELETE' ('/roleManagement/directory/roleAssignments/' + $a.id) $null
    if (-not ((Pw-Ok $r) -or $r.s -eq 404)) { $bad = 'unrole: ' + [string]$r.e }
  }
  if ($bad) { return $bad }
  $r = G 'DELETE' ('/directory/administrativeUnits/' + $au) $null
  if (-not ((Pw-Ok $r) -or $r.s -eq 404)) { return ('delete unit: ' + [string]$r.e) }
  return ''
}
function Pw-Give($g, $students, $au, [hashtable]$ids, [hashtable]$admins, $now) {
  $out = @{ id = [string]$g.id; state = 'waiting'; students = 0; missing = 0; refused = 0; given = @(); failed = @() }
  $desc = $PW_MARK + ' ' + [string]$g.id + ' ' + [string]$g.until
  $auId = ''
  if ($au) {
    $auId = $au.id
    if ($au.desc -ne $desc) {
      $r = G 'PATCH' ('/directory/administrativeUnits/' + $auId) @{ description = $desc }
      if (-not (Pw-Ok $r)) { $out.failed += ('unit text: ' + [string]$r.e) }
    }
  } else {
    $r = G 'POST' '/directory/administrativeUnits' @{ displayName = ($PW_AU_NAME + [string]$g.id); description = $desc }
    if (-not (Pw-Ok $r)) { $out.state = 'failed'; $out.failed += ('unit: ' + [string]$r.e); return $out }
    $auId = [string]$r.b.id
    if (-not (Pw-Ready $auId)) { $out.state = 'failed'; $out.failed += 'unit not ready'; return $out }
  }
  # students of the chosen classes only: student-shaped accounts without a tenant admin role
  $want = @{}
  $wantList = @()
  foreach ($c in @($g.classes)) {
    foreach ($e in @($students.$c)) {
      $e = Low ([string]$e)
      if ($e) {
        if (-not (Is-Student-Upn $e)) { $out.refused += 1 }
        elseif (-not $ids.ContainsKey($e)) { $out.missing += 1 }
        elseif ($admins.ContainsKey($ids[$e])) { $out.refused += 1 }
        elseif (-not $want.ContainsKey($ids[$e])) { $want[$ids[$e]] = $e; $wantList += $ids[$e] }
      }
    }
  }
  $has = @{}
  foreach ($m in (Pw-List ('/directory/administrativeUnits/' + $auId + '/members?$select=id&$top=999'))) {
    $mid = [string]$m.id
    $has[$mid] = $true
    if (-not $want.ContainsKey($mid)) {
      $r = G 'DELETE' ('/directory/administrativeUnits/' + $auId + '/members/' + $mid + '/$ref') $null
      if (-not ((Pw-Ok $r) -or $r.s -eq 404)) { $out.failed += ('remove member: ' + [string]$r.e) }
    }
  }
  $lost = $false
  $badAdds = 0
  foreach ($id in $wantList) {
    if ($has.ContainsKey($id)) { $out.students += 1 }
    elseif (-not $lost) {
      $r = Pw-Post ('/directory/administrativeUnits/' + $auId + '/members/$ref') @{ '@odata.id' = ($GRAPH + '/v1.0/directoryObjects/' + $id) }
      if ((Pw-Ok $r) -or ([string]$r.e -match 'already exist')) { $out.students += 1 }
      elseif ($r.s -eq 404) { $lost = $true }
      else { $badAdds += 1; if ($badAdds -le 3) { $out.failed += ('add member: ' + [string]$r.e) } }
    }
  }
  # the unit is still unknown to some servers, or nobody could be put in: give no new right (it would help nobody)
  $can = $true
  if ($lost) { $can = $false; $out.failed += 'unit not ready' }
  elseif ($out.students -eq 0) { $can = $false; $out.failed += 'no students in unit' }
  # who should hold the right now (nobody before the start)
  $hold = @{}
  $holdList = @()
  if ($now -ge $g.from) {
    foreach ($t in @($g.teachers)) {
      $m = Low ([string]$t.email)
      if ($m) {
        if (Is-Student-Upn $m) { $out.failed += ('student account refused: ' + $m) }
        elseif (-not $ids.ContainsKey($m)) { $out.failed += ('teacher account not found: ' + $m) }
        elseif (-not $hold.ContainsKey($ids[$m])) { $hold[$ids[$m]] = $m; $holdList += $ids[$m] }
      }
    }
  }
  $held = @{}
  foreach ($a in (Pw-List (Pw-RolesPath $auId))) {
    $p = [string]$a.principalId
    if ($hold.ContainsKey($p) -and [string]$a.roleDefinitionId -eq $PW_ROLE) { $held[$p] = $true }
    else {
      $r = G 'DELETE' ('/roleManagement/directory/roleAssignments/' + $a.id) $null
      if (-not ((Pw-Ok $r) -or $r.s -eq 404)) { $out.failed += ('unrole: ' + [string]$r.e) }
    }
  }
  foreach ($p in $holdList) {
    $good = $held.ContainsKey($p)
    if ($can -and -not $good) {
      $r = Pw-Post '/roleManagement/directory/roleAssignments' @{ roleDefinitionId = $PW_ROLE; principalId = $p; directoryScopeId = ('/administrativeUnits/' + $auId) }
      if ((Pw-Ok $r) -or ([string]$r.e -match 'already exist|conflict')) { $good = $true } else { $out.failed += ('role: ' + [string]$r.e) }
    }
    if ($good) { $out.given += $hold[$p] }
  }
  if ($holdList.Count -gt 0) { if (@($out.given).Count -gt 0) { $out.state = 'given' } else { $out.state = 'failed' } }
  elseif ($now -ge $g.from -or -not $can) { $out.state = 'failed' }
  return $out
}
function Task-PwGrant() {
  $now = Pw-Now
  $res = @{ ok = $true; grants = @(); dropped = @(); failed = @(); trusted = $false; now = $now }
  $live = @()
  $readable = $false
  $students = @{}
  try {
    $f = Read-JsonFile $script:cfg.adminFolderId $PW_FILE
    $readable = $true
    if (-not $f.missing) {
      if (Who-Ok $f (Trusted-Admins)) {
        $students = $f.body.students
        foreach ($g in @($f.body.grants)) {
          if ($g -and -not $g.ended -and $now -lt $g.until) {
            if (-not [regex]::IsMatch([string]$g.id, '^[a-z0-9]{6,20}\z')) { $res.failed += 'bad grant id' }
            elseif (($g.until - $g.from) -gt $PW_MAX_SECONDS) { $res.failed += ('period too long: ' + [string]$g.id) }
            else { $live += $g }
          }
        }
        # only after the whole list was read: a half-read list must not take rights away
        $res.trusted = $true
      } else { $res.failed += 'grant file edited by someone who is not an admin' }
    }
  } catch { $live = @(); $res.failed += 'grant file unreadable' }
  # units made for this feature: id and end time are in the description
  $units = @{}
  $unitList = @()
  foreach ($a in (G-All '/directory/administrativeUnits?$select=id,displayName,description&$top=999')) {
    $d = [string]$a.description
    $m = [regex]::Match($d, '^(.*) ([a-z0-9]{6,20}) ([0-9]{9,11})\z')
    if ($m.Success -and $m.Groups[1].Value -eq $PW_MARK) {
      $u = @{ id = [string]$a.id; key = $m.Groups[2].Value; until = (Pw-Num $m.Groups[3].Value); desc = $d; keep = $false }
      $unitList += $u
      if (-not $units.ContainsKey($u.key)) { $units[$u.key] = $u; $u.keep = $true }
    }
  }
  $liveKeys = @{}
  foreach ($g in $live) { $liveKeys[[string]$g.id] = $true }
  # take away first: past the end time, ended by an admin, or a second unit of the same grant.
  # When the file cannot be trusted only the end time counts (nothing new is given either)
  foreach ($u in $unitList) {
    $over = ($now -ge $u.until) -and -not $liveKeys.ContainsKey($u.key)
    if ($over -or -not $u.keep -or ($res.trusted -and -not $liveKeys.ContainsKey($u.key))) {
      $why = ''
      try { $why = Pw-Drop $u.id } catch { $why = 'drop failed' }
      if ($why) { $res.failed += ('take away ' + $u.key + ': ' + $why) } else { $res.dropped += $u.key }
    }
  }
  $active = @()
  if ($live.Count -gt 0) {
    $ids = Pw-Accounts
    $admins = Tenant-Admins
    foreach ($g in $live) {
      $one = $null
      try { $one = Pw-Give $g $students $units[[string]$g.id] $ids $admins $now } catch { $one = @{ id = [string]$g.id; state = 'failed'; given = @(); failed = @('stopped: ' + [string]$_.Exception.Message) } }
      $res.grants += $one
      foreach ($x in @($one.failed)) { $res.failed += ([string]$g.id + ' ' + [string]$x) }
      if (@($one.given).Count -gt 0) { $active += @{ id = [string]$g.id; emails = @($one.given); classes = @($g.classes); from = $g.from; until = $g.until } }
    }
  }
  # tell the teachers' app who can use it now. Not trusted: leave the old notice (it carries the end times)
  if ($res.trusted -or ($readable -and $f.missing)) {
    try { Write-JsonFile $script:cfg.settingsFolderId $PW_NOTICE @{ v = 1; at = (IsoNow); grants = @($active) } } catch { $res.failed += 'notice not saved' }
  }
  if (@($res.failed).Count -gt 0) { $res.ok = $false }
  return $res
}
# --- pwgrant end
`;

const once = (s: string, a: string, b: string): string => {
  const at = s.indexOf(a);
  if (at < 0 || s.indexOf(a, at + 1) >= 0) throw new Error(`실행 프로그램을 만들지 못했습니다(${a.slice(0, 40)}).`);
  return s.slice(0, at) + b + s.slice(at + a.length);
};

const HELPERS = String.raw`function Pw-Esc([string]$s) { return [uri]::EscapeDataString($s) }
function Pw-Num([string]$s) { return [long]$s }
# a unit made a moment ago can be unknown (404) on some servers for a while (Microsoft: up to several minutes, wait and double)
function Pw-Post([string]$path, $body) {
  $r = $null
  for ($t = 0; $t -lt 5; $t++) {
    $r = G 'POST' $path $body
    # a role on a new unit can also be refused as 400 while the unit is not known everywhere
    if (-not ($r.s -eq 404 -or ($r.s -eq 400 -and [string]$r.e -match 'does not exist|not found|directoryScopeId|invalid scope'))) { return $r }
    if ($t -lt 4) { Start-Sleep -Seconds ($PW_WAIT * [Math]::Pow(2, $t)) }
  }
  return $r
}
# wait until a new unit can be read (its members too), about two and a half minutes at most
function Pw-Ready([string]$au) {
  $good = 0
  for ($t = 0; $t -lt 12; $t++) {
    $r = G 'GET' ('/directory/administrativeUnits/' + $au + '/members?$select=id&$top=1') $null
    if ($r.s -lt 300 -and $r.s -gt 0) { $good++; if ($good -ge 2) { return $true } } else { $good = 0 }
    Start-Sleep -Seconds ([Math]::Min(20, $PW_WAIT * ($t + 1)))
  }
  return $false
}
# G-All that waits out a 404
function Pw-List([string]$path) {
  for ($t = 0; $t -lt 5; $t++) {
    try { return ,(G-All $path) }
    catch { if ($t -ge 4 -or -not ([string]$_.Exception.Message -match ': 404( |\z)')) { throw } }
    Start-Sleep -Seconds ($PW_WAIT * [Math]::Pow(2, $t))
  }
}
`;

/** runbook 내용(ASCII만, 버전 표시 포함) */
export function pwGrantRunbookScript(): string {
  let s = graphRunbookScript().replace(/\r\n/g, '\n');
  s = s.replace(/rs-graph-tasks {2}RS_RUNBOOK_VERSION=\d+/, `${PW_RUNBOOK_NAME}  RS_RUNBOOK_VERSION=${PW_RUNBOOK_VERSION}`);
  let t = HELPERS + PW_TASK;
  t = once(t, '__PW_FILE__', b64(PW_GRANT_NAME));
  t = once(t, '__PW_NOTICE__', b64(PW_NOTICE_FILE));
  t = once(t, '__PW_MARK__', b64(PW_MARK));
  t = once(t, '__PW_AU_NAME__', b64(PW_AU_NAME));
  t = once(t, '__PW_ROLE__', ROLES.filter((r) => r.key === 'password')[0].id);
  // 시작하는 날의 남은 시간까지 넉넉히(앱은 날 수로, 실행기는 초로)
  t = once(t, '__PW_MAX_SECONDS__', String((MAX_DAYS + 1) * 86400));
  s = once(s, '# ---------------------------------------------------------------- main\n', `${t}\n# ---------------------------------------------------------------- main\n`);
  // 이 runbook은 이 작업 하나만 안다(다른 자동 작업은 여기서 돌릴 수 없음). 켜기/끄기 칸이 없으므로 그 확인도 뺀다
  s = once(s, "$known = @('au', 'folder', 'graduates', 'calendar', 'duty', 'roster', 'center', 'check')", `$known = @('${PW_RUN_TASK}')`);
  s = once(s, "if ($Task -ne 'check' -and -not (Feature-On $Task)) {", `if ($Task -ne '${PW_RUN_TASK}') {`);
  s = once(s, "      'au' { $res = Task-Au $inp }\n", `      '${PW_RUN_TASK}' { $res = Task-PwGrant }\n      'au' { $res = Task-Au $inp }\n`);
  return s.replace(/\r?\n/g, '\r\n');
}
