/**
 * 선생님 PC용 '학사력 추가' 실행 파일(1.96.0).
 * 두 번 누르면 예전(클래식) Outlook의 일정 › 공유 일정에 학사력 계정의 기본 일정이 추가된다.
 * 새 Outlook·웹·휴대폰은 다른 프로그램이 일정 목록을 바꿀 통로가 없어(Microsoft 문서: 공유 일정 추가는 Outlook 안에서만)
 * 이 파일로는 안 되고, 안내 창으로 직접 추가하는 방법을 알려 준다.
 *
 * 모양: .cmd 한 파일. 앞부분(ASCII만)은 cmd가 읽어 PowerShell을 부르고 바로 끝난다.
 * PowerShell은 파일 자신을 UTF-8로 읽어 표시 줄 뒤의 스크립트를 실행한다(한글 안내 문구가 깨지지 않게).
 */
import { looksLikeMail } from './academicSync';

export const ADD_FILE_NAME = '학사력 추가.cmd';
const MARK = '#__RS_PS__#';

/** PowerShell 작은따옴표 문자열 안에 넣을 수 있게 */
function psQuote(s: string): string {
  return "'" + s.replace(/'/g, "''") + "'";
}

/** 표시 이름에서 줄바꿈·제어 문자 빼기 */
function cleanLabel(s: string): string {
  // eslint-disable-next-line no-control-regex
  return s.replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 40);
}

/** 이 메일 주소로 파일을 만들어도 되는지(따옴표·공백·제어 문자 없는 보통 주소만) */
export function canMakeAddFile(mailbox: string | undefined): boolean {
  const m = (mailbox || '').trim();
  return !!m && looksLikeMail(m) && /^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$/.test(m);
}

const CMD_HEAD = [
  '@echo off',
  'rem Daejin HS - add school calendar to classic Outlook (report-sorter)',
  'set "RS_SELF=%~f0"',
  'powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command "$t=[IO.File]::ReadAllText($env:RS_SELF,[Text.Encoding]::UTF8); $i=$t.IndexOf(\'#__RS_\'+\'PS__#\'); if($i -lt 0){exit 9}; Invoke-Expression $t.Substring($i)"',
  'exit /b'
];

/** PowerShell 본문. {MAILBOX}·{LABEL}은 만들 때 채운다. */
const PS_BODY = String.raw`
$ErrorActionPreference = 'Stop'
$Mailbox = {MAILBOX}
$Label = {LABEL}
$Title = $Label + ' 추가'
Add-Type -AssemblyName System.Windows.Forms
$NL = [Environment]::NewLine

function Say([string]$text, [string]$kind) {
  $icon = [System.Windows.Forms.MessageBoxIcon]::Information
  if ($kind -eq 'bad') { $icon = [System.Windows.Forms.MessageBoxIcon]::Warning }
  # 창이 다른 창 뒤에 숨지 않게 맨 위 창을 주인으로
  $owner = New-Object System.Windows.Forms.Form
  $owner.TopMost = $true
  try { [void][System.Windows.Forms.MessageBox]::Show($owner, $text, $Title, [System.Windows.Forms.MessageBoxButtons]::OK, $icon) } finally { $owner.Dispose() }
}

$Steps = "일정 › 왼쪽 '일정 추가' › '디렉터리에서 추가' › " + $Mailbox + " 입력 › 추가"
$NewWay = "새 Outlook·웹(outlook.office.com)·휴대폰에서는 이렇게 직접 추가하세요:" + $NL + $Steps

# Outlook을 바쁘다고 거절하면 잠깐 쉬었다 다시
function Retry([scriptblock]$job) {
  for ($n = 1; $n -le 10; $n++) {
    try { return (& $job) } catch {
      if ($n -eq 10) { throw }
      Start-Sleep -Milliseconds 800
    }
  }
}

if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Outlook.Application')) {
  Say ("이 컴퓨터에는 예전(클래식) Outlook이 없어 자동으로 추가할 수 없습니다." + $NL + $NL + $NewWay) 'info'
  exit 0
}

try {
  $ol = Retry { New-Object -ComObject Outlook.Application }
  $ns = Retry { $ol.GetNamespace('MAPI') }
  Retry { $ns.Logon('', '', $true, $false) } | Out-Null
} catch {
  Say ("Outlook을 열지 못했습니다. Outlook을 한 번 직접 켜서 로그인한 뒤 이 파일을 다시 두 번 눌러 주세요." + $NL + $NL + "(" + $_.Exception.Message + ")") 'bad'
  exit 1
}

try {
  $rcp = $ns.CreateRecipient($Mailbox)
  $ok = Retry { $rcp.Resolve() }
} catch { $ok = $false }
if (-not $ok) {
  Say ("학교 주소록에서 " + $Mailbox + " 계정을 찾지 못했습니다. 인터넷 연결을 확인하고 다시 해 보세요." + $NL + "안 되면 학사력 담당 선생님께 알려 주세요.") 'bad'
  exit 1
}

try {
  $cal = Retry { $ns.GetSharedDefaultFolder($rcp, 9) }
} catch {
  Say ("'" + $Label + "' 일정을 볼 권한이 아직 없습니다. 학사력 담당 선생님께 공유를 부탁해 주세요." + $NL + $NL + "(" + $_.Exception.Message + ")") 'bad'
  exit 1
}

try {
  $exp = $ol.ActiveExplorer()
  if ($null -eq $exp) {
    $exp = Retry { $ns.GetDefaultFolder(9).GetExplorer() }
    Retry { $exp.Display() } | Out-Null
  }
  $mod = Retry { $exp.NavigationPane.Modules.GetNavigationModule(1) }

  # 이미 추가돼 있으면 그대로 둔다
  $found = $null
  $groups = $mod.NavigationGroups
  for ($g = 1; $g -le $groups.Count -and $null -eq $found; $g++) {
    $nfs = $groups.Item($g).NavigationFolders
    for ($k = 1; $k -le $nfs.Count; $k++) {
      try {
        $f = $nfs.Item($k).Folder
        if ($ns.CompareEntryIDs($f.EntryID, $cal.EntryID)) { $found = $nfs.Item($k); break }
      } catch { }
    }
  }

  if ($null -eq $found) {
    $grp = Retry { $mod.NavigationGroups.GetDefaultNavigationGroup(4) }
    $found = Retry { $grp.NavigationFolders.Add($cal) }
    $msg = "'" + $Label + "' 일정을 Outlook에 추가했습니다." + $NL + "일정 화면 왼쪽 '공유 일정'에서 켜고 끌 수 있습니다."
  } else {
    $msg = "'" + $Label + "' 일정은 이미 Outlook에 있습니다. 일정 화면 왼쪽 목록에서 켜 두었습니다."
  }
  try { $exp.CurrentFolder = $ns.GetDefaultFolder(9) } catch { }
  try { $found.IsSelected = $true } catch { }
  try { $exp.Activate() } catch { }
  Say ($msg + $NL + $NL + "새 Outlook·웹·휴대폰에서 보이지 않으면 이렇게 추가하세요:" + $NL + $Steps) 'info'
} catch {
  Say ("추가하는 중 문제가 생겼습니다. Outlook을 끄고 이 파일을 다시 두 번 눌러 주세요." + $NL + $NL + $NewWay + $NL + $NL + "(" + $_.Exception.Message + ")") 'bad'
  exit 1
}
`;

/** 파일 내용(줄 끝 CRLF). 주소가 이상하면 undefined */
export function buildAddFile(mailbox: string, label?: string): string | undefined {
  const m = (mailbox || '').trim();
  if (!canMakeAddFile(m)) return undefined;
  const name = cleanLabel(label || '') || '학사력';
  const body = PS_BODY.replace('{MAILBOX}', () => psQuote(m)).replace('{LABEL}', () => psQuote(name));
  const text = CMD_HEAD.join('\n') + '\n' + MARK + '\n' + body.replace(/^\n/, '');
  return text.replace(/\r?\n/g, '\r\n');
}

/** 내려받기용 Blob(UTF-8, BOM 없음: BOM이 있으면 cmd가 첫 줄을 못 읽음) */
export function addFileBlob(mailbox: string, label?: string): Blob | undefined {
  const t = buildAddFile(mailbox, label);
  return t === undefined ? undefined : new Blob([t], { type: 'application/octet-stream' });
}
