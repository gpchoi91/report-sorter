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

/** 표시 이름: 허용 글자만 */
function cleanLabel(s: string): string {
  // 한글·영문·숫자·공백·몇몇 기호만(PowerShell이 따옴표로 보는 ‘ ’ ‚ ‛ 등은 빠짐)
  return s.replace(/[^\uAC00-\uD7A3A-Za-z0-9 ()·_\-]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 40);
}

/** 이 메일 주소로 파일을 만들어도 되는지(cmd·PowerShell에 그대로 넣어도 안전한 보통 주소만: % ' " 공백 등 없음) */
export function canMakeAddFile(mailbox: string | undefined): boolean {
  const m = (mailbox || '').trim();
  return !!m && looksLikeMail(m) && /^[A-Za-z0-9._+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$/.test(m);
}

/** 처리한 실패(안내 창을 띄운 뒤)는 2로 끝낸다. 0·2가 아니면(PowerShell이 막힘·깨짐) cmd가 영어 ASCII로 직접 안내한다. */
function cmdHead(mailbox: string): string[] {
  return [
    '@echo off',
    'rem Daejin HS - add school calendar to classic Outlook (report-sorter)',
    'set "RS_SELF=%~f0"',
    'powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$t=[IO.File]::ReadAllText($env:RS_SELF,[Text.Encoding]::UTF8); $i=$t.IndexOf(\'#__RS_\'+\'PS__#\'); if($i -lt 0){exit 9}; Invoke-Expression $t.Substring($i)"',
    `if not "%errorlevel%"=="0" if not "%errorlevel%"=="2" (echo. & echo Could not add the school calendar automatically. & echo Outlook: Calendar - Add calendar - Add from directory - ${mailbox} & echo Show this window to the school calendar manager. (code %errorlevel%) & echo. & pause)`,
    'exit /b 0'
  ];
}

/** PowerShell 본문. {MAILBOX}·{LABEL}은 만들 때 채운다. */
const PS_BODY = String.raw`
$ErrorActionPreference = 'Stop'
$Mailbox = {MAILBOX}
$Label = {LABEL}
$Title = '학사력 추가'
$Log = Join-Path $env:TEMP 'school-calendar-add.log'
try { $Host.UI.RawUI.WindowTitle = $Title } catch { }
Write-Host ''
Write-Host '  학사력을 Outlook에 넣고 있습니다.'
Write-Host '  이 검은 창은 닫지 말고 잠시 기다려 주세요. 끝나면 저절로 닫힙니다.'
Write-Host '  Outlook이 무언가 물으면 답해 주세요.'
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

# 자세한 오류는 기록 파일에만. 창에는 사진으로 남길 단계 이름·번호만
$Code = ''
function Note([string]$step, $err) {
  $hr = ''
  try { $hr = '0x{0:X8}' -f $err.Exception.HResult } catch { }
  $script:Code = $NL + $NL + '확인용: ' + $step + ' ' + $hr
  try { Add-Content -Path $Log -Encoding UTF8 -Value ((Get-Date).ToString('s') + ' ' + $step + ' ' + $hr + ': ' + $err.Exception.Message) } catch { }
}

$Steps = "1. Outlook에서 일정을 엽니다." + $NL + "2. 왼쪽 '일정 추가' › '디렉터리에서 추가'를 누릅니다." + $NL + "3. 아래 주소를 넣고 '추가'를 누릅니다." + $NL + "    " + $Mailbox
$Help = "계속 안 되면 이 창을 사진으로 찍어 학사력 담당 선생님께 보여 주세요."

# Outlook이 바쁘다고 거절하면 잠깐 쉬었다 다시
function Retry([scriptblock]$job) {
  for ($n = 1; $n -le 5; $n++) {
    try { return (& $job) } catch {
      if ($n -eq 5) { throw }
      Start-Sleep -Milliseconds 800
    }
  }
}

if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Outlook.Application')) {
  Say ("이 컴퓨터의 Outlook은 이 파일로 넣을 수 없는 종류입니다." + $NL + "아래 순서대로 직접 넣어 주세요." + $NL + $NL + $Steps) 'info'
  exit 0
}

try {
  $ol = Retry { New-Object -ComObject Outlook.Application }
  $ns = Retry { $ol.GetNamespace('MAPI') }
  Retry { $ns.Logon('', '', $true, $false) } | Out-Null
} catch {
  Note 'open' $_
  Say ("Outlook을 열지 못했습니다." + $NL + "Outlook을 한 번 직접 켜서 로그인하신 뒤, 이 파일을 다시 두 번 눌러 주세요." + $NL + $NL + $Help + $Code) 'bad'
  exit 2
}

# Outlook이 막 켜지면 주소록이 늦게 준비되므로 몇 번 더 찾는다
$ok = $false
try {
  $rcp = $ns.CreateRecipient($Mailbox)
  for ($n = 1; $n -le 4 -and -not $ok; $n++) {
    $ok = Retry { $rcp.Resolve() }
    if (-not $ok) { Start-Sleep -Seconds 2 }
  }
} catch { Note 'resolve' $_; $ok = $false }
if (-not $ok -and -not $Code) { $Code = $NL + $NL + '확인용: resolve' }
if (-not $ok) {
  Say ("학사력 계정(" + $Mailbox + ")을 찾지 못했습니다." + $NL + "Outlook이 '허용'을 묻는 창을 띄웠다면 '허용'을 누르고 다시 해 주세요." + $NL + "인터넷 연결도 확인해 주세요." + $NL + $NL + $Help + $Code) 'bad'
  exit 2
}

try {
  $cal = Retry { $ns.GetSharedDefaultFolder($rcp, 9) }
} catch {
  Note 'open-calendar' $_
  Say ("'" + $Label + "' 일정을 열지 못했습니다." + $NL + "인터넷을 확인하고 다시 해 보세요." + $NL + "그래도 안 되면 학사력 담당 선생님께 '일정 공유'를 부탁해 주세요." + $Code) 'bad'
  exit 2
}

try {
  $exp = $ol.ActiveExplorer()
  if ($null -eq $exp) {
    $exp = Retry { $ns.GetDefaultFolder(9).GetExplorer() }
    Retry { $exp.Display() } | Out-Null
  }
  $mod = Retry { $exp.NavigationPane.Modules.GetNavigationModule(1) }
  $ownerName = ''
  try { $ownerName = [string]$rcp.Name } catch { }

  # 이미 있으면(같은 폴더) 그대로 둔다. 폴더를 못 읽는 항목만 공유 일정 묶음의 같은 이름으로 본다
  $found = $null
  $byName = $false
  $shared = Retry { $mod.NavigationGroups.GetDefaultNavigationGroup(4) }
  try {
    $groups = $mod.NavigationGroups
    for ($g = 1; $g -le $groups.Count -and $null -eq $found; $g++) {
      $nfs = $groups.Item($g).NavigationFolders
      for ($k = 1; $k -le $nfs.Count; $k++) {
        try {
          $nf = $nfs.Item($k)
          if ($ns.CompareEntryIDs($nf.Folder.EntryID, $cal.EntryID)) { $found = $nf; break }
        } catch { }
      }
    }
    if ($null -eq $found -and $ownerName) {
      $nfs = $shared.NavigationFolders
      for ($k = 1; $k -le $nfs.Count; $k++) {
        $nf = $nfs.Item($k)
        $id = $null
        try { $id = $nf.Folder.EntryID } catch { }
        if (-not $id -and [string]$nf.DisplayName -eq $ownerName) { $found = $nf; $byName = $true; break }
      }
    }
  } catch { Note 'scan' $_ }

  if ($null -eq $found) {
    # 넣기는 두 번 들어가지 않게 다시 시도하지 않는다
    $found = $shared.NavigationFolders.Add($cal)
    $msg = "'" + $Label + "' 일정을 Outlook에 넣었습니다." + $NL + "일정 화면 왼쪽 '공유 일정'에서 볼 수 있습니다. 일정이 나타나기까지 조금 걸릴 수 있습니다."
  } elseif ($byName) {
    $msg = "'" + $Label + "' 이름의 일정이 이미 Outlook 왼쪽 목록에 있습니다." + $NL + "그 일정에 내용이 안 보이면, 그 항목을 오른쪽 단추로 눌러 지운 뒤 이 파일을 다시 두 번 눌러 주세요."
  } else {
    $msg = "'" + $Label + "' 일정은 이미 Outlook에 있습니다. 따로 하실 일이 없습니다."
  }
  # 새 Outlook을 함께 켜 두신 분께만 새 Outlook 안내를 덧붙인다
  try { if (Get-Process -Name olk -ErrorAction SilentlyContinue) { $msg = $msg + $NL + $NL + "평소 쓰시는 새 Outlook에서 보이지 않으면 이렇게 넣어 주세요." + $NL + $Steps } } catch { }
  try { $exp.CurrentFolder = $ns.GetDefaultFolder(9) } catch { }
  try { $found.IsSelected = $true } catch { }
  try { $exp.Activate() } catch { }
  Say $msg 'info'
  exit 0
} catch {
  Note 'add' $_
  Say ("넣는 중에 문제가 생겼습니다." + $NL + "Outlook을 완전히 닫고(오른쪽 위 X) 이 파일을 다시 두 번 눌러 주세요." + $NL + $NL + "그래도 안 되면 이렇게 직접 넣어 주세요." + $NL + $Steps + $NL + $NL + $Help + $Code) 'bad'
  exit 2
}
`;

/** 파일 내용(줄 끝 CRLF). 주소가 이상하면 undefined */
export function buildAddFile(mailbox: string, label?: string): string | undefined {
  const m = (mailbox || '').trim();
  if (!canMakeAddFile(m)) return undefined;
  const name = cleanLabel(label || '') || '학사력';
  const body = PS_BODY.replace('{MAILBOX}', () => psQuote(m)).replace('{LABEL}', () => psQuote(name));
  const text = cmdHead(m).join('\n') + '\n' + MARK + '\n' + body.replace(/^\n/, '');
  return text.replace(/\r?\n/g, '\r\n');
}

/** 내려받기용 Blob(UTF-8, BOM 없음: BOM이 있으면 cmd가 첫 줄을 못 읽음) */
export function addFileBlob(mailbox: string, label?: string): Blob | undefined {
  const t = buildAddFile(mailbox, label);
  return t === undefined ? undefined : new Blob([t], { type: 'application/octet-stream' });
}
