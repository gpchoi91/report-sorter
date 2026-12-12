import * as cp from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import { ADD_FILE_NAME, buildAddFile, canMakeAddFile } from './calendarAddFile';

describe('학사력 추가 실행 파일', () => {
  const t = buildAddFile('calendar@daejin.sen.hs.kr', '학사력')!;
  const lines = t.split('\r\n');
  const markAt = lines.indexOf('#__RS_PS__#');

  it('파일 이름은 .cmd', () => {
    expect(ADD_FILE_NAME.endsWith('.cmd')).toBe(true);
  });
  it('줄 끝은 모두 CRLF, BOM 없음', () => {
    expect(t.replace(/\r\n/g, '').includes('\n')).toBe(false);
    expect(t.charCodeAt(0)).not.toBe(0xfeff);
    expect(t.startsWith('@echo off\r\n')).toBe(true);
  });
  it('cmd가 읽는 앞부분은 ASCII만, exit /b로 끝나고 바로 표시 줄', () => {
    expect(markAt).toBeGreaterThan(0);
    const head = lines.slice(0, markAt);
    head.forEach((l) => expect(/^[\x20-\x7e]*$/.test(l)).toBe(true));
    expect(head[head.length - 1]).toBe('exit /b 0');
  });
  it('PowerShell이 찾는 표시 줄은 파일에 딱 한 번(앞부분엔 쪼개져 있음)', () => {
    expect(t.split('#__RS_PS__#').length).toBe(2);
    expect(lines.slice(0, markAt).join('\n')).toContain("'#__RS_'+'PS__#'");
  });
  it('주소·이름이 PowerShell 문자열로 들어감', () => {
    expect(t).toContain("$Mailbox = 'calendar@daejin.sen.hs.kr'");
    expect(t).toContain("$Label = '학사력'");
    expect(t).not.toContain('{MAILBOX}');
    expect(t).not.toContain('{LABEL}');
  });
  it('클래식 Outlook 일정의 공유 일정 묶음에 추가(상수 값)', () => {
    expect(t).toContain('GetSharedDefaultFolder($rcp, 9)');
    expect(t).toContain('GetNavigationModule(1)');
    expect(t).toContain('GetDefaultNavigationGroup(4)');
    expect(t).toContain('CompareEntryIDs');
  });
  it('이름의 작은따옴표는 두 번, 줄바꿈은 빼고 40자까지', () => {
    const x = buildAddFile('calendar@daejin.sen.hs.kr', "학교'\n일정")!;
    expect(x).toContain("$Label = '학교 일정'");
    // PowerShell은 둥근 따옴표도 따옴표로 읽으므로 빼야 함
    expect(buildAddFile('calendar@daejin.sen.hs.kr', '학사‘력’‚‛"`$(x)')).toContain("$Label = '학사 력 (x)'");
    const long = buildAddFile('calendar@daejin.sen.hs.kr', '가'.repeat(80))!;
    expect(long).toContain(`$Label = '${'가'.repeat(40)}'`);
    expect(buildAddFile('calendar@daejin.sen.hs.kr', '   ')).toContain("$Label = '학사력'");
    expect(buildAddFile('calendar@daejin.sen.hs.kr')).toContain("$Label = '학사력'");
  });
  it('$& 같은 바꾸기 기호는 이름에서 빠지고 본문은 그대로', () => {
    const x = buildAddFile('calendar@daejin.sen.hs.kr', '$&일정')!;
    expect(x).toContain("$Label = '일정'");
    expect(x).toContain("$Mailbox = 'calendar@daejin.sen.hs.kr'");
  });
  it('PowerShell이 막히거나 깨지면(0·2 말고) cmd가 영어로 직접 안내하고 멈춤', () => {
    const fb = lines.find((l) => l.startsWith('if not "%errorlevel%"=="0"'))!;
    expect(fb).toContain('calendar@daejin.sen.hs.kr');
    expect(fb).toContain('pause');
    expect(lines.indexOf(fb)).toBe(markAt - 2);
  });
  it('창 안내에는 영어 오류문을 넣지 않음(기록 파일에만)', () => {
    expect(t).not.toMatch(/Say \([^\n]*Exception\.Message/);
    expect(t).toContain('school-calendar-add.log');
  });
  it('처리한 실패는 exit 2, 성공·안내는 exit 0', () => {
    expect(t).toMatch(/exit 2/);
    expect(t).not.toMatch(/exit 1\b/);
  });
  it('이상한 주소는 파일을 만들지 않음', () => {
    ['', '   ', 'calendar', "a'b@x.kr", 'a%PATH%@x.kr', 'a(b)@x.kr', 'a b@x.kr', 'a@x', 'a@x.kr"; calc', 'a@x.kr\r\nexit'].forEach((m) => {
      expect(canMakeAddFile(m)).toBe(false);
      expect(buildAddFile(m)).toBeUndefined();
    });
    expect(canMakeAddFile(undefined)).toBe(false);
    expect(canMakeAddFile(' calendar@daejin.sen.hs.kr ')).toBe(true);
    expect(buildAddFile(' calendar@daejin.sen.hs.kr ')).toContain("$Mailbox = 'calendar@daejin.sen.hs.kr'");
  });
});

/** pwsh가 있으면(개발 PC·검토 환경) PowerShell 본문이 문법상 맞는지 실제로 파싱한다 */
describe('학사력 추가 실행 파일 - PowerShell 문법', () => {
  const cands = [process.env.PWSH_PATH, '/tmp/pwsh/pwsh', 'pwsh'].filter(Boolean) as string[];
  const pwsh = cands.find((c) => {
    try {
      cp.execFileSync(c, ['-NoProfile', '-Command', 'exit 0'], { stdio: 'ignore', timeout: 20000 });
      return true;
    } catch {
      return false;
    }
  });
  (pwsh ? it : it.skip)('파싱 오류 0개(이상한 이름을 넣어도)', () => {
    ['학사력', '학사‘력’ $(calc) `"x"'].forEach((label, n) => {
      const file = `${os.tmpdir()}/rs-cal-add-${process.pid}-${n}.cmd`;
      fs.writeFileSync(file, buildAddFile('calendar@daejin.sen.hs.kr', label)!, 'utf8');
      const ps = `$t=[IO.File]::ReadAllText('${file}',[Text.Encoding]::UTF8); $b=$t.Substring($t.IndexOf('#__RS_'+'PS__#')); $e=$null; $k=$null; [void][System.Management.Automation.Language.Parser]::ParseInput($b,[ref]$k,[ref]$e); $e.Count`;
      const out = String(cp.execFileSync(pwsh!, ['-NoProfile', '-Command', ps], { timeout: 30000 })).trim();
      fs.unlinkSync(file);
      expect(out).toBe('0');
    });
  });
  (pwsh ? it : it.skip)('cmd의 PowerShell 줄: 표시 줄 없으면 9, 본문의 exit 2는 그대로 2', () => {
    const full = buildAddFile('calendar@daejin.sen.hs.kr', '학사력')!;
    const psLine = full.split('\r\n').find((l) => l.startsWith('powershell.exe'))!;
    const cmd = psLine.slice(psLine.indexOf('-Command "') + 10, -1);
    const run = (content: string): number => {
      const file = `${os.tmpdir()}/rs-cal-head-${process.pid}.cmd`;
      fs.writeFileSync(file, content, 'utf8');
      try {
        cp.execFileSync(pwsh!, ['-NoProfile', '-Command', cmd], { env: { ...process.env, RS_SELF: file }, stdio: 'ignore', timeout: 30000 });
        return 0;
      } catch (e) {
        return (e as { status: number }).status;
      } finally {
        fs.unlinkSync(file);
      }
    };
    expect(run(full.replace('#__RS_PS__#', '#__XX__#'))).toBe(9);
    const head = full.slice(0, full.indexOf('#__RS_PS__#'));
    expect(run(head + '#__RS_PS__#\r\ntry { exit 2 } catch { }\r\nexit 0\r\n')).toBe(2);
    expect(run(head + '#__RS_PS__#\r\nWrite-Host \'한글\'\r\nexit 0\r\n')).toBe(0);
  });
});
