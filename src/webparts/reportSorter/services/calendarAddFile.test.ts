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
    expect(head[head.length - 1]).toBe('exit /b');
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
    expect(x).toContain("$Label = '학교'' 일정'");
    const long = buildAddFile('calendar@daejin.sen.hs.kr', '가'.repeat(80))!;
    expect(long).toContain(`$Label = '${'가'.repeat(40)}'`);
    expect(buildAddFile('calendar@daejin.sen.hs.kr', '   ')).toContain("$Label = '학사력'");
    expect(buildAddFile('calendar@daejin.sen.hs.kr')).toContain("$Label = '학사력'");
  });
  it('$& 같은 바꾸기 기호가 이름에 있어도 그대로', () => {
    expect(buildAddFile('calendar@daejin.sen.hs.kr', '$&일정')).toContain("$Label = '$&일정'");
  });
  it('이상한 주소는 파일을 만들지 않음', () => {
    ['', '   ', 'calendar', "a'b@x.kr", 'a b@x.kr', 'a@x', 'a@x.kr"; calc', 'a@x.kr\r\nexit'].forEach((m) => {
      expect(canMakeAddFile(m)).toBe(false);
      expect(buildAddFile(m)).toBeUndefined();
    });
    expect(canMakeAddFile(undefined)).toBe(false);
    expect(canMakeAddFile(' calendar@daejin.sen.hs.kr ')).toBe(true);
    expect(buildAddFile(' calendar@daejin.sen.hs.kr ')).toContain("$Mailbox = 'calendar@daejin.sen.hs.kr'");
  });
});
