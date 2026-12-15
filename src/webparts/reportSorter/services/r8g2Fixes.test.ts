/**
 * 8회차 g2 고침 시험(화면 글): 간편 관리센터 세 탭의 원문 접기(R8U-1), 당번 보호 요약·'반별로 남은 분' 이름(R8U-5),
 * Entra 앱 자리 글 하나로(R8U-6), 앞 기본 관리자 모름 주의 막대(R8U-7). 학교 시스템에는 요청하지 않는다.
 */
import * as fs from 'fs';
import * as path from 'path';
import { IGuardPool, IRoleGuard } from './adminRecord';
import { IAppSettings } from './config';
import { guardDiffLines, guardSnapshot, guardSummary } from './roleGuard';
import { IClassLockResult, classLockNote } from './classFileLock';
import { mailLabeler } from './teachers';
import { entraAppWhere, setWebClientId } from './env';
import { calReadError, syncError } from './academicSync';
import { calendarErr } from './meeting';
import { handoverUnknownText } from '../components/AdminRoles';

const ROOT = path.join(__dirname, '../../../..');
const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const C = 'src/webparts/reportSorter/components/';

describe('R8U-1 간편 관리센터 세 탭도 원문은 접은 관리자용 자세히', () => {
  it('학적변동 처리·학생 계정 만들기·그룹 지우기·그룹 회원·공용 부품이 DetailText로', () => {
    const files: [string, RegExp[]][] = [
      ['M365Enroll.tsx', [/<DetailText text=\{note\} \/>/, /<DetailText text=\{rosterErr\} \/>/, /<DetailText text=\{m\} \/>/]],
      ['M365NewStudent.tsx', [/<DetailText text=\{note\} \/>/]],
      ['M365GroupDelete.tsx', [/<DetailText text=\{note\} \/>/]],
      ['M365GroupMembers.tsx', [/<DetailText text=\{err\} \/>/]],
      ['M365Parts.tsx', [/className=\{styles\.mcErr\}><DetailText text=\{err\} \/>/, /<DetailText text=\{err\} \/>\n\s*<\/MessageBar>/]]
    ];
    files.forEach(([f, res]) => {
      const t = src(C + f);
      expect(t).toContain("import { DetailText } from './ViewBoundary';");
      res.forEach((re) => expect(t).toMatch(re));
      // 오류 막대 안에 글을 그대로 넣지 않음
      expect(t).not.toMatch(/MessageBarType\.error[^>]*>\n\s*\{(note|err|rosterErr)\}\n/);
    });
  });
});

describe('R8U-5 메일 대신 이름', () => {
  const who = mailLabeler([
    { name: '가○○', email: 'a@x' },
    { name: '나○○', email: 'b@x', upn: 'b-login@x' },
    { name: '나○○', email: 'c@x' },
    { name: '', email: 'd@x' }
  ]);
  it('이름을 찾고, 같은 이름이면 이름(메일), 모르면 메일', () => {
    expect(who('a@x')).toBe('가○○');
    expect(who('A@X')).toBe('가○○');
    expect(who('b@x')).toBe('나○○(b@x)');
    expect(who('b-login@x')).toBe('나○○(b-login@x)');
    expect(who('c@x')).toBe('나○○(c@x)');
    expect(who('d@x')).toBe('d@x');
    expect(who('z@x')).toBe('z@x');
    // 같은 분이 메일·로그인 주소 두 줄로 있어도 같은 이름 둘로 세지 않음
    expect(mailLabeler([{ name: '다○○', email: 'e@x' }, { name: '다○○', upn: 'e@x' }])('e@x')).toBe('다○○');
  });

  const pool = (exclude: string[]): IGuardPool => ({ groups: [{ mail: 't@x', name: '교사' }], include: [], exclude });
  const settings = (p: IGuardPool): IAppSettings => ({ duty: { pool: { lunch: p } } }) as unknown as IAppSettings;
  const line = (l: string[]): string => l.filter((x) => x.indexOf('지도 당번 선생님') === 0)[0];

  it('보호 요약·다른 값 줄의 뺀 분', () => {
    expect(line(guardSummary(settings(pool(['a@x', 'z@x'])), (k) => k, who))).toContain('뺀 분 가○○, z@x');
    // who를 주지 않으면 예전처럼 메일
    expect(line(guardSummary(settings(pool(['a@x']))))).toContain('뺀 분 a@x');
    const ref: IRoleGuard = { ...guardSnapshot(settings(pool(['a@x']))) };
    const l = line(guardDiffLines(settings(pool(['c@x'])), ref, (k) => k, who));
    expect(l).toContain('뺀 분 새로 나○○(c@x)');
    expect(l).toContain('뺀 분에서 다시 넣음 가○○');
  });

  it("학생 정보 파일 '반별로 남은 분'", () => {
    const r: IClassLockResult = {
      ok: true,
      locked: 0,
      fixed: 0,
      same: 1,
      skipped: [],
      unknown: [],
      foreign: 1,
      keptPeople: ['a@x', 'z@x'],
      keptBy: { '1-2': ['a@x', 'z@x'] },
      heldBy: { '1-3': ['c@x'] }
    } as unknown as IClassLockResult;
    expect(classLockNote(r, who)!.detail).toBe('1-2: 가○○, z@x\n1-3 (보류): 나○○(c@x)');
    expect(classLockNote(r)!.detail).toBe('1-2: a@x, z@x\n1-3 (보류): c@x');
  });

  it('화면이 선생님 목록으로 이름을 찾음', () => {
    const roles = src(C + 'AdminRoles.tsx');
    expect(roles).toContain('mailLabeler(people)');
    expect((roles.match(/who=\{who\}/g) || []).length).toBe(3);
    expect(roles).toContain('guardDiffLines(g.shown, ref.guard, featureLabel, who)');
    expect(src(C + 'AdminMyClass.tsx')).toContain('setNote(classLockNote(r, who))');
  });
});

describe('R8U-6 Entra 앱 자리', () => {
  afterEach(() => setWebClientId(''));
  it("'클라이언트 ID가 ○○인 앱', 조각 문장 없음, 메뉴 이름은 'API 사용 권한' 하나", () => {
    const t = entraAppWhere('abc0');
    expect(t).toBe('Entra 관리 센터 › 앱 등록 › 모든 애플리케이션에서 클라이언트 ID가 abc0인 앱(앱 이름은 학교마다 다릅니다) › API 사용 권한');
    expect(entraAppWhere()).toContain('웹 버전이 로그인하는 앱(클라이언트 ID는 웹 앱 설정 app-config.json에 있습니다)');
    setWebClientId('abc0');
    expect(entraAppWhere()).toBe(t);
  });

  it('학사력·일정 권한 오류 네 곳이 같은 자리 글', () => {
    setWebClientId('abc0');
    const where = entraAppWhere();
    const texts = [
      syncError(new Error('AADSTS65001: consent')),
      syncError(Object.assign(new Error('denied'), { status: 403 })),
      calReadError(new Error('AADSTS65001: consent')),
      calendarErr(Object.assign(new Error('Forbidden'), { status: 403 }))
    ];
    texts.forEach((x) => {
      expect(x).toContain(where);
      expect(x).not.toContain('API 권한에');
      expect(x).toContain("'관리자 동의 허용'");
    });
    ['src/webparts/reportSorter/services/academicSync.ts', 'src/webparts/reportSorter/services/meeting.ts', 'web/auth.ts'].forEach((f) => {
      expect(src(f)).not.toMatch(/API 권한[에›]/);
      expect(src(f)).not.toContain('학교가 등록할 때 정한 이름');
    });
    expect(src('web/main.tsx')).toContain('setWebClientId(cfg.clientId)');
  });
});

describe('R8U-7 앞 기본 관리자 모름', () => {
  it('주의 막대로, 명단 다시 저장 막대를 소용없게 읽히지 않게', () => {
    const t = handoverUnknownText('김○○');
    expect(t).toContain('지금 기본 관리자: 김○○');
    expect(t).toContain('그 연수 담당자가 한 번 더 확인해 주세요');
    expect(t).toContain("위에 '명단 다시 저장' 안내가 따로 보이면 그것은 그대로 해 주세요");
    expect(t).not.toContain('지금 담당자가');
    const roles = src(C + 'AdminRoles.tsx');
    expect(roles).toMatch(/key="succ"\n\s*messageBarType=\{MessageBarType\.warning\}/);
    // 짐작한 앞 기본 관리자가 있으면 같은 막대 하나에 합친다(R9U-6)
    expect(roles).toContain('{handoverUnknownText(succ.name, g ? guessLabel(g) : undefined)}');
    expect(src('src/webparts/reportSorter/services/yearChecklist.ts')).toContain('‘넘기기를 마쳤습니다’ 노란 주의 막대');
  });
});
