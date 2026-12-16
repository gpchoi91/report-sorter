/**
 * 16회차 g3 문서·시험 도구 시험(R16F-3·R16F-7 문서·R16C-7).
 * - R16F-3: ⓪-1 순서를 실제로 할 수 있게(② 끝나면 곧바로 ③ 다시 열고 ③-2), 화면·문서 글에 개발 내부 번호(R15F-7, 11회차 등)가 없음
 * - R16F-7: 15분 '다른 화면이 바꾸는 중' 글이 감독 안내의 모든 방법에, release.yml 주석 학생 모양, 인수인계 '두 가지'
 * - R16C-7: psMiniRun이 .NET 정규식 원자 그룹·조건 그룹·짝 맞추기 그룹·문자 묶음 빼기를 조용히 다르게 돌리지 않음
 */
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import * as ts from 'typescript';
import { DEPLOY_ORDER, EXAM_REPLACE_NOTE, NO_STUDENT_FIRST_NOTE, ROLLBACK_24_NOTE, TEAM_CONSENT_NOTE } from './yearChecklist';
import { guideDef } from './guides';
import { handoverFacts } from './handoverDoc';
import { PsError, PsMini, netRegexSource } from './psMiniRun';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const README = readRoot('README.md');
const YML = readRoot('.github/workflows/release.yml');
const GUIDE = readRoot('src/webparts/reportSorter/components/AdminGuide.tsx');
const HANDOVER = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' })
  .map((f) => f.value)
  .join('\n');

/** 개발 내부 번호: R15F-7, R4F-13, 11회차 … */
const INTERNAL_ID = /R\d{1,2}[CUF]-\d+|\d+회차/;

describe('R16F-3 ⓪-1: 이미 조직 전체 동의면 ② 끝나는 대로 곧바로 ③ 다시 열고 다른 일보다 먼저 ③-2', () => {
  it('체크리스트·README·release.yml(주석·요약)·관리 안내가 할 수 있는 순서로 같게', () => {
    const texts: [string, string][] = [
      ['TEAM_CONSENT_NOTE', TEAM_CONSENT_NOTE],
      ['NO_STUDENT_FIRST_NOTE', NO_STUDENT_FIRST_NOTE],
      ['README', README],
      ['release.yml', YML],
      ['AdminGuide', GUIDE]
    ];
    for (const [name, t] of texts) {
      // 할 수 없는 순서(③ 확인보다 먼저 ③-2)가 남지 않음: ‘학생을 넣을 수 없는 팀’ 칸은 새 버전 화면(③ 뒤)에만 있음
      expect([name, /③ 확인보다 먼저|③보다 먼저|② 운영 배포 바로 뒤|② 바로 뒤/.test(t)]).toEqual([name, false]);
      expect([name, /끝나는 대로 곧바로/.test(t)]).toEqual([name, true]);
      expect([name, /다른 일보다 먼저/.test(t)]).toEqual([name, true]);
    }
    expect(TEAM_CONSENT_NOTE).toContain('새 버전 화면에만 있음');
    expect(README).toContain('`학생을 넣을 수 없는 팀` 칸은 새 버전 화면에만 있음');
    expect(DEPLOY_ORDER).toContain(TEAM_CONSENT_NOTE);
    // release 요약 줄에도
    expect(YML).toContain("② 끝나는 대로 곧바로 ③ Teams를 다시 열고 새 버전이 보이면 다른 일보다 먼저 ③-2('학생을 넣을 수 없는 팀' 칸은 새 버전 화면에만 있음)");
  });
});

/** 소스 파일의 글(문자열·템플릿 조각·JSX 글) 가운데 내부 번호가 든 것 */
function idsInSource(file: string): string[] {
  const src = fs.readFileSync(file, 'utf8');
  const sf = ts.createSourceFile(file, src, ts.ScriptTarget.Latest, true, file.endsWith('x') ? ts.ScriptKind.TSX : ts.ScriptKind.TS);
  const found: string[] = [];
  const isRunbook = path.basename(file) === 'graphRunbook.ts';
  const visit = (n: ts.Node): void => {
    if (
      ts.isStringLiteralLike(n) ||
      n.kind === ts.SyntaxKind.TemplateHead ||
      n.kind === ts.SyntaxKind.TemplateMiddle ||
      n.kind === ts.SyntaxKind.TemplateTail ||
      ts.isJsxText(n)
    ) {
      let t = (n as ts.LiteralLikeNode).text;
      // 실행기(PowerShell) 글의 주석(<# … #>, # …)은 코드 주석이라 뺌
      if (isRunbook) t = t.replace(/<#[\s\S]*?#>/g, '').replace(/(^|\s)#[^\n]*/g, '$1');
      const m = INTERNAL_ID.exec(t);
      if (m) found.push(`${path.relative(ROOT, file)}:${sf.getLineAndCharacterOfPosition(n.getStart()).line + 1} ${m[0]}`);
    }
    ts.forEachChild(n, visit);
  };
  visit(sf);
  return found;
}

function sourceFiles(dir: string, out: string[] = []): string[] {
  if (!fs.existsSync(dir)) return out;
  for (const f of fs.readdirSync(dir)) {
    const p = path.join(dir, f);
    if (fs.statSync(p).isDirectory()) {
      if (['node_modules', 'lib', 'lib-commonjs', 'dist', 'temp', 'web-dist'].indexOf(f) < 0) sourceFiles(p, out);
    } else if (/\.(tsx?|mts)$/.test(f) && !/\.test\.|\.d\.ts$/.test(f)) out.push(p);
  }
  return out;
}

describe('R16F-3 화면·문서 글에 개발 내부 번호(지적 번호·회차)가 없음', () => {
  it('앱·API·웹 소스의 글(문자열·JSX)에 없음', () => {
    const files = ['src', 'api/src', 'web'].reduce((a: string[], d) => sourceFiles(path.join(ROOT, d), a), []);
    expect(files.length).toBeGreaterThan(100);
    expect(files.some((f) => f.endsWith('yearChecklist.ts'))).toBe(true);
    expect(files.reduce((a: string[], f) => a.concat(idsInSource(f)), [])).toEqual([]);
  });
  it('README·api/README와 워크플로 실행 요약·오류 글(echo)에 없음', () => {
    for (const rel of ['README.md', 'api/README.md']) expect([rel, readRoot(rel).match(INTERNAL_ID)]).toEqual([rel, null]);
    for (const rel of ['.github/workflows/release.yml', '.github/workflows/pages.yml', '.github/workflows/api.yml']) {
      const echoes = readRoot(rel)
        .split('\n')
        .filter((l) => /^\s*(?:echo |.*\becho ")/.test(l) && !/^\s*#/.test(l))
        .filter((l) => INTERNAL_ID.test(l));
      expect([rel, echoes]).toEqual([rel, []]);
    }
  });
  it('검사가 실제로 잡음(글 안 번호는 잡고 주석은 넘김)', () => {
    const tmp = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'r16g3-id-')), 'x.tsx');
    fs.writeFileSync(tmp, "// 15회차 R15F-7 주석\nexport const A = '순서(15회차 R15F-7)';\nexport const B = <b>그대로(R4F-13)</b>;\nexport const C = `x ${A} 11회차`;\n");
    expect(idsInSource(tmp).map((x) => x.replace(/^.*:(\d+) /, '$1 '))).toEqual(['2 15회차', '3 R4F-13', '4 11회차']);
  });
  it('옮긴 번호는 주석에 남음(체크리스트)', () => {
    expect(TEAM_CONSENT_NOTE.indexOf('⓪-1 (배포 전에 먼저) ')).toBe(0);
    expect(ROLLBACK_24_NOTE).toContain('문제가 생기면 고친 새 버전을 올립니다.');
    expect(readRoot('src/webparts/reportSorter/services/yearChecklist.ts')).toContain("고친 새 버전을 올립니다.'; // 11회차 R11F-5");
  });
});

describe('R16F-7 문서 작은 것', () => {
  it('15분 ‘다른 화면이 바꾸는 중’ 건너뛰기는 감독 안내의 모든 방법(그대로 두고 새로 더 걸기 포함)', () => {
    const send = guideDef('exam')!.lines.map((l) => l.text).find((l) => l.includes('**지우고 새로 걸기** 또는 **그대로 두고 새로 더 걸기**'))!;
    for (const t of [send, EXAM_REPLACE_NOTE, README]) {
      expect(t).toMatch(/지금 바로 보내기·지우고 새로 걸기·그대로 두고 새로 더 걸기\)? ?[^.]*다른 화면이 같은 날 옛 예약을 막 바꾸는 중\(15분 안\)/);
    }
    expect(send).not.toContain('**지금 바로 보내기**나 **지우고 새로 걸기** 때 다른 화면이');
    // 코드도 어느 방법이든 건너뜀(그대로 두고 새로 더 걸기 = replace 아님에서도 busyMail을 봄)
    // 17회차: 감독 확인 뒤 일은 services/examRun.ts로 옮김
    const view = readRoot('src/webparts/reportSorter/services/examRun.ts');
    const loop = view.slice(view.indexOf('for (const t of o.people)'));
    expect(loop.indexOf('if (bRows.length)')).toBeGreaterThan(0);
    expect(loop.slice(0, loop.indexOf('if (bRows.length)'))).not.toMatch(/replace|오래된|keepOld/);
  });
  it('R16F-8 체크리스트 ①도 테스트 성공 기록이 없으면 멈춘다고 적음(경고만이라는 옛 글 없음)', () => {
    expect(DEPLOY_ORDER).not.toContain('성공 기록이 없으면 실행 요약에 경고가 남습니다');
    expect(DEPLOY_ORDER).toContain('성공 기록이 없어도 멈춥니다');
    expect(DEPLOY_ORDER).toContain('‘테스트 성공 기록이 없어도 올리기’ 칸');
  });
  it('release.yml 주석의 학생 모양은 학년도2자리_학번(반_학번 아님)', () => {
    expect(YML).not.toContain('반_학번@');
    expect(YML).toContain('학년도2자리_학번@ 예: 26_10101@');
  });
  it('인수인계: ‘이 두 가지’ 대신 무엇을 다시 하는지 이름으로', () => {
    expect(HANDOVER).not.toContain('이 두 가지(운영 배포 순서 ⓪, 실행 프로그램 다시 준비)');
    expect(HANDOVER).toContain('운영 배포 순서 ⓪(흐름 확인)과 실행 프로그램 다시 준비를 다시 하고');
  });
});

describe('R16C-7 psMiniRun: .NET에만 있는 정규식 구문은 조용히 다르게 돌지 않고 시험 실패', () => {
  const p = new PsMini().load(
    [
      'function M([string]$u, [string]$re) { return ($u -match $re) }',
      "function T([string]$u, [string]$re) { try { return ($u -match $re) } catch { return 'caught' } }"
    ].join('\n')
  );
  const unsupported = ['^(?>a+)b$', '^[a-z-[aeiou]]+$', '^(?(x)x|y)$', "^(?'n'a)$", '^(?<o-c>a)$', '^(?<-c>a)$', '[\\w-[0-9]]'];
  it('원자 그룹·문자 묶음 빼기·조건 그룹·따옴표 이름·짝 맞추기 그룹은 PsError가 아닌 오류(catch가 삼키지 않음)', () => {
    for (const re of unsupported) {
      expect(() => netRegexSource(re)).toThrow('다루지 않는 .NET 정규식');
      let err: unknown;
      try {
        netRegexSource(re);
      } catch (e) {
        err = e;
      }
      expect([re, err instanceof PsError]).toEqual([re, false]);
      // PowerShell try/catch 안에서도 시험 실패로 올라감(‘잘못된 정규식’으로 삼켜 무효 무늬로 보지 않음)
      expect(() => p.call('T', 'aab', re)).toThrow('다루지 않는 .NET 정규식');
    }
  });
  it('JS와 .NET이 같게 도는 구문은 그대로: 이름 그룹·앞뒤 보기·문자 묶음 안 - (범위·글자)', () => {
    expect(p.call('M', 'ab', '^(?<x>a)b$')).toBe(true);
    expect(p.call('M', 'ab', '^a(?=b)')).toBe(true);
    expect(p.call('M', 'ab', '(?<=a)b$')).toBe(true);
    expect(p.call('M', 'ab', '(?<!a)b$')).toBe(false);
    expect(p.call('M', 'a-b', '^[a-z-]+$')).toBe(true);
    expect(p.call('M', '26_1-01', '^\\d{2}_[0-9\\-]+$')).toBe(true);
    expect(p.call('M', '[x]', '^\\[x\\]$')).toBe(true);
    // 진짜 잘못된 무늬는 그대로 PowerShell 예외(PsError)라 catch가 잡음
    expect(p.call('T', 'a', '(')).toBe('caught');
  });
});
