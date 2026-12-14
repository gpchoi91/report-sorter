/**
 * 예전 파일 연결 끊기(사용자 결정 2026-12-14): 예전 명단·시간표 파일은 그 자리에 그대로 두고 앱·API·실행기는 읽지도 쓰지도 않는다.
 * 옛 경로·파일 이름·옛 폴더는 config.ts의 LEGACY_CONFIG_VALUES(알아보기 전용)와 시험 파일에만 있어야 한다.
 * 이 시험은 저장소의 소스·안내 글을 모두 읽어 그 밖에 옛 값이 적혀 있으면 실패한다.
 */
import { DATA_FOLDER, DEFAULT_CONFIG, LEGACY_CONFIG_VALUES, STUDENT_FILE_NAME, TEACHER_FILE_NAME, isLegacyFile, openConfiguredFile, resolveConfiguredFile } from './config';
// eslint-disable-next-line @typescript-eslint/no-require-imports
const fs = require('fs');
// eslint-disable-next-line @typescript-eslint/no-require-imports
const path = require('path');

const ROOT: string = path.join(__dirname, '../../../..');
/** 옛 파일·폴더를 가리키는 글(일반 낱말 '담임 명단'·'계정'은 넣지 않음) */
const OLD = [
  '학생 계정 정리',
  '시간표(담임, 반별)',
  '10. 교육정보부',
  '학생계정/',
  '구글 및 MS 학생 계정',
  '99. 예전',
  '예전 자료',
  '학교 자료/지도 당번표',
  '대진고 편의 기능 통합 자료',
  '이동반 편성(입력)'
];
const SKIP_DIRS = ['node_modules', 'lib', 'lib-commonjs', 'dist', 'web-dist', 'temp', 'release', 'jest-output', '.git', 'sharepoint', 'coverage'];
const EXT = /\.(ts|tsx|js|mjs|cjs|json|md|yml|yaml|html|scss|ps1|txt|xml)$/i;

function walk(dir: string, out: string[]): void {
  let names: string[] = [];
  try {
    names = fs.readdirSync(dir);
  } catch {
    return;
  }
  names.forEach((n) => {
    const p = path.join(dir, n);
    const st = fs.statSync(p);
    if (st.isDirectory()) {
      if (SKIP_DIRS.indexOf(n) < 0) walk(p, out);
    } else if (EXT.test(n) && n !== 'package-lock.json') out.push(p);
  });
}

/** 허락된 곳: 시험 파일, config.ts의 LEGACY_CONFIG_VALUES 배열 안 */
function scanText(rel: string, text: string): string[] {
  if (/\.test\.(ts|tsx|js|mjs)$/.test(rel) || /(^|\/)api\/test\//.test(rel)) return [];
  let t = text;
  if (/services\/config\.ts$/.test(rel)) {
    const a = t.indexOf('export const LEGACY_CONFIG_VALUES');
    const b = a >= 0 ? t.indexOf('];', a) : -1;
    if (a >= 0 && b > a) t = t.slice(0, a) + t.slice(b + 2);
  }
  const hits: string[] = [];
  t.split(/\r?\n/).forEach((line, i) => {
    // 한 줄에 여러 옛 낱말이 있어도 한 건으로 센다(첫 낱말을 보임)
    const w = OLD.find((x) => line.indexOf(x) >= 0);
    if (w) hits.push(`${rel}:${i + 1}: ${w}`);
  });
  return hits;
}

describe('예전 파일 참조 0건', () => {
  it('소스·안내 글에 옛 경로·이름이 LEGACY_CONFIG_VALUES 밖에 없다', () => {
    const files: string[] = [];
    ['src', 'web', 'api', '.github', 'deploy', 'teams', 'config', 'scripts', 'docs'].forEach((d) => walk(path.join(ROOT, d), files));
    ['README.md', 'CLAUDE.md', 'package.json'].forEach((f) => {
      if (fs.existsSync(path.join(ROOT, f))) files.push(path.join(ROOT, f));
    });
    expect(files.length).toBeGreaterThan(50);
    const hits: string[] = [];
    files.forEach((f) => hits.push(...scanText(path.relative(ROOT, f).replace(/\\/g, '/'), fs.readFileSync(f, 'utf8'))));
    expect(hits).toEqual([]);
  });

  it('검사기가 옛 값을 찾아낸다(LEGACY 배열 밖, 시험 파일 아님)', () => {
    expect(scanText('src/x.ts', "const a = '시간표(담임, 반별).xlsx';")).toHaveLength(1);
    expect(scanText('src/x.ts', "const a = '01. 학교 자료/지도 당번표';")).toHaveLength(1);
    expect(scanText('src/x.test.ts', "const a = '10. 교육정보부';")).toHaveLength(0);
    expect(scanText('src/services/config.ts', "export const LEGACY_CONFIG_VALUES: string[] = [\n  '10. 교육정보부/a.xlsx'\n];\nconst b = 1;")).toHaveLength(0);
    expect(scanText('src/services/config.ts', "export const LEGACY_CONFIG_VALUES: string[] = [\n];\nconst b = '99. 예전 자료';")).toHaveLength(1);
  });
});

describe('옛 파일 알아보기(읽지 않고 연결 안 됨으로 봄)', () => {
  const legacyFiles = LEGACY_CONFIG_VALUES.filter((v) => /\.xlsx$/.test(v));
  it('옛 파일 이름·옛 통합 자료 폴더는 옛 파일, 새 폴더의 통합 자료는 아님', () => {
    legacyFiles.forEach((v) => expect(isLegacyFile(v.slice(v.lastIndexOf('/') + 1), v.slice(0, v.lastIndexOf('/')))).toBe(true));
    // 옛 이름은 폴더를 몰라도 이름만으로 안다
    const named = legacyFiles.map((v) => v.slice(v.lastIndexOf('/') + 1)).filter((n) => n !== STUDENT_FILE_NAME && n !== TEACHER_FILE_NAME);
    expect(named.length).toBe(2);
    named.forEach((n) => expect(isLegacyFile(n)).toBe(true));
    expect(isLegacyFile(STUDENT_FILE_NAME, DATA_FOLDER)).toBe(false);
    expect(isLegacyFile(TEACHER_FILE_NAME, `${DATA_FOLDER}(테스트)`)).toBe(false);
    expect(isLegacyFile(STUDENT_FILE_NAME)).toBe(false);
    expect(isLegacyFile('학적변동.xlsx', '어느 폴더')).toBe(false);
  });

  const fakeGraph = (name: string, path: string): { calls: string[]; g: never } => {
    const calls: string[] = [];
    const g = {
      resolveShare: async () => {
        calls.push('share');
        return { id: 'I1', driveId: 'D1', webUrl: 'https://x/y', name, parentPath: path };
      },
      call: async (m: string, u: string) => {
        calls.push(`${m} ${u}`);
        return new ArrayBuffer(0);
      },
      download: async () => {
        calls.push('download');
        return new ArrayBuffer(0);
      },
      getItemByPath: async () => {
        calls.push('item');
        return { id: 'I2', webUrl: 'https://x/z', name: STUDENT_FILE_NAME };
      }
    } as never;
    return { calls, g };
  };

  it('파일·연결에 옛 파일 링크가 있으면 내용을 받지 않고 새 통합 자료를 연결하라고 알린다', async () => {
    const v = legacyFiles[0];
    const f = fakeGraph(v.slice(v.lastIndexOf('/') + 1), v.slice(0, v.lastIndexOf('/')));
    const data = { rosterDriveId: 'D0', settings: { files: { roster: 'https://x/old' } } } as never;
    await expect(openConfiguredFile(f.g, DEFAULT_CONFIG, data, 'roster')).rejects.toThrow(`'${STUDENT_FILE_NAME}'를 연결`);
    expect(f.calls).toEqual(['share']);
    await expect(resolveConfiguredFile(f.g, DEFAULT_CONFIG, data, 'schedule')).rejects.toThrow('옛 파일');
  });

  it('구성 경로가 옛 파일이면 받지 않는다(기본 경로는 새 통합 자료)', async () => {
    const f = fakeGraph(STUDENT_FILE_NAME, DATA_FOLDER);
    const data = { rosterDriveId: 'D0', settings: {} } as never;
    await expect(openConfiguredFile(f.g, { ...DEFAULT_CONFIG, rosterFilePath: legacyFiles[1] }, data, 'roster')).rejects.toThrow('옛 파일');
    expect(f.calls).toEqual([]);
    await openConfiguredFile(f.g, DEFAULT_CONFIG, data, 'roster');
    expect(f.calls[0]).toBe('download');
  });
});
