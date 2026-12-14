/**
 * 학생 사진 보기(읽기 전용). 사진 파일은 만들지 않고, 시험에는 몇 바이트짜리 지어낸 배열만 쓴다.
 * 학번·이름은 모두 지어낸 값이다.
 */
import {
  PHOTO_FOLDER,
  clearPhotoCache,
  loadFull,
  loadPhotoIndex,
  loadThumb,
  mapPhotos,
  photoFolderName,
  photoIdOf,
  photoOf,
  photoSetOf,
  photoYearOf,
  photoYearPath,
  showPhotoColumn
} from './studentPhotos';
import { APP_ROOT_FOLDER, DATA_FOLDER } from './config';
import { setAppEnv } from './env';
import { courseListHead } from './accountCells';
import { YEAR_STEPS } from './yearChecklist';
// eslint-disable-next-line @typescript-eslint/no-require-imports
const fs = require('fs');
// eslint-disable-next-line @typescript-eslint/no-require-imports
const path = require('path');

const ROOT: string = path.join(__dirname, '../../../..');
const TINY = new Uint8Array([1, 2, 3, 4]).buffer;

const file = (id: string, name: string): { id: string; name: string; file: { mimeType: string } } => ({ id, name, file: { mimeType: 'image/jpeg' } });

afterEach(() => {
  setAppEnv('production');
  clearPhotoCache();
});

describe('학번 → 사진 파일', () => {
  it('학번.jpg·.jpeg·.png를 대소문자 상관없이 읽는다', () => {
    ['10101.jpg', '10101.JPG', '10101.jpeg', '10101.JPEG', '10101.png', '10101.Png', ' 10101.jpg '].forEach((n) => expect(photoIdOf(n)).toBe('10101'));
  });
  it('맞지 않는 이름은 무시한다', () => {
    ['10101.gif', '10101 (1).jpg', '사진1.jpg', '1010.jpg', '101011.jpg', 'a10101.jpg', '10101.jpg.txt', '10101', '', undefined].forEach((n) => expect(photoIdOf(n)).toBeUndefined());
  });
  it('폴더 항목에서 학번별 사진만 뽑는다(하위 폴더·다른 파일 무시)', () => {
    const idx = mapPhotos([
      file('a', '10101.jpg'),
      file('b', '10102.PNG'),
      file('c', '메모.txt'),
      { id: 'd', name: '10103.jpg', folder: { childCount: 0 } },
      file('e', '10104 복사본.jpg')
    ]);
    expect(Object.keys(idx).sort()).toEqual(['10101', '10102']);
    expect(idx['10101']).toEqual({ id: 'a', name: '10101.jpg', type: 'image/jpeg' });
    expect(idx['10102'].type).toBe('image/png');
  });
  it('같은 학번이 둘이면 .jpg, .jpeg, .png 순으로 하나(순서와 상관없이 같은 결과)', () => {
    const a = mapPhotos([file('p', '20101.png'), file('j', '20101.jpeg'), file('g', '20101.JPG')]);
    const b = mapPhotos([file('g', '20101.JPG'), file('p', '20101.png'), file('j', '20101.jpeg')]);
    expect(a['20101'].id).toBe('g');
    expect(b['20101'].id).toBe('g');
    expect(mapPhotos([file('p', '20102.png'), file('j', '20102.jpeg')])['20102'].id).toBe('j');
  });
});

describe('사진 칸 보이기·숨기기', () => {
  const idx = mapPhotos([file('a', '10101.jpg')]);
  it('사진이 하나도 없으면 칸이 없다(자료 없음·빈 목록)', () => {
    expect(photoSetOf('D', 2026, {})).toBeUndefined();
    expect(photoSetOf('D', 2026, undefined)).toBeUndefined();
    expect(showPhotoColumn(undefined, ['10101', '10102'])).toBe(false);
    expect(showPhotoColumn({}, ['10101'])).toBe(false);
    expect(courseListHead([{ email: 'x@example.com' }], false)).toEqual(['순번', '학번', '이름', 'MS 계정']);
  });
  it('일부 학생만 사진이 있으면 칸이 있고, 없는 학생은 빈 칸', () => {
    expect(showPhotoColumn(idx, ['10101', '10102'])).toBe(true);
    expect(photoOf(idx, '10101')).toBeDefined();
    expect(photoOf(idx, '10102')).toBeUndefined();
    expect(photoSetOf('D', 2026, idx)).toEqual({ driveId: 'D', year: 2026, index: idx });
  });
  it('이 표의 학생에게 사진이 없으면 칸이 없다', () => {
    expect(showPhotoColumn(idx, ['20101', '20102'])).toBe(false);
  });
  it('수업 명단 사진 칸은 이름 바로 앞', () => {
    expect(courseListHead([{ email: 'x@example.com', senAccount: 'abc' }], true)).toEqual(['순번', '학번', '사진', '이름', 'MS 계정', '센스쿨 계정']);
  });
});

describe('사진 폴더 위치', () => {
  it('운영: 앱 설정 폴더 안 02. 학생 사진/학년도, 01. 학교 자료와 같은 부모', () => {
    expect(photoFolderName()).toBe('02. 학생 사진');
    expect(photoYearPath(2026)).toBe(`${APP_ROOT_FOLDER}/02. 학생 사진/2026`);
    const parent = (p: string): string => p.slice(0, p.lastIndexOf('/'));
    expect(parent(parent(photoYearPath(2026)))).toBe(parent(DATA_FOLDER));
  });
  it('테스트: 02. 학생 사진(테스트)/학년도', () => {
    setAppEnv('test');
    expect(photoFolderName()).toBe('02. 학생 사진(테스트)');
    expect(photoYearPath(2027)).toBe(`${APP_ROOT_FOLDER}/02. 학생 사진(테스트)/2027`);
  });
  it('학년도는 학생 시트가 담은 명단 학년도(지난 학년도 명단이면 지난 학년도)', () => {
    // 3월인데 수강 시트가 지난 학년도: 학생 시트는 아직 지난해 학번
    expect(photoYearOf({ settings: {}, rosterYear: 2026 }, new Date(2027, 2, 10))).toBe(2026);
    // 2월에 새 학년도 명단으로 미리 바꿈
    expect(photoYearOf({ settings: {}, rosterYear: 2027 }, new Date(2027, 1, 10))).toBe(2027);
    expect(photoYearOf({ settings: {}, rosterYear: 2026 }, new Date(2026, 8, 1))).toBe(2026);
  });
});

/** 지어낸 Graph: 부른 주소를 적어 두고, 정한 응답을 돌려준다 */
function fakeGraph(opt: { folder?: unknown; folderErr?: number; kids?: unknown[]; kidsErr?: number; }): {
  calls: string[];
  g: never;
} {
  const calls: string[] = [];
  const fail = (status: number): Error => Object.assign(new Error(`${status}`), { status });
  const g = {
    getItemByPath: async (d: string, p: string) => {
      calls.push(`GET path ${p}`);
      if (opt.folderErr) throw fail(opt.folderErr);
      return opt.folder;
    },
    call: async (m: string, u: string) => {
      calls.push(`${m} ${u}`);
      if (/\/children/.test(u)) {
        if (opt.kidsErr) throw fail(opt.kidsErr);
        return { value: opt.kids || [] };
      }
      if (/\/content$/.test(u)) return TINY;
      throw fail(404);
    }
  } as never;
  return { calls, g };
}

describe('사진 목록 읽기', () => {
  it('학년도 폴더가 없으면(404) 빈 목록', async () => {
    const f = fakeGraph({ folder: undefined });
    expect(await loadPhotoIndex(f.g, 'D', 2026)).toEqual({});
  });
  it('권한이 없으면(403) 빈 목록, 오류를 내지 않고 다시 묻지 않는다', async () => {
    const f = fakeGraph({ folderErr: 403 });
    expect(await loadPhotoIndex(f.g, 'D', 2026)).toEqual({});
    expect(await loadPhotoIndex(f.g, 'D', 2026)).toEqual({});
    expect(f.calls.length).toBe(1);
  });
  it('빈 폴더면 목록을 읽지 않고 빈 목록', async () => {
    const f = fakeGraph({ folder: { id: 'F', name: '2026', folder: { childCount: 0 } } });
    expect(await loadPhotoIndex(f.g, 'D', 2026)).toEqual({});
    expect(f.calls.some((c) => /children/.test(c))).toBe(false);
  });
  it('목록은 세션에 한 번만 읽고 학번으로 찾는다', async () => {
    const f = fakeGraph({ folder: { id: 'F', name: '2026', folder: { childCount: 3 } }, kids: [file('a', '10101.jpg'), file('b', '10102.png'), file('c', '안내.txt')] });
    const a = await loadPhotoIndex(f.g, 'D', 2026);
    const b = await loadPhotoIndex(f.g, 'D', 2026);
    expect(Object.keys(a).sort()).toEqual(['10101', '10102']);
    expect(b).toBe(a);
    expect(f.calls.filter((c) => /children/.test(c)).length).toBe(1);
    expect(f.calls[0]).toBe(`GET path ${APP_ROOT_FOLDER}/02. 학생 사진/2026`);
    // 미리 보기 주소도 목록과 함께 한 번에
    expect(f.calls[1]).toMatch(/\/drives\/D\/items\/F\/children\?.*\$expand=thumbnails/);
  });
  it('일시 오류(503)는 빈 목록이지만 기억하지 않아 다음에 다시 읽는다', async () => {
    const f = fakeGraph({ folder: { id: 'F', name: '2026', folder: { childCount: 1 } }, kidsErr: 503 });
    expect(await loadPhotoIndex(f.g, 'D', 2026)).toEqual({});
    await new Promise((resolve) => setTimeout(resolve, 5));
    await loadPhotoIndex(f.g, 'D', 2026);
    expect(f.calls.filter((c) => /children/.test(c)).length).toBe(2);
  });
  it('테스트 환경은 (테스트) 폴더만 읽는다', async () => {
    setAppEnv('test');
    const f = fakeGraph({ folder: undefined });
    await loadPhotoIndex(f.g, 'D', 2026);
    expect(f.calls).toEqual([`GET path ${APP_ROOT_FOLDER}/02. 학생 사진(테스트)/2026`]);
  });
});

describe('사진 받기', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });
  const item = { id: 'P1', name: '10101.jpg', type: 'image/jpeg', thumbs: { small: 'https://thumb.example/s', medium: 'https://thumb.example/m' } };
  it('목록과 함께 받은 미리 보기 주소를 읽는다(https만)', () => {
    const idx = mapPhotos([
      { ...file('a', '10101.jpg'), thumbnails: [{ small: { url: 'https://thumb.example/s' }, medium: { url: 'https://thumb.example/m' } }] },
      { ...file('b', '10102.jpg'), thumbnails: [{ small: { url: 'http://thumb.example/s' } }] },
      file('c', '10103.jpg')
    ]);
    expect(idx['10101'].thumbs).toEqual({ small: 'https://thumb.example/s', medium: 'https://thumb.example/m' });
    expect(idx['10102'].thumbs).toBeUndefined();
    expect(idx['10103'].thumbs).toBeUndefined();
  });
  it('표·카드는 미리 보기(작은 사진), 같은 사진은 한 번만 받는다', async () => {
    const got: string[] = [];
    global.fetch = (async (u: string) => {
      got.push(u);
      return { ok: true, blob: async () => new Blob([TINY], { type: 'image/jpeg' }) };
    }) as never;
    const f = fakeGraph({});
    const a = await loadThumb(f.g, 'D', item, 'small');
    const b = await loadThumb(f.g, 'D', item, 'small');
    const c = await loadThumb(f.g, 'D', item, 'medium');
    expect(a && a.size).toBe(4);
    expect(b).toBe(a);
    expect(c && c.size).toBe(4);
    expect(got).toEqual(['https://thumb.example/s', 'https://thumb.example/m']);
    expect(f.calls).toEqual([]);
  });
  it('미리 보기가 없거나 받지 못하면 원본으로 대신한다', async () => {
    global.fetch = (async () => {
      throw new Error('net');
    }) as never;
    const f = fakeGraph({});
    const a = await loadThumb(f.g, 'D', item, 'medium');
    expect(a && a.size).toBe(4);
    const b = await loadThumb(f.g, 'D', { id: 'P3', name: '10103.jpg', type: 'image/jpeg' }, 'small');
    expect(b && b.size).toBe(4);
    expect(f.calls).toEqual(['GET /drives/D/items/P1/content', 'GET /drives/D/items/P3/content']);
  });
  it('크게 볼 때만 원본을 받는다(형식은 파일 확장자대로)', async () => {
    const f = fakeGraph({});
    const b = await loadFull(f.g, 'D', { id: 'P2', name: '10102.png', type: 'image/png' });
    expect(b.type).toBe('image/png');
    expect(f.calls).toEqual(['GET /drives/D/items/P2/content']);
  });
  it('읽기만 한다(GET 말고 부르는 것이 없음: 테스트 환경 쓰기 막기와 상관없음)', async () => {
    const f = fakeGraph({ folder: { id: 'F', name: '2026', folder: { childCount: 1 } }, kids: [file('a', '10101.jpg')] });
    const idx = await loadPhotoIndex(f.g, 'D', 2026);
    // 미리 보기 주소가 없는 사진: 원본을 Graph로 읽는다
    await loadThumb(f.g, 'D', idx['10101'], 'small');
    await loadFull(f.g, 'D', idx['10101']);
    expect(f.calls.every((c) => c.indexOf('GET ') === 0)).toBe(true);
  });
});

/** 저장소 안 .ts 파일의 상대 import를 따라가 닿는 파일 모두 */
function reachable(entries: string[]): string[] {
  const seen: string[] = [];
  const queue = entries.slice();
  while (queue.length) {
    const f = queue.shift()!;
    if (seen.indexOf(f) >= 0 || !fs.existsSync(f)) continue;
    seen.push(f);
    const text: string = fs.readFileSync(f, 'utf8');
    const re = /(?:from|import|require\()\s*['"](\.{1,2}\/[^'"]+)['"]/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(text))) {
      const base = path.resolve(path.dirname(f), m[1]);
      [`${base}.ts`, `${base}.tsx`, path.join(base, 'index.ts')].forEach((c) => {
        if (fs.existsSync(c)) queue.push(c);
      });
    }
  }
  return seen;
}

describe('사진은 API(피클)·키·MCP에 열지 않는다', () => {
  const apiDir = path.join(ROOT, 'api/src');
  const apiFiles: string[] = fs.readdirSync(apiDir).filter((n: string) => /\.ts$/.test(n)).map((n: string) => path.join(apiDir, n));
  it('api/src 글에 사진 모듈·폴더 이름이 없다', () => {
    expect(apiFiles.length).toBeGreaterThan(5);
    const bad = apiFiles.filter((f) => /studentPhotos|StudentPhoto|학생 사진|thumbnails/i.test(fs.readFileSync(f, 'utf8')));
    expect(bad).toEqual([]);
  });
  it('API가 쓰는 서비스를 끝까지 따라가도 사진 모듈에 닿지 않는다', () => {
    const all = reachable(apiFiles).map((f) => path.relative(ROOT, f).replace(/\\/g, '/'));
    // 앱 서비스를 실제로 따라갔는지(config.ts는 API도 씀)
    expect(all.some((f) => /services\/config\.ts$/.test(f))).toBe(true);
    expect(all.filter((f) => /studentPhotos|StudentPhoto/.test(f))).toEqual([]);
    // 사진 폴더 이름은 사진 모듈에만 있다(API가 읽는 서비스에는 없음)
    const named = all.filter((f) => fs.readFileSync(path.join(ROOT, f), 'utf8').indexOf(PHOTO_FOLDER) >= 0);
    expect(named).toEqual([]);
  });
});

describe('새 학년도 체크리스트·인수인계', () => {
  const ids = YEAR_STEPS.map((s) => s.id);
  const step = YEAR_STEPS.find((s) => s.id === 'studentPhotos')!;
  it('학생 사진 항목이 학생 명단 바꾸기 바로 뒤에 있고 해당 없음을 고를 수 있다', () => {
    expect(step).toBeDefined();
    expect(ids.indexOf('studentPhotos')).toBe(ids.indexOf('rosterStudents') + 1);
    expect(step.optional).toBe(true);
  });
  it('폴더·파일 이름·권한·쓰지 않을 때를 말한다(줄표 없음)', () => {
    const all = [step.title, step.what, step.where, step.when || '', step.perms || '', ...(step.cautions || [])].join('\n');
    expect(all).toContain("'02. 학생 사진'");
    expect(all).toContain('10101.jpg');
    expect(all).toContain("선생님 그룹(지금은 '01. 교직원 라이선스')");
    expect(all).toContain('M365 간편 관리센터 담당자');
    expect(all).toContain('비워 두면');
    expect(all).not.toMatch(/ [-–—] /);
  });
});
