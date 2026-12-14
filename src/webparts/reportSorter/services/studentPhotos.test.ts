/**
 * 학생 사진 보기(읽기 전용). 사진 파일은 만들지 않고, 시험에는 몇 바이트짜리 지어낸 배열만 쓴다.
 * 학번·이름은 모두 지어낸 값이다.
 */
import {
  PHOTO_FOLDER,
  PHOTO_LIST_TTL,
  PHOTO_REFRESH_GAP,
  askPhotoListRefresh,
  classPhotoColumn,
  clearPhotoCache,
  onPhotoListStale,
  ownedBlob,
  photoColumnFor,
  photoFor,
  photoListExpired,
  photoRowOk,
  rosterCheckOf,
  thumbCacheSize,
  loadFull,
  loadPhotoIndex,
  loadThumb,
  mapPhotos,
  photoFolderName,
  photoIdOf,
  photoKeyOf,
  photoNameKey,
  photoOf,
  photoSetOf,
  photoYearOf,
  photoYearPath,
  msAccountMatchesRows,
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

const D26 = { driveId: 'D', year: 2026 };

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
  it('학년도를 짐작만 할 수 있으면(기록·수강 학년도 칸 없는 3·4월) 사진을 쓰지 않는다', () => {
    expect(photoYearOf({ settings: {} }, new Date(2027, 2, 5))).toBeUndefined();
    expect(photoYearOf({ settings: {} }, new Date(2027, 3, 20))).toBeUndefined();
    // 기록이 있으면 짐작이 아니다
    const settings = { newYear: { history: [{ year: 2027, parts: ['학생 명단'], status: 'done', at: '2027-02-20' }] } } as never;
    expect(photoYearOf({ settings }, new Date(2027, 2, 5))).toBe(2027);
  });
});

describe('학번·이름이 학생 시트와 같을 때만 사진', () => {
  const roster = [
    { grade: 1, cls: 1, num: 1, name: '가나다' },
    { grade: 1, cls: 1, num: 2, name: '라 마바' },
    { grade: 1, cls: 1, num: 3, name: '사아자' },
    { grade: 1, cls: 1, num: 3, name: '차카타' }
  ];
  const ok = rosterCheckOf(roster);
  const idx = mapPhotos([file('a', '10101.jpg'), file('b', '10102.jpg'), file('c', '10103.jpg'), file('d', '10104.jpg')]);
  it('학번과 이름이 모두 같으면 사진(띄어쓰기 무시)', () => {
    expect(photoFor(idx, ok, '10101', '가나다')).toBe(idx['10101']);
    expect(photoFor(idx, ok, '10102', '라마바')).toBe(idx['10102']);
  });
  it('수강 시트 학번이 다른 학년도라 이름이 다르면 사진 없음(다른 학생 사진이 붙지 않음)', () => {
    expect(photoFor(idx, ok, '10101', '하파타')).toBeUndefined();
  });
  it('학생 시트에 없는 학번, 같은 학번에 이름이 둘인 줄은 사진 없음', () => {
    expect(photoFor(idx, ok, '10104', '가나다')).toBeUndefined();
    expect(photoFor(idx, ok, '10103', '사아자')).toBeUndefined();
    expect(photoFor(idx, rosterCheckOf(undefined), '10101', '가나다')).toBeUndefined();
  });
  it('수업 명단 사진 칸도 학번·이름이 맞는 학생만 센다', () => {
    expect(photoColumnFor(idx, ok, [{ id: '10101', name: '하파타' }, { id: '10104', name: '가나다' }])).toBe(false);
    expect(photoColumnFor(idx, ok, [{ id: '10101', name: '하파타' }, { id: '10102', name: '라마바' }])).toBe(true);
    expect(photoColumnFor(undefined, ok, [{ id: '10101', name: '가나다' }])).toBe(false);
  });
});

describe('우리 반 사진 칸', () => {
  const roster = [
    { grade: 1, cls: 1, num: 1, name: '가나다' },
    { grade: 1, cls: 1, num: 2, name: '라마바' }
  ];
  const ok = rosterCheckOf(roster);
  const idx = mapPhotos([file('a', '10101.jpg'), file('b', '10102.jpg')]);
  it('이름 다른 상세 줄·학생 명단에 없는 줄은 사진을 붙이지 않는다', () => {
    expect(photoRowOk({})).toBe(true);
    expect(photoRowOk({ staleOf: '가나다' })).toBe(false);
    expect(photoRowOk({ noRoster: true })).toBe(false);
  });
  it('사진 칸 여부에서 그런 줄은 빼고 센다', () => {
    // 상세 줄이 학번은 같아도 칸을 만들지 않는다
    expect(classPhotoColumn(idx, ok, [{ id: '10101', name: '가나다', staleOf: '가나다', noRoster: true }, { id: '10103', name: '사아자', noRoster: true }])).toBe(false);
    expect(classPhotoColumn(idx, ok, [{ id: '10101', name: '가나다' }])).toBe(true);
  });
  it('검색으로 줄인 목록이 아니라 반 전체로 정한다', () => {
    const all = [
      { id: '10101', name: '가나다' },
      { id: '10109', name: '없는학생', noRoster: true }
    ];
    const searched = all.filter((s) => s.name.indexOf('없는') >= 0);
    expect(classPhotoColumn(idx, ok, searched)).toBe(false);
    expect(classPhotoColumn(idx, ok, all)).toBe(true);
    const src: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/MyClassView.tsx'), 'utf8');
    expect(src).toContain('classPhotoColumn(photo.set.index, photo.ok, ctx.allStudents)');
    expect(src).toContain('off={!photoRowOk(s)}');
  });
});

describe('학생을 바꾸면 앞 학생 사진이 보이지 않는다', () => {
  const blob = new Blob([TINY], { type: 'image/jpeg' });
  it('받은 사진은 주인 학번이 지금 학생과 같을 때만 보인다', () => {
    expect(ownedBlob({ owner: 'P1', blob }, 'P1')).toBe(blob);
    expect(ownedBlob({ owner: 'P1', blob }, 'P2')).toBeUndefined();
    expect(ownedBlob(undefined, 'P1')).toBeUndefined();
  });
  it('카드·사진 단추를 학생마다 새로 만들고, 주소는 같은 그리기에서 만든다', () => {
    const look: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/LookupView.tsx'), 'utf8');
    const photo: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/StudentPhoto.tsx'), 'utf8');
    expect(look).toContain('<StudentCard key={sel.id}');
    expect(photo.match(/<PhotoThumb key=\{item\.id\}/g)!.length).toBe(2);
    expect(photo).toContain('ownedBlob(held, item.id)');
    expect(photo).toMatch(/useMemo\(\(\) => \(blob \? URL\.createObjectURL\(blob\)/);
    expect(photo).toContain('URL.revokeObjectURL(url)');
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
      // 음수는 상태 코드가 없는 네트워크 오류
      if (opt.folderErr) throw opt.folderErr < 0 ? new TypeError('Failed to fetch') : fail(opt.folderErr);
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

describe('미리 보기 주소 기한과 목록 다시 읽기', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });
  const kids = (u: string): unknown[] => [{ ...file('a', '10101.jpg'), thumbnails: [{ small: { url: `https://thumb.example/${u}` } }] }];
  it('기억 시간이 지나면 목록을 다시 읽는다', async () => {
    const f = fakeGraph({ folder: { id: 'F', name: '2026', folder: { childCount: 1 } }, kids: kids('s') });
    const t0 = 1000000;
    await loadPhotoIndex(f.g, 'D', 2026, t0);
    expect(photoListExpired('D', 2026, t0 + 1000)).toBe(false);
    await loadPhotoIndex(f.g, 'D', 2026, t0 + 1000);
    expect(photoListExpired('D', 2026, t0 + PHOTO_LIST_TTL)).toBe(true);
    await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL);
    expect(f.calls.filter((c) => /children/.test(c)).length).toBe(2);
  });
  it('미리 보기 주소가 실패하면 원본을 받지 않고 목록을 한 번만 다시 읽게 한다', async () => {
    const f = fakeGraph({ folder: { id: 'F', name: '2026', folder: { childCount: 1 } }, kids: kids('old') });
    const idx = await loadPhotoIndex(f.g, 'D', 2026, Date.now() - PHOTO_REFRESH_GAP - 1);
    const heard: string[] = [];
    const off = onPhotoListStale((d) => heard.push(d));
    global.fetch = (async () => ({ ok: false, status: 403, blob: async () => new Blob([]) })) as never;
    const item2 = { ...idx['10101'], id: 'b2' };
    expect(await loadThumb(f.g, D26, idx['10101'], 'small')).toBeUndefined();
    expect(await loadThumb(f.g, D26, item2, 'small')).toBeUndefined();
    off();
    expect(heard).toEqual(['D']);
    expect(f.calls.some((c) => /\/content$/.test(c))).toBe(false);
    expect(thumbCacheSize()).toBe(0);
    expect(photoListExpired('D', 2026)).toBe(true);
    expect(askPhotoListRefresh('D', 2026)).toBe('pending');
  });
  it('방금 읽은 목록이면 원본으로 대신하고, 원본은 작은 사진 기억에 남기지 않는다', async () => {
    const f = fakeGraph({ folder: { id: 'F', name: '2026', folder: { childCount: 1 } }, kids: kids('new') });
    const idx = await loadPhotoIndex(f.g, 'D', 2026);
    global.fetch = (async () => ({ ok: false, status: 403, blob: async () => new Blob([]) })) as never;
    const b = await loadThumb(f.g, D26, idx['10101'], 'small');
    expect(b && b.size).toBe(4);
    expect(f.calls.filter((c) => /\/content$/.test(c)).length).toBe(1);
    expect(thumbCacheSize()).toBe(0);
    expect(askPhotoListRefresh('D', 2026)).toBe('no');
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
    const a = await loadThumb(f.g, D26, item, 'small');
    const b = await loadThumb(f.g, D26, item, 'small');
    const c = await loadThumb(f.g, D26, item, 'medium');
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
    const a = await loadThumb(f.g, D26, item, 'medium');
    expect(a && a.size).toBe(4);
    const b = await loadThumb(f.g, D26, { id: 'P3', name: '10103.jpg', type: 'image/jpeg' }, 'small');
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
    await loadThumb(f.g, D26, idx['10101'], 'small');
    await loadFull(f.g, 'D', idx['10101']);
    expect(f.calls.every((c) => c.indexOf('GET ') === 0)).toBe(true);
  });
});

describe('사진 2회차 Q1: 다시 읽다가 일시 오류가 나면 앞 목록을 그대로', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });
  const folder = { id: 'F', name: '2026', folder: { childCount: 2 } };
  const kids = [file('a', '10101.jpg'), file('b', '10102.jpg')];
  const t0 = 5000000;
  [503, 500, 429, 401, -1].forEach((code) => {
    it(`${code < 0 ? '네트워크 오류' : code}: 같은 학년도 앞 사진 자료를 지우지 않는다`, async () => {
      const opt: { folder?: unknown; folderErr?: number; kids?: unknown[] } = { folder, kids };
      const f = fakeGraph(opt);
      const a = await loadPhotoIndex(f.g, 'D', 2026, t0);
      opt.folderErr = code;
      const b = await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL);
      expect(Object.keys(b).sort()).toEqual(['10101', '10102']);
      expect(b).toBe(a);
      expect(photoSetOf('D', 2026, b)).toBeDefined();
      // 실패한 뒤 GAP 안에는 다시 묻지 않고(요청 폭주 없음), GAP이 지나면 다시 읽는다
      const n = f.calls.length;
      expect(await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL + 1000)).toBe(a);
      expect(f.calls.length).toBe(n);
      expect(photoListExpired('D', 2026, t0 + PHOTO_LIST_TTL + 1000)).toBe(false);
      expect(photoListExpired('D', 2026, t0 + PHOTO_LIST_TTL + PHOTO_REFRESH_GAP)).toBe(true);
      // 실패 직후에는 미리 보기 실패로 다시 읽게 하지 않는다(원본으로 대신)
      expect(askPhotoListRefresh('D', 2026, t0 + PHOTO_LIST_TTL + 1000)).toBe('no');
      // 나아지면 새 목록
      delete opt.folderErr;
      opt.kids = [file('a', '10101.jpg')];
      const c = await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL + PHOTO_REFRESH_GAP);
      expect(Object.keys(c)).toEqual(['10101']);
    });
  });
  it('목록 줄 읽기(children)의 일시 오류도 앞 목록을 쓴다', async () => {
    const opt: { folder?: unknown; kids?: unknown[]; kidsErr?: number } = { folder, kids };
    const f = fakeGraph(opt);
    const a = await loadPhotoIndex(f.g, 'D', 2026, t0);
    opt.kidsErr = 503;
    expect(await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL)).toBe(a);
  });
  it('일시 오류 때는 받아 둔 작은 사진도 그대로 두고, 새로 읽으면 잊는다', async () => {
    global.fetch = (async () => ({ ok: true, blob: async () => new Blob([TINY], { type: 'image/jpeg' }) })) as never;
    const withThumb = [{ ...file('a', '10101.jpg'), thumbnails: [{ small: { url: 'https://thumb.example/s' } }] }];
    const opt: { folder?: unknown; folderErr?: number; kids?: unknown[] } = { folder, kids: withThumb };
    const f = fakeGraph(opt);
    const a = await loadPhotoIndex(f.g, 'D', 2026, t0);
    await loadThumb(f.g, D26, a['10101'], 'small');
    expect(thumbCacheSize()).toBe(1);
    opt.folderErr = 503;
    await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL);
    expect(thumbCacheSize()).toBe(1);
    delete opt.folderErr;
    await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL + PHOTO_REFRESH_GAP);
    expect(thumbCacheSize()).toBe(0);
  });
  it('404·403·빈 폴더는 앞 목록을 지운다(403은 다시 묻지 않음)', async () => {
    for (const end of [{ folderErr: 404 }, { folderErr: 403 }, { folder: undefined }, { folder: { id: 'F', name: '2026', folder: { childCount: 0 } } }]) {
      clearPhotoCache();
      const opt: { folder?: unknown; folderErr?: number; kids?: unknown[] } = { folder, kids };
      const f = fakeGraph(opt);
      await loadPhotoIndex(f.g, 'D', 2026, t0);
      Object.assign(opt, end);
      const b = await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL);
      expect(b).toEqual({});
      expect(photoSetOf('D', 2026, b)).toBeUndefined();
      const n = f.calls.length;
      expect(await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL + 1000)).toEqual({});
      expect(f.calls.length).toBe(n);
    }
  });
  it('다른 학년도 앞 목록은 쓰지 않는다(학년도마다 따로)', async () => {
    const opt: { folder?: unknown; folderErr?: number; kids?: unknown[] } = { folder, kids };
    const f = fakeGraph(opt);
    await loadPhotoIndex(f.g, 'D', 2026, t0);
    opt.folderErr = 503;
    expect(await loadPhotoIndex(f.g, 'D', 2027, t0)).toEqual({});
  });
});

describe('사진 2회차 Q2: 미리 보기 실패로 다시 읽기는 그 학년도만', () => {
  const folder = { id: 'F', name: '2026', folder: { childCount: 1 } };
  const t = 9000000;
  it('다른 학년도 목록에는 표시하지 않고, 다시 읽은 뒤에는 다시 물을 수 있다', async () => {
    const f = fakeGraph({ folder, kids: [file('a', '10101.jpg')] });
    await loadPhotoIndex(f.g, 'D', 2025, t);
    await loadPhotoIndex(f.g, 'D', 2026, t);
    const heard: string[] = [];
    const off = onPhotoListStale((d, y) => heard.push(`${d}|${y}`));
    expect(askPhotoListRefresh('D', 2026, t + PHOTO_REFRESH_GAP)).toBe('refresh');
    expect(heard).toEqual(['D|2026']);
    expect(photoListExpired('D', 2026, t + PHOTO_REFRESH_GAP)).toBe(true);
    expect(photoListExpired('D', 2025, t + PHOTO_REFRESH_GAP)).toBe(false);
    expect(askPhotoListRefresh('D', 2026, t + PHOTO_REFRESH_GAP + 1)).toBe('pending');
    // 2026만 다시 읽음: 2025는 'pending'에 묶이지 않는다
    await loadPhotoIndex(f.g, 'D', 2026, t + PHOTO_REFRESH_GAP + 2);
    expect(askPhotoListRefresh('D', 2026, t + PHOTO_REFRESH_GAP + 3)).toBe('no');
    expect(askPhotoListRefresh('D', 2026, t + 3 * PHOTO_REFRESH_GAP)).toBe('refresh');
    expect(askPhotoListRefresh('D', 2025, t + 3 * PHOTO_REFRESH_GAP)).toBe('refresh');
    off();
  });
  it('다시 읽기로 하고 GAP이 지나도록 아무도 읽지 않으면 기다리지 않는다(원본으로 대신)', async () => {
    const f = fakeGraph({ folder, kids: [file('a', '10101.jpg')] });
    await loadPhotoIndex(f.g, 'D', 2026, t);
    expect(askPhotoListRefresh('D', 2026, t + PHOTO_REFRESH_GAP)).toBe('refresh');
    expect(askPhotoListRefresh('D', 2026, t + 2 * PHOTO_REFRESH_GAP - 1)).toBe('pending');
    expect(askPhotoListRefresh('D', 2026, t + 2 * PHOTO_REFRESH_GAP)).toBe('no');
  });
  it('화면은 그 학년도 알림만 받아 다시 읽는다', () => {
    const src: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/StudentPhoto.tsx'), 'utf8');
    expect(src).toContain('if (d === driveId && y === year)');
    expect(src).toContain('loadThumb(graph, { driveId: photos.driveId, year: photos.year }, item, size)');
  });
});

describe('사진 2회차 Q3: 학번_이름.jpg', () => {
  it('학번_이름 파일 이름을 읽는다(jpg·jpeg·png, 대소문자·띄어쓰기 상관없음)', () => {
    expect(photoKeyOf('10105_가나다.jpg')).toBe('10105_가나다');
    expect(photoKeyOf(' 10105_가 나다.JPEG ')).toBe('10105_가나다');
    expect(photoKeyOf('10105_가나다.Png')).toBe('10105_가나다');
    expect(photoKeyOf('10105.jpg')).toBe('10105');
    ['10105_.jpg', '10105_ .jpg', '10105_가나다.gif', '1010_가나다.jpg', '10105-가나다.jpg', '가나다_10105.jpg'].forEach((n) => expect(photoKeyOf(n)).toBeUndefined());
    // 자모가 풀린 이름(일부 기기에서 올린 파일)도 같은 이름으로 본다
    expect(photoKeyOf(`10105_${'가나다'.normalize('NFD')}.jpg`)).toBe('10105_가나다');
    expect(photoNameKey('가 나다')).toBe(photoNameKey('가나다'.normalize('NFD')));
  });
  const roster = [
    { grade: 1, cls: 1, num: 5, name: '마바사' },
    { grade: 1, cls: 1, num: 6, name: '아자차' },
    { grade: 1, cls: 1, num: 7, name: '카 타파' }
  ];
  const ok = rosterCheckOf(roster);
  it('이름이 학생 시트와 같을 때만 보인다', () => {
    const idx = mapPhotos([file('a', '10105_가나다.jpg'), file('b', '10106_아자차.jpg'), file('c', '10107_카타파.png')]);
    // 전출한 학생 사진(이름 다름): 같은 학번 전입생에게 붙지 않는다
    expect(photoFor(idx, ok, '10105', '마바사')).toBeUndefined();
    expect(photoFor(idx, ok, '10106', '아자차')).toBe(idx['10106_아자차']);
    expect(photoFor(idx, ok, '10107', '카타 파')).toBe(idx['10107_카타파']);
    expect(photoColumnFor(idx, ok, [{ id: '10105', name: '마바사' }])).toBe(false);
    expect(photoColumnFor(idx, ok, [{ id: '10106', name: '아자차' }])).toBe(true);
    // 학생 시트와 이름이 다르면(수강 시트 학년도 어긋남) 이름 붙은 파일도 쓰지 않는다
    expect(photoFor(idx, ok, '10106', '가나다')).toBeUndefined();
  });
  it('이름이 맞는 학번_이름 파일을 학번 파일보다 먼저 쓴다(순서와 상관없이)', () => {
    const a = mapPhotos([file('old', '10105.jpg'), file('new', '10105_마바사.jpg')]);
    const b = mapPhotos([file('new', '10105_마바사.jpg'), file('old', '10105.jpg')]);
    expect(photoFor(a, ok, '10105', '마바사')!.id).toBe('new');
    expect(photoFor(b, ok, '10105', '마바사')!.id).toBe('new');
    // 학번 파일만 있으면 지금처럼 쓴다(사용자 규칙)
    expect(photoFor(mapPhotos([file('p', '10106.jpg')]), ok, '10106', '아자차')!.id).toBe('p');
    // 이름이 다른 학번_이름 파일과 학번 파일이 같이 있으면 사진 없음(사진 3회차 R1: 떠난 학생의 학번 파일일 수 있다)
    expect(photoFor(mapPhotos([file('x', '10106_가나다.jpg'), file('p', '10106.jpg')]), ok, '10106', '아자차')).toBeUndefined();
  });
  it('같은 학번_이름 파일이 둘이면 .jpg, .jpeg, .png 순', () => {
    const idx = mapPhotos([file('p', '10106_아자차.png'), file('j', '10106_아자 차.JPG')]);
    expect(photoFor(idx, ok, '10106', '아자차')!.id).toBe('j');
  });
  it('체크리스트(학생 사진·학적변동)와 관리 안내가 학번_이름 이름과 전출·전입 때 할 일을 말한다(줄표 없음)', () => {
    const photo = YEAR_STEPS.find((x) => x.id === 'studentPhotos')!;
    const mid = YEAR_STEPS.find((x) => x.id === 'enrollAccounts')!;
    const text = (x: typeof photo): string => [x.title, x.what, x.where, x.when || '', x.perms || '', ...(x.cautions || [])].join('\n');
    expect(text(photo)).toContain("'{학번}_{이름}.jpg'");
    const todo = "전출생 사진은 바로 지우고, 반·학번이 바뀐 학생 사진은 새 학번으로 이름을 바꾸고, 전입생 사진은 '학번_이름.jpg'로 새로 올립니다.";
    expect(text(photo)).toContain(todo);
    expect(text(mid)).toContain("'학번_이름.jpg'");
    expect(text(mid)).toContain(todo);
    [text(photo), text(mid)].forEach((t) => expect(t).not.toMatch(/전출·전입하거나|바로 지우거나/));
    [text(photo), text(mid)].forEach((t) => expect(t).not.toMatch(/ [-–—] /));
    const guide: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/AdminGuide.tsx'), 'utf8');
    expect(guide).toContain('&apos;학번_이름.jpg&apos;로 올리기를 권합니다');
    expect(guide).toContain(todo.replace(/'/g, '&apos;'));
    expect(guide).not.toContain('바로 지우거나');
    // 사진 6회차 U2: 개명한 학생은 사진 파일 이름도 바꾼다(체크리스트 학적변동과 관리 안내가 같은 말)
    const rename = '학생이 개명하면 학생 시트 이름이 바뀔 때 사진 파일 이름도 같은 새 이름으로 바꿉니다.';
    expect(text(mid)).toContain('이름을 붙인 사진은 학생 시트의 이름과 같은 학생에게만 보입니다. ' + rename);
    expect(guide).toContain(todo.replace(/'/g, '&apos;') + ' ' + rename);
    // 사진 7회차: 사진 단계의 학기 중 주의 사항에도 개명 안내
    expect((photo.cautions || []).join(' ')).toContain("이름이 다른 학생에게 보이지 않습니다. " + rename);
  });
});

describe('사진 2회차 Q4: 학년도를 짐작만 하면 사진을 쓰지 않는다', () => {
  const H = (year: number, parts: string[]): unknown => ({ year, parts, status: 'done', at: `${year}-02-20` });
  const settingsOf = (...h: unknown[]): never => ({ newYear: { history: h } }) as never;
  const may = new Date(2027, 4, 10);
  const mar = new Date(2027, 2, 5);
  // 계정 속 학번이 그 줄 학번과 같은 학생 시트 줄(지어낸 주소)
  const ms = (yy: string, n: number = 4): { email: string; grade: number; cls: number; num: number }[] =>
    Array.from({ length: n }, (_, i) => ({ email: `${yy}_1010${i + 1}@example.com`, grade: 1, cls: 1, num: i + 1 }));
  it('5월 뒤 기록·수강 학년도 칸 없이 올해로 짐작만 하면 사진 없음', () => {
    expect(photoYearOf({ settings: {} }, may)).toBeUndefined();
    // 지난 학년도 바꾸기 기록만 있고 수강 학년도 칸이 없음: 학생 시트가 아직 지난해 명단일 수 있다
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단', '수업(수강)'])) }, may)).toBeUndefined();
  });
  it('기록·수강 학년도 칸이 그 학년도를 말하면 그대로', () => {
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])) }, may)).toBe(2027);
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단'])), rosterYear: 2027 }, may)).toBe(2027);
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단'])), rosterYear: 2026 }, may)).toBe(2026);
  });
  it('MS 계정 앞자리가 같으면 짐작이어도 쓰고, 다르면 사진 없음', () => {
    expect(photoYearOf({ settings: {}, students: ms('27') }, may)).toBe(2027);
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단'])), students: ms('27') }, may)).toBe(2027);
    // 3월 짐작(지난 학년도 명단)도 MS 계정 앞자리가 같으면 쓴다
    expect(photoYearOf({ settings: {}, students: ms('26') }, mar)).toBe(2026);
    // 수강 학년도 칸은 2027인데 학생 시트 MS 계정이 26_(계정 속 학번도 줄 학번과 같음): 시트는 2026 명단이라 2026 폴더(사진 5회차 T1)
    expect(photoYearOf({ settings: {}, rosterYear: 2027, students: ms('26') }, may)).toBe(2026);
    // 계정이 갈리면(절반 넘는 앞자리 없음) MS 계정으로 정하지 않는다
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: [...ms('26', 2), ...ms('27', 2)] }, mar)).toBe(2027);
  });
  it('화면은 학생 시트(MS 계정)까지 넘겨 학년도를 정한다', () => {
    const src: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/StudentPhoto.tsx'), 'utf8');
    expect(src).toContain('photoYearOf(data), [data.settings, data.rosterYear, data.students]');
  });
});

describe('사진 2회차 Q5: 학년도 폴더 이름을 바꾸면 사진이 숨는다', () => {
  const kids = [file('a', '10101.jpg')];
  it('이름이 학년도와 똑같은 폴더만 읽는다', async () => {
    const f = fakeGraph({ folder: { id: 'F', name: '2026 쉼', folder: { childCount: 1 } }, kids });
    expect(await loadPhotoIndex(f.g, 'D', 2026)).toEqual({});
    expect(f.calls.some((c) => /children/.test(c))).toBe(false);
    clearPhotoCache();
    const g = fakeGraph({ folder: { id: 'F', name: '2026', folder: { childCount: 1 } }, kids });
    expect(Object.keys(await loadPhotoIndex(g.g, 'D', 2026))).toEqual(['10101']);
    // 경로로 찾는다(폴더 목록을 훑어 비슷한 이름을 고르지 않음)
    expect(g.calls[0]).toBe(`GET path ${APP_ROOT_FOLDER}/02. 학생 사진/2026`);
  });
  it('이름을 바꾸면(경로 404) 기억 시간이 지난 뒤 사진이 사라지고, 되돌리면 다시 보인다', async () => {
    const t0 = 7000000;
    const opt: { folder?: unknown; kids?: unknown[] } = { folder: { id: 'F', name: '2026', folder: { childCount: 1 } }, kids };
    const f = fakeGraph(opt);
    expect(photoSetOf('D', 2026, await loadPhotoIndex(f.g, 'D', 2026, t0))).toBeDefined();
    opt.folder = undefined;
    expect(photoSetOf('D', 2026, await loadPhotoIndex(f.g, 'D', 2026, t0 + PHOTO_LIST_TTL))).toBeUndefined();
    opt.folder = { id: 'F', name: '2026', folder: { childCount: 1 } };
    expect(photoSetOf('D', 2026, await loadPhotoIndex(f.g, 'D', 2026, t0 + 2 * PHOTO_LIST_TTL))).toBeDefined();
    expect(PHOTO_LIST_TTL).toBe(10 * 60000);
  });
  it('관리 안내도 폴더 이름 바꾸기로 말한다', () => {
    const guide: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/AdminGuide.tsx'), 'utf8');
    expect(guide).toContain('2027 → 2027 쉼');
    expect(guide).toContain('10분쯤 뒤 사진이 보이지 않고, 이름을 되돌리면 다시 보입니다');
    expect(guide).not.toContain('폴더를 비워 두면');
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
    expect(all).toContain('2027 → 2027 쉼');
    expect(all).toContain('10분쯤 뒤');
    expect(all).not.toContain('비워 두면');
    expect(all).not.toMatch(/ [-–—] /);
  });
});

describe('사진 3회차 R1: 학번_이름 파일이 있는 학번은 학번.jpg로 돌아가지 않는다', () => {
  const ok = rosterCheckOf([
    { grade: 2, cls: 3, num: 4, name: '새학생' },
    { grade: 2, cls: 3, num: 5, name: '하나둘' }
  ]);
  it('이름이 다른 학번_이름 파일만 있으면 학번.jpg가 있어도 사진 없음(순서·확장자와 상관없이)', () => {
    const orders = [
      [file('old', '20304_떠난학생.jpg'), file('plain', '20304.jpg')],
      [file('plain', '20304.jpg'), file('old', '20304_떠난학생.png')],
      [file('plain', '20304.png'), file('old', '20304_떠난 학생.JPEG')]
    ];
    orders.forEach((items) => {
      const idx = mapPhotos(items);
      expect(photoFor(idx, ok, '20304', '새학생')).toBeUndefined();
      expect(photoColumnFor(idx, ok, [{ id: '20304', name: '새학생' }])).toBe(false);
      expect(photoOf(idx, '20304')).toBeUndefined();
    });
  });
  it('이름이 맞는 파일이 있으면 그 파일, 다른 학번의 학번.jpg는 그대로', () => {
    const idx = mapPhotos([file('old', '20304_떠난학생.jpg'), file('plain', '20304.jpg'), file('me', '20304_새 학생.jpg'), file('p5', '20305.jpg')]);
    expect(photoFor(idx, ok, '20304', '새학생')!.id).toBe('me');
    expect(photoFor(idx, ok, '20305', '하나둘')!.id).toBe('p5');
  });
  it('이름을 읽지 못하는 파일(밑줄 뒤 이름 없음, 띄어쓰기·- 로 이음)은 이름 붙은 파일로 세지 않는다', () => {
    const idx = mapPhotos([file('bad1', '20304_.jpg'), file('bad2', '20304 새학생.jpg'), file('bad3', '20304-새학생.jpg'), file('plain', '20304.jpg')]);
    expect(photoFor(idx, ok, '20304', '새학생')!.id).toBe('plain');
  });
  it('체크리스트·관리 안내가 밑줄로 잇는 이름 규칙을 말한다(줄표 없음)', () => {
    const rule = "학번과 이름 사이는 밑줄(_)로 잇습니다(띄어쓰기나 '-'로 이은 파일은 읽지 않음).";
    const photo = YEAR_STEPS.find((x) => x.id === 'studentPhotos')!;
    expect(photo.what).toContain(`(예: 10101_홍길동.jpg 또는 10101.jpg). ${rule}`);
    expect(photo.what).toContain("같은 학번에 '학번_이름.jpg'가 하나라도 있으면 그 학번의 '학번.jpg'는 쓰지 않습니다");
    // 사진 4회차 S2·S3: 띄어쓰기는 이름 속만 상관없고, 이름이 시트와 다르면 빈 칸이니 파일 이름을 고친다
    const fix = '그래서 파일 속 이름이 학생 시트와 다르면(오타·개명) 그 학생은 빈 칸으로 보이니 파일 이름을 고칩니다.';
    expect(photo.what).toContain("(이름 속 띄어쓰기는 상관없음), 같은 학번에 '학번_이름.jpg'가 하나라도 있으면 그 학번의 '학번.jpg'는 쓰지 않습니다. " + fix);
    expect(photo.what).not.toContain('(띄어쓰기는 상관없음)');
    // 사진 5회차 T2: 고치는 말은 what에만 한 번 두고 주의 사항에는 되풀이하지 않는다
    expect((photo.cautions || []).some((c: string) => c.includes("'학번_이름.jpg' 사진은 이름이 다른 학생에게 보이지 않습니다."))).toBe(true);
    expect((photo.cautions || []).some((c: string) => c.includes(fix))).toBe(false);
    expect(photo.what.split(fix).length).toBe(2);
    expect(photo.what).not.toMatch(/ [-–—] /);
    const guide: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/AdminGuide.tsx'), 'utf8');
    expect(guide).toContain(rule.replace(/'/g, '&apos;'));
    expect(guide).not.toContain('먼저 씁니다');
    expect(guide).toContain("(이름 속 띄어쓰기는 상관없음), 같은 학번에 &apos;학번_이름.jpg&apos;가 하나라도 있으면 그 학번의 &apos;학번.jpg&apos;는 쓰지 않습니다. " + fix);
  });
});

describe('사진 3회차 R2·R3: MS 계정 앞자리는 계정 속 학번이 줄 학번과 맞을 때만 믿는다', () => {
  const H = (year: number, parts: string[]): unknown => ({ year, parts, status: 'done', at: `${year}-02-20` });
  const settingsOf = (...h: unknown[]): never => ({ newYear: { history: h } }) as never;
  const mar = new Date(2027, 2, 5);
  const may = new Date(2027, 4, 10);
  const dec = new Date(2026, 11, 14);
  /** 지어낸 학생 시트 줄: 계정 앞자리 yy, 계정 속 학번은 줄 학번에 shift 학년을 더한 것 */
  const rows = (yy: string, n: number, shift: number = 0): { email: string; grade: number; cls: number; num: number }[] =>
    Array.from({ length: n }, (_, i) => ({ email: `${yy}_${1 + shift}01${String(i + 1).padStart(2, '0')}@example.com`, grade: 1, cls: 1, num: i + 1 }));
  it('계정 속 학번이 줄 학번과 절반 넘게 같아야 믿는다', () => {
    expect(msAccountMatchesRows(rows('26', 4))).toBe(true);
    // 명단만 새 학년도로 바꾸고 계정은 지난해 그대로(계정 속 학번이 다름)
    expect(msAccountMatchesRows(rows('26', 4, 1))).toBe(false);
    // 딱 절반은 믿지 않는다
    expect(msAccountMatchesRows([...rows('26', 2), ...rows('26', 4, 1).slice(2)])).toBe(false);
    expect(msAccountMatchesRows([...rows('26', 3), ...rows('26', 4, 1).slice(3)])).toBe(true);
    // 계정이 없는 줄은 세지 않는다
    expect(msAccountMatchesRows([...rows('26', 3), { email: '', grade: 1, cls: 1, num: 9 }, { grade: 1, cls: 1, num: 10 }])).toBe(true);
    // 학번이 없는 줄·빈 시트는 믿지 않는다
    expect(msAccountMatchesRows([{ email: '26_10101@example.com' }])).toBe(false);
    expect(msAccountMatchesRows([])).toBe(false);
  });
  it('손으로 새 학년도 명단으로 바꾸고 계정은 지난해 그대로면 3월 짐작으로 사진을 쓰지 않는다', () => {
    // 기록·수강 학년도 칸 없음, 3월: 학년도는 2026으로 짐작. 계정 앞자리 26이지만 계정 속 학번이 줄 학번과 다름
    expect(photoYearOf({ settings: {}, students: rows('26', 6, 1) }, mar)).toBeUndefined();
    expect(photoYearOf({ settings: {}, students: rows('26', 6, 1) }, may)).toBeUndefined();
  });
  it('믿을 수 있고 짐작한 학년도와 같으면 그 학년도(실제 학교 모양: 3월·12월 모두 2026)', () => {
    expect(photoYearOf({ settings: {}, students: rows('26', 6) }, mar)).toBe(2026);
    expect(photoYearOf({ settings: {}, students: rows('26', 6) }, dec)).toBe(2026);
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단', '수업(수강)'])), rosterYear: 2026, students: rows('26', 6) }, mar)).toBe(2026);
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단', '수업(수강)'])), rosterYear: 2026, students: rows('26', 6) }, dec)).toBe(2026);
  });
  it('믿지 못하는 앞자리는 보지 않고 기록·수강 학년도 칸으로 정한다', () => {
    expect(photoYearOf({ settings: {}, rosterYear: 2027, students: rows('26', 6, 1) }, may)).toBe(2027);
  });
  it('믿지 못하는 앞자리가 그 학년도를 말하면(계정 속 학번만 다름) 명단이 바뀐 것일 수 있어 사진 없음', () => {
    // 수강 학년도 칸·지난 기록은 2026인데 학생 시트는 손으로 새 명단으로 바꿈(계정은 2026년 것 그대로)
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단', '수업(수강)'])), rosterYear: 2026, students: rows('26', 6, 1) }, mar)).toBeUndefined();
    expect(photoYearOf({ settings: {}, rosterYear: 2026, students: rows('26', 6, 1) }, dec)).toBeUndefined();
    // 그 학년도로 바꾼 앱 기록이 있어도 그 뒤 손으로 명단을 바꿨을 수 있어 쓰지 않는다
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단'])), students: rows('26', 6, 1) }, dec)).toBeUndefined();
  });
  it('R3: 앱에서 학생 명단을 그 학년도로 바꾼 기록이 있으면 MS 계정 앞자리가 아직 지난해여도 그 학년도', () => {
    // 계정 주소만 아직 지난해('26_옛학번', 계정 속 학번이 줄 학번과 다름): 앞자리를 믿지 않고 기록 2027을 쓴다
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: rows('26', 6, 1) }, mar)).toBe(2027);
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: rows('26', 6, 1) }, may)).toBe(2027);
    // 사진 5회차 T1: 계정 속 학번이 줄 학번과 맞는 앞자리 26이면 시트는 2026 명단이라 기록 2027을 따르지 않고 2026 폴더를 읽는다
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: rows('26', 6) }, mar)).toBe(2026);
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: rows('26', 6) }, may)).toBe(2026);
    // 계정까지 새 학년도로 바꾼 뒤(앞자리 27, 계정 속 학번이 새 학번)
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: rows('27', 6) }, mar)).toBe(2027);
    // 수강만 바꾼 기록은 학생 명단 기록이 아니다: 믿을 수 있는 앞자리 26대로 2026
    expect(photoYearOf({ settings: settingsOf(H(2026, ['학생 명단']), H(2027, ['수업(수강)'])), rosterYear: 2027, students: rows('26', 6) }, may)).toBe(2026);
    // 믿을 수 있는 앞자리는 명단 학년도보다 뒤여도 그 학년도 폴더를 읽는다
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: rows('28', 6) }, may)).toBe(2028);
  });
  it('S1·T1: 앱에서 2027로 바꾼 뒤 버전 기록으로 2026 명단을 되살리면(계정 속 학번이 줄 학번과 맞음) 2026 폴더를 읽는다', () => {
    // 지어낸 2026 명단: 2학년 줄, 계정도 2026년 것(26_ + 그 줄 학번)
    const restored = Array.from({ length: 6 }, (_, i) => ({ email: `26_201${String(i + 1).padStart(2, '0')}@example.com`, grade: 2, cls: 1, num: i + 1 }));
    expect(msAccountMatchesRows(restored)).toBe(true);
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: restored }, mar)).toBe(2026);
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: restored }, may)).toBe(2026);
    // 수강 학년도 칸까지 2027이어도 같다
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단', '수업(수강)'])), rosterYear: 2027, students: restored }, may)).toBe(2026);
  });
  it('T1: 믿을 수 있는 MS 계정 앞자리가 말하는 학년도를 그대로 쓴다', () => {
    const feb = new Date(2027, 1, 20);
    const mar10 = new Date(2027, 2, 10);
    // 앱 밖에서 명단과 계정을 2027로 바꿈(계정 27_ + 그 줄 학번), 바꾸기 기록 없음
    expect(photoYearOf({ settings: {}, students: rows('27', 6) }, feb)).toBe(2027);
    expect(photoYearOf({ settings: {}, students: rows('27', 6) }, mar10)).toBe(2027);
    // 실제 학교 모양(26_ + 그 줄 학번): 2026년 12월, 2027년 3월, 5월 모두 2026
    expect(photoYearOf({ settings: {}, students: rows('26', 6) }, dec)).toBe(2026);
    expect(photoYearOf({ settings: {}, students: rows('26', 6) }, mar)).toBe(2026);
    expect(photoYearOf({ settings: {}, students: rows('26', 6) }, may)).toBe(2026);
    // 믿지 못하는 앞자리는 그대로: 앱에서 2027로 바꾸고 계정만 지난해(26_옛학번)면 기록 2027
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: rows('26', 6, 1) }, may)).toBe(2027);
    // 기록 없이 믿지 못하는 앞자리면 앞과 같이 사진 없음
    expect(photoYearOf({ settings: {}, students: rows('26', 6, 1) }, mar10)).toBeUndefined();
    expect(photoYearOf({ settings: {}, students: rows('26', 6, 1) }, may)).toBeUndefined();
  });
  it('U1: 가장 많은 앞자리 줄이면서 계정 속 학번이 맞는 줄만 센다', () => {
    // 지어낸 시트 10줄(2학년 1반): 27_새학번 4줄(맞음), 26_같은 학번 2줄(다시 다니는 학생처럼 맞음), 26_옛학번 4줄(다름)
    const acct = (yy: string, id: string, num: number): { email: string; grade: number; cls: number; num: number } => ({ email: `${yy}_${id}@example.com`, grade: 2, cls: 1, num });
    const pad = (v: number): string => String(v).padStart(2, '0');
    const mixed = [
      ...[1, 2, 3, 4].map((i) => acct('27', `201${pad(i)}`, i)),
      ...[5, 6].map((i) => acct('26', `201${pad(i)}`, i)),
      ...[7, 8, 9, 10].map((i) => acct('26', `101${pad(i)}`, i))
    ];
    // 앞자리 26이 6줄로 가장 많지만 26이면서 맞는 줄은 2줄뿐이라 믿지 않는다
    expect(msAccountMatchesRows(mixed)).toBe(false);
    expect(msAccountMatchesRows(mixed, 2026)).toBe(false);
    // 바꾸기 기록 2027이 있으면 2027, 없으면 사진 없음(2026 폴더를 읽지 않는다)
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: mixed }, mar)).toBe(2027);
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: mixed }, may)).toBe(2027);
    expect(photoYearOf({ settings: {}, students: mixed }, mar)).toBeUndefined();
    expect(photoYearOf({ settings: {}, students: mixed }, may)).toBeUndefined();
    // 일부만 바꾼 시트: 27_새학번 6줄(맞음), 26_옛학번 4줄이면 앞자리 27을 믿는다
    const partly = [...[1, 2, 3, 4, 5, 6].map((i) => acct('27', `201${pad(i)}`, i)), ...[7, 8, 9, 10].map((i) => acct('26', `101${pad(i)}`, i))];
    expect(msAccountMatchesRows(partly)).toBe(true);
    expect(photoYearOf({ settings: settingsOf(H(2027, ['학생 명단'])), students: partly }, mar)).toBe(2027);
    expect(photoYearOf({ settings: {}, students: partly }, may)).toBe(2027);
  });
});

describe('사진 3회차 R4: 다시 읽은 목록이 같은 항목이어도 작은 사진을 다시 받아 본다', () => {
  it('목록을 읽을 때마다 사진 자료의 차례가 바뀌고, 사진 단추가 그 차례를 따른다', () => {
    const idx = mapPhotos([file('a', '10101.jpg')]);
    const a = photoSetOf('D', 2026, idx, 1)!;
    const b = photoSetOf('D', 2026, idx, 2)!;
    expect(a.index).toBe(b.index);
    expect(a.ver).not.toBe(b.ver);
    expect(photoSetOf('D', 2026, {}, 3)).toBeUndefined();
    const src: string = fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter/components/StudentPhoto.tsx'), 'utf8');
    expect(src).toContain('photoSetOf(driveId, year, index, ++reads.current)');
    expect(src).toMatch(/\[visible, graph, photos\.driveId, photos\.year, photos\.ver, item, size\]/);
  });
});
