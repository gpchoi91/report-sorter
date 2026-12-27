/**
 * 학생 사진 올리기·새 학년도 옮기기 시험. 사진은 몇 바이트짜리 지어낸 배열, 이름·학번도 모두 지어낸 값이다.
 */
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import JSZip from 'jszip';
import { GraphError } from './graph';
import { setAppEnv } from './env';
import { checkGraphUrl, childPage } from './graphRule.testkit';
import { clearPhotoCache, mapPhotos, onPhotoListStale, photoFor, rosterCheckOf } from './studentPhotos';
import {
  IPhotoChoices,
  IPhotoPick,
  NO_CHOICE,
  NO_RIGHT,
  NO_ROOT,
  photoRootMissing,
  PhotoStudent,
  classInName,
  classOfGroup,
  collectPhotos,
  movePhoto,
  parsePhotoName,
  photoFileName,
  photoJobs,
  planPhotos,
  rosterFind,
  uploadPhotos
} from './photoUpload';
import { CARRY_FILE, ICarryFile, carryPhotos, carryState, carryUnsure, carryWithNote, copyPhotos, decideCarry, loadCarry, planCarry } from './photoCarry';
import { INyStudent, readStudents } from './newYear';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;

/** 파일 이름이 한글 윈도우 방식(CP949)이고 UTF-8 표시가 없는 압축 파일: 한여름(1)·윤겨울(2)·서나래(3) */
const CP949_ZIP = 'UEsDBBQAAAAAAM1imV3u0+MJAwAAAAMAAAANAAAAx9G/qbinKDEpLmpwZ//YQVBLAwQUAAAAAADNYpldVILqkAMAAAADAAAADQAAAMCxsNy/7ygyKS5qcGf/2EJQSwMEFAAAAAAAzWKZXcKy7ecDAAAAAwAAAA0AAAC8rbOqt6EoMykuSlBH/9hDUEsBAhQDFAAAAAAAzWKZXe7T4wkDAAAAAwAAAA0AAAAAAAAAAAAAAIABAAAAAMfRv6m4pygxKS5qcGdQSwECFAMUAAAAAADNYpldVILqkAMAAAADAAAADQAAAAAAAAAAAAAAgAEuAAAAwLGw3L/vKDIpLmpwZ1BLAQIUAxQAAAAAAM1imV3Csu3nAwAAAAMAAAANAAAAAAAAAAAAAACAAVwAAAC8rbOqt6EoMykuSlBHUEsFBgAAAAADAAMAsQAAAIoAAAAAAA==';
const bytes = (b64: string): ArrayBuffer => new Uint8Array(Buffer.from(b64, 'base64')).buffer;
/** 담기만 한(stored) zip. 이름은 준 바이트 그대로 적고 UTF-8 표시를 하지 않는다(JSZip은 UTF-8 이름을 덧붙여 이 모양을 만들지 못함) */
const storedZip = (files: { name: number[]; data: number[] }[]): ArrayBuffer => {
  const le = (n: number, k: number): number[] => Array.from({ length: k }, (_, i) => (n >>> (8 * i)) & 255);
  const body: number[] = [];
  const dir: number[] = [];
  files.forEach((x) => {
    const at = body.length;
    const mid = [...le(0, 2), ...le(0, 2), ...le(0, 4), ...le(0, 4), ...le(x.data.length, 4), ...le(x.data.length, 4), ...le(x.name.length, 2), ...le(0, 2)];
    body.push(...le(0x04034b50, 4), ...le(20, 2), ...mid, ...x.name, ...x.data);
    dir.push(...le(0x02014b50, 4), ...le(20, 2), ...le(20, 2), ...mid, ...le(0, 2), ...le(0, 2), ...le(0, 2), ...le(x.data.length ? 0 : 16, 4), ...le(at, 4), ...x.name);
  });
  return new Uint8Array([...body, ...dir, ...le(0x06054b50, 4), ...le(0, 4), ...le(files.length, 2), ...le(files.length, 2), ...le(dir.length, 4), ...le(body.length, 4), ...le(0, 2)]).buffer;
};
const JPG = new Uint8Array([0xff, 0xd8, 1]).buffer;
const st = (grade: number, cls: number, num: number, name: string, formalName?: string): PhotoStudent => ({ grade, cls, num, name, ...(formalName ? { formalName } : {}) });
const ROSTER: PhotoStudent[] = [
  st(1, 4, 1, '한여름'),
  st(1, 4, 2, '윤겨울'),
  st(1, 4, 3, '서나래'),
  st(1, 4, 5, '문다온'),
  st(1, 3, 5, '강하늘'),
  st(2, 7, 11, '강하늘'),
  st(2, 7, 12, '가상학생', 'MAPLE TESTNAME'),
  st(1, 10, 1, '이바다')
];
const find = rosterFind(ROSTER);
const pick = (path: string): IPhotoPick => {
  const cut = path.lastIndexOf('/');
  return { key: path, name: path.slice(cut + 1), group: cut > 0 ? path.slice(0, cut) : '', data: async () => JPG };
};
const none = (): undefined => undefined;
const plan = (paths: string[], ch: Partial<IPhotoChoices> = {}, have: (s: PhotoStudent) => undefined | { id: string; name: string; type: string } = none): ReturnType<typeof planPhotos> =>
  planPhotos(paths.map(pick), find, have, { ...NO_CHOICE, ...ch });
const ids = (l: { id: string }[]): string[] => l.map((x) => x.id);

afterEach(() => {
  setAppEnv('production');
  clearPhotoCache();
});

describe('사진 파일 이름 읽기', () => {
  it.each([
    ['한여름(5).jpg', { name: '한여름', num: 5 }],
    ['한여름 (05).JPG', { name: '한여름', num: 5 }],
    ['한여름（5）.jpg', { name: '한여름', num: 5 }],
    ['한여름(5번).jpg', { name: '한여름', num: 5 }],
    ['한여름5.jpg', { name: '한여름', num: 5 }],
    ['한여름_5.png', { name: '한여름', num: 5 }],
    ['05한여름.JPG', { name: '한여름', num: 5 }],
    ['13 한여름.jpg', { name: '한여름', num: 13 }],
    ['18허 준.jpg', { name: '허 준', num: 18 }],
    ['27한여름.jpg', { name: '한여름', num: 27 }],
    ['5 한여름.jpg', { name: '한여름', num: 5 }],
    ['05 한여름.jpg', { name: '한여름', num: 5 }],
    ['5번 한여름.jpg', { name: '한여름', num: 5 }],
    ['5번한여름.jpg', { name: '한여름', num: 5 }],
    ['5번_한여름.jpg', { name: '한여름', num: 5 }],
    ['5. 한여름.jpg', { name: '한여름', num: 5 }],
    ['5.한여름.jpg', { name: '한여름', num: 5 }],
    ['05_한여름.jpg', { name: '한여름', num: 5 }],
    ['05-한여름.jpg', { name: '한여름', num: 5 }],
    ['05한여름.jpg', { name: '한여름', num: 5 }],
    ['5) 한여름.jpg', { name: '한여름', num: 5 }],
    ['(5) 한여름.jpg', { name: '한여름', num: 5 }],
    ['(5)한여름.jpg', { name: '한여름', num: 5 }],
    ['[5] 한여름.jpg', { name: '한여름', num: 5 }],
    ['5 한여름 (1).jpg', { name: '한여름', num: 5 }],
    ['5 한여름 - 복사본.jpg', { name: '한여름', num: 5 }],
    ['MAPLE TESTNAME(12).jpg', { name: 'MAPLE TESTNAME', num: 12 }],
    ['12 MAPLE TESTNAME.jpg', { name: 'MAPLE TESTNAME', num: 12 }],
    ['10405_한여름.jpg', { id: '10405', name: '한여름' }],
    ['10405 한여름.jpg', { id: '10405', name: '한여름' }],
    ['10405한여름 (1).jpg', { id: '10405', name: '한여름' }],
    ['한여름_10405.jpg', { id: '10405', name: '한여름' }],
    ['한여름(10405).jpg', { id: '10405', name: '한여름' }],
    ['10405.jpg', { id: '10405' }],
    ['10405 (1).jpg', { id: '10405' }],
    ['5.jpg', { num: 5 }],
    ['5번.jpg', { num: 5 }],
    ['한여름.jpg', { name: '한여름' }]
  ])('%s', (file, want) => {
    expect(parsePhotoName(file)).toEqual(want);
  });
  it('맥에서 풀어 쓴 한글(NFD)도 같은 이름으로 읽는다', () => {
    expect(parsePhotoName('한여름(5).jpg'.normalize('NFD'))).toEqual({ name: '한여름', num: 5 });
  });
});

describe('폴더·압축 파일 이름에서 반 찾기', () => {
  it.each([
    ['104', 1, 4],
    ['104.zip', 1, 4],
    ['110.zip', 1, 10],
    ['1학년 4반', 1, 4],
    ['1학년4반 사진.zip', 1, 4],
    ['1-4', 1, 4],
    ['1_04.zip', 1, 4],
    ['2026학년도 1학년 4반', 1, 4],
    ['사진(104)', 1, 4]
  ])('%s', (name, grade, cls) => {
    expect(classInName(name)).toEqual({ grade, cls });
  });
  it.each(['2026학년도', '2026대진고1학년.zip', '사진모음.zip', '104장', '2026-03-04', '3-4월 사진', '20260304', '100'])('%s은 반이 아니다', (name) => {
    const c = classInName(name);
    expect(c.grade && c.cls).toBeFalsy();
  });
  it('안쪽 폴더부터, 학년과 반이 나뉜 폴더도 잇는다. 명단에 없는 반이면 모르는 것으로', () => {
    const has = find.hasClass;
    expect(classOfGroup('1학년/4반', has)).toEqual({ grade: 1, cls: 4 });
    expect(classOfGroup('1학년 사진.zip/104', has)).toEqual({ grade: 1, cls: 4 });
    expect(classOfGroup('104.zip/사진', has)).toEqual({ grade: 1, cls: 4 });
    expect(classOfGroup('1학년/110.zip', has)).toEqual({ grade: 1, cls: 10 });
    expect(classOfGroup('115.zip', has)).toBeUndefined();
    expect(classOfGroup('4반', has)).toBeUndefined();
    expect(classOfGroup('', has)).toBeUndefined();
  });
});

describe('파일 모으기', () => {
  const f = (path: string, data: ArrayBuffer = JPG): { path: string; data: () => Promise<ArrayBuffer> } => ({ path, data: async () => data });
  it('한글 윈도우 방식(CP949) 이름의 압축 파일을 바르게 읽고, 압축 파일 이름으로 반을 찾아 모두 맞춘다', async () => {
    const r = await collectPhotos([f('104.zip', bytes(CP949_ZIP))]);
    expect(r.zips).toBe(1);
    expect(r.photos.map((p) => p.name)).toEqual(['한여름(1).jpg', '윤겨울(2).jpg', '서나래(3).JPG']);
    const p = planPhotos(r.photos, find, none, NO_CHOICE);
    expect(ids(p.add)).toEqual(['10401', '10402', '10403']);
    expect(p.pick.concat([]).length + p.classAsk.length).toBe(0);
    expect(new Uint8Array(await p.add[1].photo.data())[2]).toBe(66);
  });
  it('폴더째: 폴더 안 폴더, 압축 안 압축, 사진이 아닌 파일, 숨은 파일', async () => {
    const inner = new JSZip();
    inner.file('한여름(1).jpg', new Uint8Array(JPG));
    const z = new JSZip();
    z.file('104.zip', await inner.generateAsync({ type: 'uint8array' }));
    z.file('110/이바다(1).png', new Uint8Array(JPG));
    z.file('__MACOSX/110/._이바다(1).png', new Uint8Array(JPG));
    z.file('학생 명단.xlsx', new Uint8Array(JPG));
    const zip = (await z.generateAsync({ type: 'arraybuffer' })) as ArrayBuffer;
    const r = await collectPhotos([f('전체/1학년.zip', zip), f('전체/1학년/4반/2 윤겨울.jpg'), f('전체/Thumbs.db'), f('전체/IMG_1.heic'), f('전체/사진.egg'), f('전체/사진.alz')]);
    expect(ids(planPhotos(r.photos, find, none, NO_CHOICE).add)).toEqual(['10401', '10402', '11001']);
    expect(r.skipped.map((s) => s.name)).toEqual(['학생 명단.xlsx', 'IMG_1.heic', '사진.egg', '사진.alz']);
    expect(r.skipped[1].why).toContain('jpg로 바꿔서');
    expect(r.skipped[2].why).toContain('zip으로 다시 압축');
  });
  it('번호와 이름이 붙은 사진(01한여름.jpg)도 폴더 이름으로 반을 찾아 그대로 맞추고, 번호만 있는 그림은 빼고 나머지를 막지 않는다', async () => {
    const r = await collectPhotos([f('104/01한여름.jpg'), f('104/02윤겨울.jpg'), f('104/16.jpg'), f('104/20번.png'), f('104/03서나래.jpg')]);
    expect(r.skipped).toEqual([
      { name: '16.jpg', why: '이름 없는 사진' },
      { name: '20번.png', why: '이름 없는 사진' }
    ]);
    const p = planPhotos(r.photos, find, none, NO_CHOICE);
    expect(ids(p.add)).toEqual(['10401', '10402', '10403']);
    expect(p.pick.length + p.classAsk.length + p.idOnly.length + p.dup.length).toBe(0);
  });
  it('낱장으로 넣어 반을 모르면 반을 고르게 하고, 학번 다섯 자리와 번호를 헷갈리지 않는다', async () => {
    const r = await collectPhotos([f('01한여름.jpg'), f('02윤겨울.jpg'), f('10403서나래.jpg'), f('10405.jpg')]);
    const p = planPhotos(r.photos, find, none, NO_CHOICE);
    expect(p.classAsk.map((g) => [g.group, g.photos.length, g.guess])).toEqual([['', 2, { grade: 1, cls: 4 }]]);
    expect(ids(p.add)).toEqual(['10403']);
    expect(p.idOnly.map((x) => x.name)).toEqual(['10405.jpg']);
    expect(ids(planPhotos(r.photos, find, none, { ...NO_CHOICE, cls: { '': { grade: 1, cls: 4 } } }).add)).toEqual(['10401', '10402', '10403']);
  });
  it('1학년 전체 압축 파일(반 폴더 10개, 261장, CP949, 담기만 한 zip)을 한 번에 맞춘다. 띄어 쓴 외자 이름도', async () => {
    // 한글 윈도우처럼 이름을 CP949로 적은 zip: 한 글자를 두 바이트로 바꾸는 표는 해독기(euc-kr)를 거꾸로 써서 만든다
    const table: { [c: string]: number[] } = {};
    const dec = new TextDecoder('euc-kr');
    for (let a = 0xb0; a <= 0xc8; a++) for (let b = 0xa1; b <= 0xfe; b++) table[dec.decode(new Uint8Array([a, b]))] = [a, b];
    const cp949 = (t: string): number[] => Array.from(t).reduce((o: number[], c) => o.concat(c.charCodeAt(0) < 128 ? [c.charCodeAt(0)] : table[c]), []);
    const A = '가나다라마바사아자차카타파하';
    const roster: PhotoStudent[] = [];
    const files: { name: number[]; data: number[] }[] = [];
    let left = 261;
    for (let c = 1; c <= 10; c++) {
      files.push({ name: cp949(`1${String(c).padStart(2, '0')}/`), data: [] });
      const n = c === 1 ? 27 : 26;
      for (let i = 1; i <= n; i++, left--) {
        // 외자 이름은 파일에는 띄어 쓰고, 명단에는 붙여 쓰거나 띄어 쓴다
        const one = i === 18 && c <= 6;
        const name = one ? `허${c % 2 ? ' ' : ''}${A[c]}` : `${A[c]}${A[i % 14]}${A[Math.floor(i / 14)]}`;
        roster.push(st(1, c, i, name));
        const file = one ? `허 ${A[c]}` : name;
        files.push({ name: cp949(`1${String(c).padStart(2, '0')}/${String(i).padStart(2, '0')}${file}.jpg`), data: [0xff, 0xd8, c, i] });
      }
    }
    expect(left).toBe(0);
    const data = storedZip(files);
    const r = await collectPhotos([f('2026대진고1학년.zip', data)]);
    expect([r.photos.length, r.skipped.length]).toEqual([261, 0]);
    const p = planPhotos(r.photos, rosterFind(roster), none, NO_CHOICE);
    expect(p.add.length).toBe(261);
    expect(p.pick.length + p.classAsk.length + p.dup.length + p.idOnly.length).toBe(0);
    for (const row of p.add) expect(Array.from(new Uint8Array(await row.photo.data())).slice(2)).toEqual([row.student.cls, row.student.num]);
  });
  it('깨진 압축 파일은 까닭과 함께 빼고 나머지는 계속한다', async () => {
    const r = await collectPhotos([f('104.zip', JPG), f('104/한여름(1).jpg')]);
    expect(r.photos.length).toBe(1);
    expect(r.skipped[0].why).toContain('열지 못한 압축 파일');
  });
  it('같은 경로가 두 번이면 열쇠를 나눈다', async () => {
    const r = await collectPhotos([f('한여름.jpg'), f('한여름.jpg')]);
    expect(r.photos.map((p) => p.key)).toEqual(['한여름.jpg', '한여름.jpg#2']);
  });
});

describe('학생 명단과 맞추기', () => {
  it('번호와 이름이 모두 맞아야 저절로 맞춘다("이름(번호)"도 "번호 이름"도)', () => {
    const p = plan(['104.zip/한여름(1).jpg', '104.zip/2 윤겨울.jpg', '104.zip/서나래(4).jpg', '104.zip/없는이(1).jpg']);
    expect(ids(p.add)).toEqual(['10401', '10402']);
    expect(p.pick.map((x) => x.photo.name)).toEqual(['서나래(4).jpg', '없는이(1).jpg']);
    expect(p.pick[0].candidates.map((s) => s.name)).toEqual(['서나래']);
    expect(p.pick[0].why).toBe('학생 명단에 1학년 4반 4번이 없습니다');
    expect(p.pick[1].candidates.map((s) => s.name)).toEqual(['한여름']);
    expect(p.pick[1].why).toBe('학생 명단에는 1학년 4반 1번이 한여름입니다');
  });
  it('번호가 서로 바뀐 사진은 두 학생을 함께 보여 준다', () => {
    const p = plan(['104/윤겨울(1).jpg']);
    expect(p.pick[0].candidates.map((s) => s.name)).toEqual(['한여름', '윤겨울']);
  });
  it('반을 모르는 묶음은 한 번만 묻고, 고르면 번호와 이름으로 맞춘다', () => {
    const paths = ['사진모음.zip/한여름(1).jpg', '사진모음.zip/윤겨울(2).jpg', '사진모음.zip/서나래(9).jpg'];
    const a = plan(paths);
    expect(a.classAsk.length).toBe(1);
    expect(a.classAsk[0].photos.length).toBe(3);
    expect(a.classAsk[0].guess).toEqual({ grade: 1, cls: 4 });
    expect(a.add).toEqual([]);
    const b = plan(paths, { cls: { '사진모음.zip': { grade: 1, cls: 4 } } });
    expect(b.classAsk).toEqual([]);
    expect(ids(b.add)).toEqual(['10401', '10402']);
    expect(b.pick.length).toBe(1);
  });
  it('이름만 있는 사진: 한 명뿐이면 맞추고, 같은 이름이 둘이면 묻고, 아는 반에 없으면 묻는다', () => {
    expect(ids(plan(['한여름.jpg']).add)).toEqual(['10401']);
    expect(plan(['강하늘.jpg']).pick[0].candidates.length).toBe(2);
    expect(ids(plan(['207/강하늘.jpg']).add)).toEqual(['20711']);
    expect(plan(['207/한여름.jpg']).add).toEqual([]);
    expect(plan(['사진.jpg', 'IMG_0021.jpg']).pick.length).toBe(2);
  });
  it('정식 이름으로 된 사진도 그 학생', () => {
    expect(ids(plan(['207/12 Maple Testname.jpg']).add)).toEqual(['20712']);
  });
  it('학번과 이름이 다르면 묻고, 학번만 있으면 확인을 받은 뒤 맞춘다', () => {
    expect(ids(plan(['10401_한여름.jpg']).add)).toEqual(['10401']);
    expect(plan(['10402_한여름.jpg']).pick[0].candidates.map((s) => s.name)).toEqual(['윤겨울', '한여름']);
    expect(plan(['10401.jpg']).idOnly.length).toBe(1);
    expect(ids(plan(['10401.jpg'], { idOnly: true }).add)).toEqual(['10401']);
    expect(plan(['30101.jpg'], { idOnly: true }).pick.length).toBe(1);
  });
  it('고른 학생으로 맞추고, 한 학생에 두 장이면 한 장을 고르게 한다', () => {
    const paths = ['강하늘.jpg', '103/강하늘(5).jpg'];
    const a = plan(paths, { student: { '강하늘.jpg': '10305' } });
    expect(a.dup[0].photos.length).toBe(2);
    expect(a.add).toEqual([]);
    const b = plan(paths, { student: { '강하늘.jpg': '10305' }, one: { '10305': '강하늘.jpg' } });
    expect(b.add[0].photo.key).toBe('강하늘.jpg');
  });
  it('이미 사진이 있는 학생은 따로, 그대로 두기로 한 학생은 올리지 않는다', () => {
    const have = (s: PhotoStudent): { id: string; name: string; type: string } | undefined => (s.name === '한여름' ? { id: 'x', name: '10401.jpg', type: 'image/jpeg' } : undefined);
    const p = plan(['104/한여름(1).jpg', '104/윤겨울(2).jpg'], {}, have);
    expect(ids(p.replace)).toEqual(['10401']);
    expect(ids(photoJobs(p, NO_CHOICE))).toEqual(['10402', '10401']);
    expect(ids(photoJobs(p, { ...NO_CHOICE, keep: { '10401': true } }))).toEqual(['10402']);
  });
  it('같은 학번에 이름이 둘인 명단이면 그 학번에는 붙이지 않는다', () => {
    const f2 = rosterFind([st(1, 4, 1, '한여름'), st(1, 4, 1, '다른이'), st(1, 4, 2, '윤겨울')]);
    expect(f2.byId('10401')).toBeUndefined();
    expect(planPhotos([pick('104/한여름(1).jpg')], f2, none, NO_CHOICE).add).toEqual([]);
  });
});

/** 폴더 하나에 파일을 두는 가짜 드라이브 */
class Drive {
  public files: { [path: string]: { id: string; data: ArrayBuffer } } = {};
  public folders: string[] = [];
  public calls: string[] = [];
  public deny: number | undefined;
  public failName: string | undefined;
  private n = 0;
  public put(path: string, data: ArrayBuffer = JPG): string {
    const old = this.files[path];
    this.files[path] = { id: old ? old.id : `i${++this.n}`, data };
    return this.files[path].id;
  }
  public names(folder: string): string[] {
    return Object.keys(this.files)
      .filter((k) => k.indexOf(`${folder}/`) === 0)
      .map((k) => k.slice(folder.length + 1))
      .sort();
  }
  private pathOf(id: string): string {
    const p = Object.keys(this.files).filter((k) => this.files[k].id === id)[0];
    if (!p) throw new GraphError(404, 'itemNotFound', '없음');
    return p;
  }
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  public graph(): any {
    const write = (name: string): void => {
      if (this.deny) throw new GraphError(this.deny, 'x', '막힘');
      if (this.failName && name.indexOf(this.failName) >= 0) throw new GraphError(500, 'x', '서버 오류');
    };
    const list = (folder: string): unknown[] => this.names(folder).map((name) => ({ id: this.files[`${folder}/${name}`].id, name, file: { mimeType: '' } }));
    return {
      getItemByPath: async (_d: string, p: string) => {
        if (this.files[p]) return { id: this.files[p].id, name: p.split('/').slice(-1)[0] };
        return this.folders.indexOf(p) >= 0 ? { id: `F:${p}`, name: p.split('/').slice(-1)[0], folder: { childCount: this.names(p).length } } : undefined;
      },
      ensureFolder: async (_d: string, p: string) => {
        write('');
        if (this.folders.indexOf(p) < 0) this.folders.push(p);
        return { id: `F:${p}`, name: '', folder: { childCount: 0 } };
      },
      uploadIn: async (_d: string, f: string, name: string, data: ArrayBuffer, conflict: string) => {
        write(name);
        expect(conflict).toBe('replace');
        this.calls.push(`PUT ${name}`);
        return { id: this.put(`${f.slice(2)}/${name}`, data) };
      },
      upload: async (_d: string, p: string, data: ArrayBuffer) => ({ id: this.put(p, data) }),
      replaceContent: async (_d: string, id: string, data: ArrayBuffer) => {
        write('');
        return { id: this.put(this.pathOf(id), data) };
      },
      download: async (_d: string, p: string) => {
        if (!this.files[p]) throw new GraphError(404, 'x', '없음');
        // 시험 환경의 ArrayBuffer로 옮겨 담는다(instanceof가 맞게)
        return new Uint8Array(new Uint8Array(this.files[p].data)).buffer;
      },
      call: async (m: string, u: string, b?: { name: string }) => {
        const kids = /items\/F:([^?]+)\/children/.exec(u);
        if (m === 'GET' && kids) return childPage(u, list(kids[1]));
        checkGraphUrl(u);
        const id = /items\/([^/?]+)/.exec(u)![1];
        if (m === 'GET') return this.files[this.pathOf(id)].data;
        write('');
        const p = this.pathOf(id);
        this.calls.push(`${m} ${p.split('/').slice(-1)[0]}`);
        const f = this.files[p];
        delete this.files[p];
        if (m === 'PATCH') this.files[`${p.slice(0, p.lastIndexOf('/'))}/${b!.name}`] = f;
        return undefined;
      }
    };
  }
}
const ROOT = '18. 대진고 편의 기능 설정 폴더(관계자 외 손대지 마시오)/02. 학생 사진';
const Y = `${ROOT}/2026`;
const itemsOf = (d: Drive, folder: string = Y): { id: string; name: string }[] => d.names(folder).map((name) => ({ id: d.files[`${folder}/${name}`].id, name }));
const same = async (x: ArrayBuffer): Promise<ArrayBuffer> => x;
const job = (s: PhotoStudent, d: Drive): { id: string; student: PhotoStudent; old?: ReturnType<typeof photoFor>; data: () => Promise<ArrayBuffer> } => {
  const id = `${s.grade}${String(s.cls).padStart(2, '0')}${String(s.num).padStart(2, '0')}`;
  return { id, student: s, old: photoFor(mapPhotos(itemsOf(d)), rosterCheckOf(ROSTER), id, s.name), data: async () => new Uint8Array([9]).buffer };
};

describe('올리기', () => {
  it("'학번_이름.jpg'로 올리고, 보던 화면에 목록이 바뀌었다고 알린다", async () => {
    const d = new Drive();
    d.folders = [ROOT];
    let told = 0;
    const off = onPhotoListStale(() => told++);
    const steps: number[] = [];
    const r = await uploadPhotos(d.graph(), 'D', 2026, [job(ROSTER[0], d), job(ROSTER[1], d)], [], { tidy: same, onStep: (n) => steps.push(n) });
    off();
    expect(r).toEqual({ ok: 2, failed: [] });
    expect(d.names(Y)).toEqual(['10401_한여름.jpg', '10402_윤겨울.jpg']);
    expect(steps).toEqual([1, 2]);
    expect(told).toBe(1);
  });
  it('바꿀 때는 새 사진을 먼저 올리고 옛 파일(학번.jpg·다른 확장자)을 지운다. 다른 학생 파일은 그대로', async () => {
    const d = new Drive();
    d.folders = [ROOT, Y];
    ['10401.jpg', '10402_윤겨울.png', '10402_떠난이.jpg', '10403_서나래.jpg'].forEach((n) => d.put(`${Y}/${n}`));
    const r = await uploadPhotos(d.graph(), 'D', 2026, [job(ROSTER[0], d), job(ROSTER[1], d)], itemsOf(d), { tidy: same });
    expect(r.ok).toBe(2);
    expect(d.names(Y)).toEqual(['10401_한여름.jpg', '10402_떠난이.jpg', '10402_윤겨울.jpg', '10403_서나래.jpg']);
    expect(d.calls.indexOf('PUT 10401_한여름.jpg')).toBeLessThan(d.calls.indexOf('DELETE 10401.jpg'));
  });
  it('한 장이 실패해도 나머지는 올리고, 실패한 학생의 옛 사진은 지우지 않는다', async () => {
    const d = new Drive();
    d.folders = [ROOT, Y];
    d.put(`${Y}/10401.jpg`);
    d.failName = '한여름';
    const r = await uploadPhotos(d.graph(), 'D', 2026, [job(ROSTER[0], d), job(ROSTER[1], d)], itemsOf(d), { tidy: same });
    expect(r.ok).toBe(1);
    expect(r.failed.map((f) => f.id)).toEqual(['10401']);
    expect(d.names(Y)).toEqual(['10401.jpg', '10402_윤겨울.jpg']);
  });
  it('권한이 없으면 까닭을 말한다. 사진 폴더가 없으면 만들지 않는다(운영)', async () => {
    const d = new Drive();
    await expect(uploadPhotos(d.graph(), 'D', 2026, [job(ROSTER[0], d)], [], { tidy: same })).rejects.toThrow(NO_ROOT);
    expect(d.folders).toEqual([]);
    expect(await photoRootMissing(d.graph(), 'D')).toBe(true);
    expect(NO_ROOT).toContain('‘02. 학생 사진’');
    d.folders = [ROOT, Y];
    expect(await photoRootMissing(d.graph(), 'D')).toBe(false);
    d.deny = 403;
    await expect(uploadPhotos(d.graph(), 'D', 2026, [job(ROSTER[0], d)], [], { tidy: same })).rejects.toThrow(NO_RIGHT);
  });
  it('테스트 환경은 (테스트) 폴더에만 올린다', async () => {
    setAppEnv('test');
    const d = new Drive();
    await uploadPhotos(d.graph(), 'D', 2026, [job(ROSTER[0], d)], [], { tidy: same });
    expect(d.folders).toEqual([`${ROOT}(테스트)/2026`]);
  });
  it('다른 학생 것으로 옮기기: 그 학생의 옛 사진은 지우고 이름을 바꾼다(확장자는 그대로)', async () => {
    const d = new Drive();
    d.folders = [ROOT, Y];
    ['10401_한여름.png', '10402.jpg'].forEach((n) => d.put(`${Y}/${n}`));
    const idx = mapPhotos(itemsOf(d));
    await movePhoto(d.graph(), 'D', idx['10401_한여름'], ROSTER[1], idx['10402'], itemsOf(d));
    expect(d.names(Y)).toEqual(['10402_윤겨울.png']);
  });
  it('이름에 파일 이름으로 못 쓰는 글자가 있으면 학번만', () => {
    expect(photoFileName('10401', '한 여름')).toBe('10401_한 여름.jpg');
    expect(photoFileName('10401', '한/여름')).toBe('10401.jpg');
  });
});

describe('새 학년도에 옮기기', () => {
  const OLD = [
    ['학년', '반', '번호', '이름', '비고'],
    ['1', '4', '1', '한여름', ''],
    ['1', '4', '2', '윤겨울', ''],
    ['1', '3', '5', '강하늘', ''],
    ['2', '7', '11', '강하늘', ''],
    ['3', '1', '1', '졸업생', '']
  ];
  const list = (rows: string[][]): INyStudent[] => readStudents(rows).list;
  const NEW_PREV = [
    ['학년', '반', '번호', '이름', '지난 학번'],
    ['2', '1', '9', '한여름', '10401'],
    ['2', '2', '8', '윤겨울', '10402'],
    ['2', '3', '1', '강하늘', '10305'],
    ['1', '1', '1', '신입생', '']
  ];
  const NEW_NAME = NEW_PREV.map((r) => r.slice(0, 4));
  const O = `${ROOT}/2026`;
  const N = `${ROOT}/2027`;
  const drive = (): Drive => {
    const d = new Drive();
    d.folders = [ROOT, O];
    d.put(`${O}/10401_한여름.jpg`, new Uint8Array([1]).buffer);
    d.put(`${O}/10402.png`, new Uint8Array([2]).buffer);
    d.put(`${O}/30101_졸업생.jpg`);
    return d;
  };
  it('지난 학번이 있으면 확실한 짝, 없으면 이름과 지난 학년으로 찾고 확인을 받는다', () => {
    expect(planCarry(OLD, list(NEW_PREV)).map((p) => [p.a, p.b, !!p.ask])).toEqual([
      ['10401', '20109', false],
      ['10402', '20208', false],
      ['10305', '20301', false]
    ]);
    expect(planCarry(OLD, list(NEW_NAME)).every((p) => p.ask)).toBe(true);
  });
  it('바꾼 뒤 재학생 사진을 새 학번 이름으로 복사하고 지난 폴더는 그대로 둔다(졸업생·사진 없는 학생은 넘어감)', async () => {
    const d = drive();
    const r = await carryPhotos(d.graph(), 'D', 2026, 2027, planCarry(OLD, list(NEW_PREV)));
    expect(r).toEqual({ ok: 2, failed: 0, ask: 0 });
    expect(d.names(N)).toEqual(['20109_한여름.jpg', '20208_윤겨울.png', CARRY_FILE].sort());
    expect(d.names(O)).toEqual(['10401_한여름.jpg', '10402.png', '30101_졸업생.jpg']);
    expect(new Uint8Array(d.files[`${N}/20109_한여름.jpg`].data)[0]).toBe(1);
  });
  it('이름으로만 찾은 학생은 확인하기 전에는 복사하지 않는다. 확인하면 복사, 아니면 다시 묻지 않는다', async () => {
    const d = drive();
    const r = await carryPhotos(d.graph(), 'D', 2026, 2027, planCarry(OLD, list(NEW_NAME)));
    expect(r).toEqual({ ok: 0, failed: 0, ask: 2 });
    expect(d.names(N)).toEqual([CARRY_FILE]);
    const ok = rosterCheckOf([st(2, 1, 9, '한여름'), st(2, 2, 8, '윤겨울')]);
    const old = mapPhotos(itemsOf(d, O));
    let f = (await loadCarry(d.graph(), 'D', 2027)) as ICarryFile;
    const s = carryState(f.pairs, old, {}, ok);
    expect(s.ask.length).toBe(2);
    await decideCarry(d.graph(), 'D', 2027, ['20109'], true);
    f = (await decideCarry(d.graph(), 'D', 2027, ['20208'], false)) as ICarryFile;
    const t = carryState(f.pairs, old, {}, ok);
    expect([t.todo.map((p) => p.b), t.ask.length]).toEqual([['20109'], 0]);
    await copyPhotos(d.graph(), 'D', 2027, t.todo, old);
    const u = carryState(f.pairs, old, mapPhotos(itemsOf(d, N)), ok);
    expect([u.todo.length, u.ask.length, u.done]).toEqual([0, 0, 1]);
  });
  it('새 학번에 이미 올린 사진은 덮지 않는다', async () => {
    const d = drive();
    d.folders.push(N);
    d.put(`${N}/20109_한여름.jpg`, new Uint8Array([7]).buffer);
    const r = await carryPhotos(d.graph(), 'D', 2026, 2027, planCarry(OLD, list(NEW_PREV)));
    expect(r!.ok).toBe(2);
    expect(new Uint8Array(d.files[`${N}/20109_한여름.jpg`].data)[0]).toBe(7);
  });
  it('지난 사진이 없으면(사진을 쓰지 않는 학교) 아무것도 만들지 않는다', async () => {
    const d = new Drive();
    expect(await carryPhotos(d.graph(), 'D', 2026, 2027, planCarry(OLD, list(NEW_PREV)))).toBeUndefined();
    expect(d.folders).toEqual([]);
  });
  it('중간에 실패한 사진은 이어서 옮길 것으로 남는다', async () => {
    const d = drive();
    d.failName = '윤겨울';
    const r = await carryPhotos(d.graph(), 'D', 2026, 2027, planCarry(OLD, list(NEW_PREV)));
    expect(r).toEqual({ ok: 1, failed: 1, ask: 0 });
    const f = (await loadCarry(d.graph(), 'D', 2027)) as ICarryFile;
    const t = carryState(f.pairs, mapPhotos(itemsOf(d, O)), mapPhotos(itemsOf(d, N)), rosterCheckOf([st(2, 1, 9, '한여름'), st(2, 2, 8, '윤겨울')]));
    expect(t.todo.map((p) => p.b)).toEqual(['20208']);
  });
  it('처음 읽기에서 실패하면 결과 화면에서 다시 옮기게 하고, 다시 하면 옮긴다', async () => {
    const d = drive();
    const g = d.graph();
    const m = { from: 2026, to: 2027, pairs: planCarry(OLD, list(NEW_PREV)) };
    const down = { ...g, getItemByPath: async () => { throw new GraphError(503, 'x', '서버 오류'); } };
    const r = await carryWithNote(down, 'D', m);
    expect([r.done, r.again]).toEqual([[], true]);
    expect(r.warnings[0]).toContain("'사진 다시 옮기기'");
    expect(await carryWithNote(g, 'D', m)).toEqual({ done: ['재학생 사진 2장을 새 학번으로 옮겼습니다.'], warnings: [], again: false });
  });
  it('짝 목록이 남은 뒤 몇 장만 실패하면 관리 › 학생 사진에서 이어서 옮기게 한다', async () => {
    const d = drive();
    d.failName = '윤겨울';
    const r = await carryWithNote(d.graph(), 'D', { from: 2026, to: 2027, pairs: planCarry(OLD, list(NEW_PREV)) });
    expect(r.again).toBe(false);
    expect(r.warnings[0]).toContain("'이어서 옮기기'");
  });
  it('같은 학년도 확정 명단을 다시 올리면 번호가 바뀐 학생 사진만 새 학번으로 복사하고, 앞 파일과 짝 목록은 그대로 둔다', async () => {
    // 한여름과 윤겨울이 번호를 서로 바꾸고, 강하늘은 그대로. 윤겨울 사진은 이름 없는 파일
    const FIRST = [['학년', '반', '번호', '이름', 'MS 계정'], ['2', '2', '5', '한여름', '26_10401@x.kr'], ['2', '2', '6', '윤겨울', '26_10402@x.kr'], ['2', '2', '7', '강하늘', '26_10305@x.kr']];
    const FINAL = [FIRST[0], ['2', '2', '6', '한여름', '26_10401@x.kr'], ['2', '2', '5', '윤겨울', '26_10402@x.kr'], FIRST[3]];
    const pairs = planCarry(FIRST, list(FINAL), undefined, true);
    expect(pairs).toEqual([{ a: '20205', an: '한여름', b: '20206', bn: '한여름' }, { a: '20206', an: '윤겨울', b: '20205', bn: '윤겨울' }]);
    const d = new Drive();
    d.folders = [ROOT, N];
    d.put(`${N}/20205_한여름.jpg`, new Uint8Array([1]).buffer);
    d.put(`${N}/20206.jpg`, new Uint8Array([2]).buffer);
    d.put(`${N}/20207_강하늘.jpg`);
    d.put(`${N}/${CARRY_FILE}`, new Uint8Array([3]).buffer);
    expect((await carryWithNote(d.graph(), 'D', { from: 2027, to: 2027, pairs })).done).toEqual(['재학생 사진 2장을 새 학번으로 옮겼습니다.']);
    const idx = mapPhotos(itemsOf(d, N));
    const ok = rosterCheckOf([st(2, 2, 6, '한여름'), st(2, 2, 5, '윤겨울')]);
    const at = (id: string, name: string): number => new Uint8Array(d.files[`${N}/${photoFor(idx, ok, id, name)!.name}`].data)[0];
    expect([at('20206', '한여름'), at('20205', '윤겨울')]).toEqual([1, 2]);
    expect(d.names(N)).toEqual(expect.arrayContaining(['20205_한여름.jpg', '20206.jpg']));
    expect(new Uint8Array(d.files[`${N}/${CARRY_FILE}`].data)[0]).toBe(3);
  });
  // R2A-2: 확정 명단은 2월 임시 명단을 고친 것이라 '지난 학번'은 지난해 학번, MS 계정은 새 번호
  const TEMP = [['학년', '반', '번호', '이름', 'MS 계정'], ['2', '2', '5', '한여름', '27_20205@x.kr'], ['2', '2', '6', '윤겨울', '27_20206@x.kr'], ['2', '2', '7', '강하늘', '27_20207@x.kr']];
  const FINAL = (prev: string[], head: string = '지난 학번'): string[][] => [
    [...TEMP[0], head],
    ['2', '2', '6', '한여름', '27_20206@x.kr', prev[0]],
    ['2', '2', '5', '윤겨울', '27_20205@x.kr', prev[1]],
    ['2', '2', '7', '강하늘', '27_20207@x.kr', prev[2]]
  ];
  it("확정 명단의 '지난 학번'·'지난 계정'이 지난해 것이어도 올해 남긴 짝 목록으로 이어 번호가 바뀐 학생 사진을 옮긴다", async () => {
    const d = new Drive();
    d.folders = [ROOT, N];
    d.put(`${N}/20205_한여름.jpg`, new Uint8Array([1]).buffer);
    d.put(`${N}/20206_윤겨울.jpg`, new Uint8Array([2]).buffer);
    const last = [
      { a: '10401', an: '한여름', b: '20205', bn: '한여름' },
      { a: '10402', an: '윤겨울', b: '20206', bn: '윤겨울' },
      { a: '10305', an: '강하늘', b: '20207', bn: '강하늘' }
    ];
    const up = list(FINAL(['10401', '10402', '10305']));
    const pairs = planCarry(TEMP, up, undefined, true, last);
    expect(pairs.map((p) => [p.a, p.b, p.bn])).toEqual([['20205', '20206', '한여름'], ['20206', '20205', '윤겨울']]);
    expect(carryUnsure(TEMP, up, pairs)).toEqual([]);
    expect(planCarry(TEMP, list(FINAL(['26_10401@x.kr', '26_10402@x.kr', ''], '지난 계정')), undefined, true, last)).toEqual(pairs);
    expect((await carryWithNote(d.graph(), 'D', { from: 2027, to: 2027, pairs })).done).toEqual(['재학생 사진 2장을 새 학번으로 옮겼습니다.']);
    expect(new Uint8Array(d.files[`${N}/20206_한여름.jpg`].data)[0]).toBe(1);
    expect(new Uint8Array(d.files[`${N}/20205_윤겨울.jpg`].data)[0]).toBe(2);
  });
  it('짝 목록으로도 같은 학생인지 알 수 없으면(확인 안 함·다른 학생·이름 다름·칸이 빔) 옮기지 않고 몇 명인지 센다', () => {
    const up = list(FINAL(['10401', '10402', '10305']));
    const last = [{ a: '10401', an: '한여름', b: '20205', bn: '한여름', ask: true }, { a: '10402', an: '윤겨울', b: '20206', bn: '윤겨울', no: true }];
    expect(planCarry(TEMP, up, undefined, true, last)).toEqual([]);
    expect(planCarry(TEMP, up, undefined, true, [{ a: '10401', an: '떠난이', b: '20205', bn: '떠난이' }])).toEqual([]);
    const blank = list(FINAL(['', '', '']));
    expect(planCarry(TEMP, blank, undefined, true)).toEqual([]);
    // 번호가 그대로인 강하늘은 빼고 둘
    expect(carryUnsure(TEMP, blank, []).map((p) => [p.a, p.b])).toEqual([['20205', '20206'], ['20206', '20205']]);
    // 안내대로 지금 학번을 적으면 옮긴다
    const fixed = list(FINAL(['20205', '20206', '']));
    const pairs = planCarry(TEMP, fixed, undefined, true);
    expect(pairs).toHaveLength(2);
    expect(carryUnsure(TEMP, fixed, pairs)).toEqual([]);
  });

  it('확인 전·옮기지 못한 학생의 번호가 또 바뀌면 짝 목록에 새 번호로 이어 적고, 확인 결과는 지금 그 번호를 쓰는 학생에게만 적는다(R4A-2)', async () => {
    const d = drive();
    d.put(`${O}/10305_강하늘.jpg`, new Uint8Array([3]).buffer);
    d.folders.push(N);
    const last: ICarryFile = {
      v: 1,
      from: 2026,
      to: 2027,
      at: 'x',
      pairs: [
        { a: '10401', an: '한여름', b: '20205', bn: '한여름', ask: true },
        { a: '10402', an: '윤겨울', b: '20206', bn: '윤겨울', ask: true },
        { a: '10305', an: '강하늘', b: '20207', bn: '강하늘' }
      ]
    };
    d.put(`${N}/${CARRY_FILE}`, new TextEncoder().encode(JSON.stringify(last)).buffer as ArrayBuffer);
    // 한여름·윤겨울은 번호를 서로 바꾸고, 앞에서 옮기지 못한 강하늘은 8번으로
    const pairs = [
      { a: '20205', an: '한여름', b: '20206', bn: '한여름' },
      { a: '20206', an: '윤겨울', b: '20205', bn: '윤겨울' },
      { a: '20207', an: '강하늘', b: '20208', bn: '강하늘' }
    ];
    expect(await carryPhotos(d.graph(), 'D', 2027, 2027, pairs)).toEqual({ ok: 1, failed: 0, ask: 2 });
    expect(new Uint8Array(d.files[`${N}/20208_강하늘.jpg`].data)[0]).toBe(3);
    const now = rosterCheckOf([st(2, 2, 6, '한여름'), st(2, 2, 5, '윤겨울'), st(2, 2, 8, '강하늘')]);
    const state = async (check: typeof now): Promise<string[][]> => {
      const s = carryState((await loadCarry(d.graph(), 'D', 2027))!.pairs, mapPhotos(itemsOf(d, O)), mapPhotos(itemsOf(d, N)), check);
      return [s.todo, s.ask].map((l) => l.map((p) => `${p.a} ${p.b} ${p.bn}`));
    };
    expect(await state(now)).toEqual([[], ['10401 20206 한여름', '10402 20205 윤겨울']]);
    await decideCarry(d.graph(), 'D', 2027, ['20206'], true, now);
    expect(await state(now)).toEqual([['10401 20206 한여름'], ['10402 20205 윤겨울']]);
    // 되돌리면 앞 번호 줄이 그대로(윤겨울 20206은 여전히 확인 전)
    const before = rosterCheckOf([st(2, 2, 5, '한여름'), st(2, 2, 6, '윤겨울'), st(2, 2, 7, '강하늘')]);
    expect((await state(before))[1]).toEqual(['10401 20205 한여름', '10402 20206 윤겨울']);
    // 다시 올려도 줄이 겹치지 않고 확인한 결과가 남는다
    const n = (await loadCarry(d.graph(), 'D', 2027))!.pairs.length;
    expect(await carryPhotos(d.graph(), 'D', 2027, 2027, pairs)).toEqual({ ok: 2, failed: 0, ask: 1 });
    expect((await loadCarry(d.graph(), 'D', 2027))!.pairs).toHaveLength(n);
    expect(new Uint8Array(d.files[`${N}/20206_한여름.jpg`].data)[0]).toBe(1);
  });
});
