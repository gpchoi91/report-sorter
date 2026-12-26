import { TextDecoder as TD, TextEncoder as TE } from 'util';
import type { IDriveItem } from './graph';
import {
  ITrainState,
  ITraining,
  TrainingStore,
  certFileName,
  certLabel,
  checkCertFile,
  cleanName,
  clearTrainingCache,
  dday,
  isLate,
  isTarget,
  nextNo,
  okFile,
  parseTrainRemind,
  remindDays,
  renamedCert,
  rowsOf,
  statusOf,
  subFile,
  trainingFolderPath,
  trainingHtml,
  submitOpen,
  NOT_STARTED_MSG,
  WITHDRAW_AFTER_OK_MSG
} from './training';
import { TrainingReminders } from './trainingRemind';
import { currentSchoolYear } from './classify';

// eslint-disable-next-line @typescript-eslint/no-require-imports
const parts = require('../components/TrainingParts') as typeof import('../components/TrainingParts');
const { armReminders, counts, showName, todoRows, writable } = parts;

(global as unknown as { TextEncoder: unknown }).TextEncoder = (global as unknown as { TextEncoder?: unknown }).TextEncoder || TE;
(global as unknown as { TextDecoder: unknown }).TextDecoder = (global as unknown as { TextDecoder?: unknown }).TextDecoder || TD;

const T = (o: Partial<ITraining> = {}): ITraining => ({
  id: 'tr1',
  year: 2026,
  deptId: 'd1',
  deptName: '연구부',
  no: 1,
  title: '교원 성인지 연수',
  required: true,
  end: '2026-12-20',
  target: 'all',
  by: '최나상',
  byEmail: 't077@x.kr',
  at: '2026-12-10T00:00:00Z',
  ...o
});
const S = (o: Partial<ITrainState> = {}, t?: Partial<ITraining>): ITrainState => ({ t: T(t), subs: [], oks: [], redos: [], ...o });
const err = (status: number): Error => Object.assign(new Error(String(status)), { status });

/**
 * 메모리 드라이브: 설정 폴더(경로 = id, 'settings' 밑)와 문서 라이브러리.
 * hook(op, id)이 오류를 돌려주면 그 호출이 실패한다(네트워크·429·잠김 흉내).
 */
class G {
  files: { [p: string]: { data: Uint8Array; at: string; v: number } } = {};
  dirs = new Set<string>();
  clock = 0;
  calls: string[] = [];
  hook?: (op: string, id: string) => Error | undefined;
  private stamp(): string {
    return new Date(Date.UTC(2026, 11, 10, 0, 0, this.clock++)).toISOString().replace(/\.\d{3}Z$/, 'Z');
  }
  private check(op: string, id: string): void {
    this.calls.push(`${op} ${id}`);
    const e = this.hook && this.hook(op, id);
    if (e) throw e;
  }
  private isDir(p: string): boolean {
    if (this.dirs.has(p)) return true;
    return Object.keys(this.files).some((k) => k.indexOf(p + '/') === 0);
  }
  item(p: string, folder: boolean): IDriveItem {
    const f = this.files[p];
    return {
      id: p,
      name: p.split('/').pop() as string,
      webUrl: `https://x/${p}`,
      size: f ? f.data.length : 0,
      lastModifiedDateTime: folder ? '' : f.at,
      eTag: folder ? undefined : `"v${f.v}"`,
      folder: folder ? { childCount: 0 } : undefined,
      file: folder ? undefined : { mimeType: 'x' }
    } as unknown as IDriveItem;
  }
  put(p: string, data: Uint8Array): IDriveItem {
    const old = this.files[p];
    this.files[p] = { data, at: this.stamp(), v: old ? old.v + 1 : 1 };
    return this.item(p, false);
  }
  putJson(p: string, obj: unknown): void {
    this.put(p, new TE().encode(JSON.stringify(obj)));
  }
  putText(p: string, s: string): void {
    this.put(p, new TE().encode(s));
  }
  json<X>(p: string): X {
    return JSON.parse(new TD().decode(this.files[p].data)) as X;
  }
  async childAt(_d: string, _f: string, rel: string): Promise<IDriveItem | undefined> {
    this.check('get', rel);
    if (this.files[rel]) return this.item(rel, false);
    if (this.isDir(rel)) return this.item(rel, true);
    return undefined;
  }
  async getItemByPath(_d: string, path: string): Promise<IDriveItem | undefined> {
    this.check('get', path);
    if (this.files[path]) return this.item(path, false);
    if (this.isDir(path)) return this.item(path, true);
    return undefined;
  }
  async listChildren(_d: string, id: string): Promise<IDriveItem[]> {
    this.check('list', id);
    const out: IDriveItem[] = [];
    const seen = new Set<string>();
    Object.keys(this.files).forEach((p) => {
      if (p.indexOf(id + '/') !== 0) return;
      const rest = p.slice(id.length + 1).split('/');
      if (rest.length === 1) out.push(this.item(p, false));
      else if (!seen.has(rest[0])) {
        seen.add(rest[0]);
        out.push(this.item(id + '/' + rest[0], true));
      }
    });
    return out;
  }
  async downloadItem(it: IDriveItem): Promise<ArrayBuffer> {
    this.check('read', it.id);
    const b = this.files[it.id].data;
    const ab = new ArrayBuffer(b.length);
    new Uint8Array(ab).set(b);
    return ab;
  }
  async uploadAt(_d: string, _f: string, rel: string, data: ArrayBuffer): Promise<IDriveItem> {
    this.check('write', rel);
    return this.put(rel, new Uint8Array(data));
  }
  async uploadIn(_d: string, folderId: string, rel: string, data: ArrayBuffer, conflict: string = 'rename'): Promise<IDriveItem> {
    const p = folderId === 'settings' ? rel : `${folderId}/${rel}`;
    this.check('upload', p);
    if (conflict === 'fail' && this.files[p]) throw err(409);
    return this.put(p, new Uint8Array(data));
  }
  async ensureFolder(_d: string, path: string): Promise<IDriveItem> {
    this.check('mkdir', path);
    this.dirs.add(path);
    return this.item(path, true);
  }
  async call<R>(method: string, path: string, body?: unknown, headers?: { [k: string]: string }): Promise<R> {
    const id = decodeURIComponent(path.split('/items/')[1] || '')
      .split('?')[0]
      .split('/content')[0];
    this.check(method.toLowerCase(), id);
    if (method === 'DELETE') {
      if (!this.files[id] && !this.isDir(id)) throw err(404);
      Object.keys(this.files).forEach((p) => {
        if (p === id || p.indexOf(id + '/') === 0) delete this.files[p];
      });
      this.dirs.delete(id);
      return undefined as unknown as R;
    }
    if (method === 'GET') {
      if (this.files[id]) return this.item(id, false) as unknown as R;
      if (this.isDir(id)) return this.item(id, true) as unknown as R;
      throw err(404);
    }
    if (method === 'PUT') {
      const cur = this.files[id];
      if (headers && headers['If-Match'] && (!cur || `"v${cur.v}"` !== headers['If-Match'])) throw err(412);
      return this.put(id, new Uint8Array(body as ArrayBuffer)) as unknown as R;
    }
    if (method === 'PATCH') {
      const name = (body as { name: string }).name;
      if (this.isDir(id)) return { ...this.item(id, true), name, webUrl: `https://x/renamed/${name}` } as unknown as R;
      if (!this.files[id]) throw err(404);
      const to = id.replace(/[^/]+$/, name);
      this.files[to] = this.files[id];
      if (to !== id) delete this.files[id];
      return this.item(to, false) as unknown as R;
    }
    return undefined as unknown as R;
  }
}

const buf = (s: string): ArrayBuffer => {
  const b = new TE().encode(s);
  const ab = new ArrayBuffer(b.length);
  new Uint8Array(ab).set(b);
  return ab;
};

const setup = (): { g: G; store: TrainingStore } => {
  clearTrainingCache();
  const g = new G();
  return { g, store: new TrainingStore(g as unknown as never, { driveId: 'drv', folderId: 'settings' }, 'cert') };
};
const DIR = '연수/2026학년도/tr1';
const ME = { name: '최나상', email: 'a@x.kr', label: '최나상' };
const certNames = (g: G, folder: string): string[] =>
  Object.keys(g.files)
    .filter((p) => p.indexOf(folder + '/') === 0)
    .map((p) => p.slice(folder.length + 1))
    .sort();

/** 화면 묶음(ICtx) 흉내 */
interface IRem {
  added: { email: string; date: string }[];
  have: { email: string; notifyDate: string; sent: boolean; trainingId: string; id: string }[];
  failOn?: string;
}
const ctxOf = (o: { teachers?: { id: string; name: string; email: string; dept?: string; upn?: string }[]; me?: string; today?: string; year?: number; rem?: IRem } = {}): never => {
  const rem: IRem = o.rem || { added: [], have: [] };
  return {
    teachers: o.teachers,
    myEmail: o.me || 'me@x.kr',
    myName: '나',
    appName: '앱',
    today: o.today || '2026-12-10',
    year: o.year || currentSchoolYear(),
    link: () => undefined,
    reminders: {
      itemsOn: async () => rem.have,
      add: async (x: { email: string; date: string }) => {
        if (rem.failOn && x.email === rem.failOn) throw err(500);
        rem.added.push({ email: x.email, date: x.date });
      }
    }
  } as unknown as never;
};

// ============================================================ 상태 판정

describe('연수증 상태 판정', () => {
  it('T01 제출 시각 꼴(…00Z)과 확인 시각 꼴(…00.500Z)이 달라도 확인 완료로 본다', () => {
    const s = S({ subs: [{ email: 'a@x.kr', at: '2026-12-10T09:00:00Z' }], oks: [{ email: 'a@x.kr', at: '2026-12-10T09:00:00.500Z' }] });
    expect(statusOf(s, 'a@x.kr')).toBe('ok');
  });

  it('T02 확인과 제출이 같은 시각이면 제출(담당자가 한 번 더 보게)', () => {
    const s = S({ subs: [{ email: 'a@x.kr', at: '2026-12-10T09:00:00Z' }], oks: [{ email: 'a@x.kr', at: '2026-12-10T09:00:00Z' }] });
    expect(statusOf(s, 'a@x.kr')).toBe('submitted');
  });

  it('T03 확인 파일 시각이 비었거나 망가지면 제출로 본다', () => {
    const s = S({ subs: [{ email: 'a@x.kr', at: '2026-12-10T09:00:00Z' }], oks: [{ email: 'a@x.kr', at: '' }], redos: [{ email: 'a@x.kr', at: 'xx' }] });
    expect(statusOf(s, 'a@x.kr')).toBe('submitted');
  });

  it('T04 해당 없음은 제출·확인보다 앞선다(대소문자 무시)', () => {
    const s = S({ subs: [{ email: 'a@x.kr', at: '2026-12-10T09:00:00Z' }] }, { exempt: [{ email: 'A@X.KR', name: '가', reason: '휴직', by: '', at: '' }] });
    expect(statusOf(s, 'a@x.kr')).toBe('exempt');
  });

  it('T05 확인 뒤 다시 요청 → 다시 요청, 다시 요청 뒤 확인 → 확인 완료', () => {
    const sub = [{ email: 'a@x.kr', at: '2026-12-10T09:00:00Z' }];
    expect(statusOf(S({ subs: sub, oks: [{ email: 'a@x.kr', at: '2026-12-10T10:00:00Z' }], redos: [{ email: 'a@x.kr', at: '2026-12-10T11:00:00Z' }] }), 'a@x.kr')).toBe('redo');
    expect(statusOf(S({ subs: sub, oks: [{ email: 'a@x.kr', at: '2026-12-10T12:00:00Z' }], redos: [{ email: 'a@x.kr', at: '2026-12-10T11:00:00Z' }] }), 'a@x.kr')).toBe('ok');
  });

  it('T06 대상: 모든 선생님인데 명단을 못 읽었으면(undefined) 누구나 대상, 빈 이메일은 대상 아님', () => {
    expect(isTarget(T(), 'z@x.kr', undefined)).toBe(true);
    expect(isTarget(T(), '  ', undefined)).toBe(false);
    expect(isTarget(T({ target: 'pick', people: [{ id: '1', name: '가', email: ' A@x.kr ' }] }), 'a@x.kr')).toBe(true);
  });
});

// ============================================================ 날짜·예약 독촉 날

describe('날짜와 예약 독촉 날', () => {
  it("T07 마감일이 비거나 망가져도 'NaN일 지남'이 나오지 않는다", () => {
    expect(dday('', '2026-12-10')).not.toMatch(/NaN/);
    expect(dday('2026-13-45', '2026-12-10')).not.toMatch(/NaN/);
  });

  it('T08 마감일 밤에 낸 것은 늦지 않고, 다음 날 0시 넘어 낸 것은 늦음(현지 시각)', () => {
    expect(isLate(T(), new Date(2026, 11, 20, 23, 59).toISOString())).toBe(false);
    expect(isLate(T(), new Date(2026, 11, 21, 0, 1).toISOString())).toBe(true);
    expect(isLate(T(), undefined)).toBe(false);
  });

  it('T09 토요일 마감(12-26): 3일 전 수요일, 1일 전 금요일', () => {
    expect(remindDays('2026-12-26', '2026-12-10')).toEqual(['2026-12-23', '2026-12-25']);
  });

  it('T10 일요일 마감(12-27): 3일 전 목요일, 1일 전 토요일 → 금요일', () => {
    expect(remindDays('2026-12-27', '2026-12-10')).toEqual(['2026-12-24', '2026-12-25']);
  });

  it('T11 마감이 내일이면 예약 독촉 없음(오늘 아침은 이미 지남)', () => {
    expect(remindDays('2026-12-11', '2026-12-10')).toEqual([]);
  });

  it('T12 마감이 지난 연수·오늘 마감은 예약 독촉 없음', () => {
    expect(remindDays('2026-12-01', '2026-12-10')).toEqual([]);
    expect(remindDays('2026-12-10', '2026-12-10')).toEqual([]);
  });

  it('T13 망가진 마감일이면 예약 독촉 없음(멈추지 않음)', () => {
    expect(remindDays('', '2026-12-10')).toEqual([]);
    expect(remindDays('abc', '2026-12-10')).toEqual([]);
  });

  it('T14 월요일 마감: 3일 전·1일 전이 모두 금요일 → 한 번만', () => {
    expect(remindDays('2026-12-21', '2026-12-10')).toEqual(['2026-12-18']);
  });

  it('T15 해 넘김: 1월 4일(월) 마감 → 3일 전·1일 전 모두 1월 1일(금), 한 번만', () => {
    expect(remindDays('2027-01-04', '2026-12-10')).toEqual(['2027-01-01']);
  });
});

// ============================================================ 이름 규칙

describe('파일·폴더 이름', () => {
  it('T16 확장자 없는 파일 이름은 pdf로 저장', () => {
    expect(certFileName('가', '연수', '', 0)).toBe('가_연수.pdf');
  });

  it("T17 SharePoint가 받지 않는 이름(CON·AUX·COM1)은 '_'를 붙인다", () => {
    expect(cleanName('CON')).toBe('CON_');
    expect(cleanName('aux')).toBe('aux_');
    expect(cleanName('com1')).toBe('com1_');
    expect(cleanName('CONTROL')).toBe('CONTROL');
  });

  it("T18 '_vti_'가 들어간 제목은 바꿔 저장한다", () => {
    expect(cleanName('연수_vti_자료')).not.toMatch(/_vti_/i);
  });

  it('T19 길이로 자른 끝이 점이면 지운다(SharePoint는 점으로 끝나는 이름을 받지 않음)', () => {
    const n = cleanName('가나다.라마', 4);
    expect(n).toBe('가나다');
  });

  it('T20 이모지 제목을 반으로 자르지 않는다', () => {
    const n = cleanName('😀'.repeat(10), 5);
    expect(Array.from(n).length).toBe(5);
    expect(n).toBe('😀'.repeat(5));
  });

  it('T21 못 쓰는 글자(# % & ~ {} 줄바꿈)는 지운다', () => {
    expect(cleanName('a#b%c&d~e{f}\ng')).toBe('a b c d e f g');
  });

  it("T22 같은 이름 선생님: 이름 앞뒤 공백이 달라도 같은 이름으로 보고 '(계정)'을 붙인다", () => {
    const ts = [
      { name: '김영수 ', email: 'a@x.kr' },
      { name: '김영수', email: 'b@x.kr' }
    ];
    expect(certLabel({ name: '김영수', email: 'B@x.kr' }, ts)).toBe('김영수(b)');
  });

  it("T23 관리자가 정한 '이름(교과)'가 먼저, 이메일 대소문자 무시", () => {
    const ts = [
      { name: '김영수', email: 'a@x.kr' },
      { name: '김영수', email: 'b@x.kr' }
    ];
    expect(certLabel({ name: '김영수', email: 'A@X.KR' }, ts, [{ name: '김영수(국어)', email: 'a@x.kr' }])).toBe('김영수(국어)');
  });

  it('T24 명단을 못 읽었으면(빈 명단) 이름 그대로(저장할 때 겹치면 번호로 피함: T56)', () => {
    expect(certLabel({ name: '김영수', email: 'a@x.kr' }, [])).toBe('김영수');
  });

  it('T25 HEIC·HEIF(대문자 포함)는 까닭을 알려 막는다', () => {
    expect(checkCertFile({ name: 'IMG_0001.HEIC', size: 10 })).toMatch(/HEIC/);
    expect(checkCertFile({ name: 'a.heif', size: 10 })).toMatch(/HEIC/);
  });

  it('T26 확장자 속임(a.pdf.exe)·확장자 없음·webp는 막는다', () => {
    expect(checkCertFile({ name: 'a.pdf.exe', size: 10 })).toMatch(/PDF/);
    expect(checkCertFile({ name: 'scan', size: 10 })).toMatch(/PDF/);
    expect(checkCertFile({ name: 'a.webp', size: 10 })).toMatch(/PDF/);
  });

  it('T27 30MB 꼭 맞는 파일은 받고, 0바이트는 막는다', () => {
    expect(checkCertFile({ name: 'a.png', size: 30 * 1024 * 1024 })).toBeUndefined();
    expect(checkCertFile({ name: 'a.png', size: 0 })).toMatch(/빈/);
  });

  it("T28 제목이 숫자('2')로 끝나도 '_2' 붙은 두 번째 파일 이름을 바르게 바꾼다", () => {
    expect(renamedCert('가_2_2.pdf', '_2', '_새')).toBe('가_새_2.pdf');
    expect(renamedCert('가_2.pdf', '_2', '_새')).toBe('가_새.pdf');
    expect(renamedCert('가_연수_2_3.jpg', '_연수_2', '_새')).toBe('가_새_3.jpg');
  });

  it('T29 규칙에 맞지 않는 파일(직접 넣은 파일·확장자 없음)은 이름을 바꾸지 않는다', () => {
    expect(renamedCert('스캔본.pdf', '_연수', '_새')).toBeUndefined();
    expect(renamedCert('가_연수', '_연수', '_새')).toBeUndefined();
  });

  it('T30 번호가 망가진 연수(문자·null)가 있어도 다음 번호는 숫자', () => {
    expect(nextNo([T({ no: 'abc' as unknown as number }), T({ no: null as unknown as number }), T({ no: 3 })], 'd1')).toBe(4);
    expect(nextNo([T({ no: 'abc' as unknown as number })], 'd1')).toBe(1);
  });

  it("T31 부서 이름에 '/'가 있어도 폴더가 한 단계로 만들어진다", () => {
    expect(trainingFolderPath(T({ deptName: '교무/학적부', no: 2 }))).toBe('18. 연수증/2026학년도/교무 학적부/2. 교원 성인지 연수');
  });
});

// ============================================================ 채팅 문구

describe('채팅 문구', () => {
  it('T32 연수 주소가 javascript: 같은 것이면 링크를 넣지 않는다', () => {
    const bad = ['java', 'script:alert(1)'].join('');
    const h = trainingHtml({ t: T({ link: bad }), kind: 'notice', from: '최', appName: '앱' });
    expect(h).not.toMatch(/script:/);
    expect(trainingHtml({ t: T({ link: 'https://edu.kr/?a=1&b="2"' }), kind: 'notice', from: '최', appName: '앱' })).toMatch(/href="https:\/\/edu\.kr\/\?a=1&amp;b=&quot;2&quot;"/);
  });

  it('T33 부서·받는 분·보낸 분·메모·앱 이름의 HTML은 이스케이프한다', () => {
    const h = trainingHtml({ t: T({ deptName: '<i>부</i>' }), kind: 'notice', name: '<b>가', from: '<s>', appName: '<u>앱', note: '<img src=x>' });
    expect(h).not.toMatch(/<i>|<b>가|<img|<u>/);
    const r = trainingHtml({ t: T(), kind: 'redo', from: '<s>최', appName: '앱' });
    expect(r).toMatch(/&lt;s&gt;최/);
  });

  it("T34 마감이 지난 독촉은 '되도록 빨리', 아니면 마감일까지", () => {
    expect(trainingHtml({ t: T({ end: '2020-01-01' }), kind: 'remind', from: '최', appName: '앱' })).toMatch(/되도록 빨리/);
    expect(trainingHtml({ t: T({ end: '2099-01-01' }), kind: 'remind', from: '최', appName: '앱' })).toMatch(/까지<\/b> 연수를/);
  });
});

// ============================================================ 표·세기·예약 독촉 걸기(TrainingParts)

describe('표와 예약 독촉 걸기', () => {
  const ts = [
    { id: 'u1', name: '김영수', email: 'a@x.kr', dept: '국어' },
    { id: 'u2', name: '김영수', email: 'b@x.kr', dept: '국어' },
    { id: 'u3', name: '김영수', email: 'c@x.kr', dept: '수학' },
    { id: 'u4', name: '나', email: 'me@x.kr' }
  ];

  it('T35 명단에 같은 이메일이 두 번 있어도 표에는 한 줄', () => {
    const rows = rowsOf(S(), [{ name: '가', email: 'a@x.kr' }, { name: '가', email: 'A@x.kr' }], () => undefined);
    expect(rows.length).toBe(1);
  });

  it("T36 'n/전체'에 대상 밖 제출자는 넣지 않는다", () => {
    const s = S(
      { subs: [{ email: 'a@x.kr', at: '2026-12-10T09:00:00Z' }, { email: 'z@x.kr', at: '2026-12-10T09:00:00Z' }] },
      { target: 'pick', people: [{ id: 'u1', name: '김영수', email: 'a@x.kr' }, { id: 'u2', name: '김영수', email: 'b@x.kr' }] }
    );
    expect(counts(ctxOf({ teachers: ts }), s)).toEqual({ done: 1, total: 2, ok: 0 });
  });

  it("T37 같은 이름·같은 부서면 '이름(계정)', 다른 부서면 '이름(부서)'", () => {
    const rows = ts.map((t) => ({ ...t }));
    expect(showName(rows[0], rows)).toBe('김영수(a)');
    expect(showName(rows[2], rows)).toBe('김영수(수학)');
    expect(showName(rows[3], rows)).toBe('나');
  });

  it('T38 할 일 남은 분: 나·해당 없음·낸 분은 뺀다', () => {
    const s = S({ subs: [{ email: 'b@x.kr', at: '2026-12-10T09:00:00Z' }] }, { exempt: [{ email: 'c@x.kr', name: '', reason: '', by: '', at: '' }] });
    expect(todoRows(ctxOf({ teachers: ts }), s).map((r) => r.email)).toEqual(['a@x.kr']);
  });

  it('T39 예약 독촉: 이메일 없는 분은 건너뛰고, 같은 분은 한 번만 건다', async () => {
    const rem: IRem = { added: [], have: [] };
    const r = await armReminders(ctxOf({ rem }), T({ end: '2026-12-24' }), [{ name: '가', email: '' }, { name: '나', email: 'b@x.kr' }, { name: '나', email: 'B@x.kr' }], ['2026-12-21']);
    expect(rem.added).toEqual([{ email: 'b@x.kr', date: '2026-12-21' }]);
    expect(r).toEqual({ ok: 1, failed: 0 });
  });

  it('T40 이미 걸려 있는 예약 독촉은 다시 걸지 않는다(같은 날 두 번 가지 않게)', async () => {
    const rem: IRem = { added: [], have: [{ id: '1', trainingId: 'tr1', email: 'b@x.kr', notifyDate: '2026-12-21', sent: false }] };
    await armReminders(ctxOf({ rem }), T({ end: '2026-12-24' }), [{ name: '나', email: 'b@x.kr' }], ['2026-12-21', '2026-12-23']);
    expect(rem.added).toEqual([{ email: 'b@x.kr', date: '2026-12-23' }]);
  });

  it('T41 오늘·지난 날·마감 뒤 날, 같은 날 두 번은 걸지 않는다', async () => {
    const rem: IRem = { added: [], have: [] };
    await armReminders(ctxOf({ rem, today: '2026-12-10' }), T({ end: '2026-12-20' }), [{ name: '나', email: 'b@x.kr' }], ['2026-12-09', '2026-12-10', '2026-12-18', '2026-12-18', '2026-12-21']);
    expect(rem.added.map((x) => x.date)).toEqual(['2026-12-18']);
  });

  it('T42 일부 실패는 센다(나머지는 건다)', async () => {
    const rem: IRem = { added: [], have: [], failOn: 'x@x.kr' };
    const r = await armReminders(ctxOf({ rem }), T({ end: '2026-12-24' }), [{ name: '가', email: 'x@x.kr' }, { name: '나', email: 'b@x.kr' }], ['2026-12-21']);
    expect(r).toEqual({ ok: 1, failed: 1 });
  });

  it('T43 이미 걸린 독촉 목록을 못 읽어도 독촉은 건다', async () => {
    const rem: IRem = { added: [], have: [] };
    const c = ctxOf({ rem }) as unknown as { reminders: { itemsOn: () => Promise<never> } };
    c.reminders.itemsOn = async () => {
      throw err(429);
    };
    const r = await armReminders(c as never, T({ end: '2026-12-24' }), [{ name: '나', email: 'b@x.kr' }], ['2026-12-21']);
    expect(r.ok).toBe(1);
  });

  it('T43-1 예전에 걸어 둔 날은, 걸린 목록을 못 읽으면 더 걸지 않고 못 건 것으로 센다(같은 날 두 번 가지 않게, R3G)', async () => {
    const rem: IRem = { added: [], have: [{ id: '1', trainingId: 'tr1', email: 'b@x.kr', notifyDate: '2026-12-21', sent: false }] };
    const c = ctxOf({ rem }) as unknown as { reminders: { itemsOn: () => Promise<IRem['have']> } };
    let down = 2;
    c.reminders.itemsOn = async () => {
      if (down-- > 0) throw err(429);
      return rem.have;
    };
    const t = T({ end: '2026-12-24', remindDates: ['2026-12-21'] });
    const who = [{ name: '나', email: 'b@x.kr' }];
    // 새로 더한 날(12-23)은 걸고, 예전에 걸어 둔 날만 미룬다
    expect(await armReminders(c as never, t, who, ['2026-12-21', '2026-12-23'])).toEqual({ ok: 1, failed: 1 });
    expect(rem.added).toEqual([{ email: 'b@x.kr', date: '2026-12-23' }]);
    // 한 번만 실패했으면 다시 읽어 그대로 가린다
    down = 1;
    expect(await armReminders(c as never, t, who, ['2026-12-21'])).toEqual({ ok: 0, failed: 0 });
    // 예전 독촉을 다 지운 뒤(old 없음)면 그대로 건다
    down = 2;
    expect(await armReminders(c as never, t, who, ['2026-12-21'], undefined, [])).toEqual({ ok: 1, failed: 0 });
  });

  it('T44 쓰기: 마감한 연수·지지난 학년도는 막고, 지난 학년도는 받는다(3월 초 늦은 제출)', () => {
    const y = currentSchoolYear();
    expect(writable({ year: y } as never, T({ year: y, closed: true }))).toBe(false);
    expect(writable({ year: y - 1 } as never, T({ year: y - 1 }))).toBe(true);
    expect(writable({ year: y - 2 } as never, T({ year: y - 2 }))).toBe(false);
    // 연수 자신의 학년도로 본다: 올해 화면에 함께 보이는 지지난 학년도 연수는 막고, 다음 학년도 연수는 받는다
    expect(writable({ year: y } as never, T({ year: y - 2 }))).toBe(false);
    expect(writable({ year: y } as never, T({ year: y + 1 }))).toBe(true);
  });
});

// ============================================================ 저장소

describe('저장소: 연수 만들기·고치기', () => {
  it('T45 같은 학년도에 망가진 연수.json이 있어도 새 연수를 만들 수 있다', async () => {
    const { g, store } = setup();
    g.putText('연수/2026학년도/broken/연수.json', '{ "id": "broken", ');
    const c = await store.create(T());
    expect(c.t.no).toBe(1);
    expect((await store.list(2026)).failed).toBe(0);
  });

  it('T46 목록 읽기가 429로 실패하면 번호를 정하지 않고 알린다', async () => {
    const { g, store } = setup();
    await store.create(T({ id: 'tr0' }));
    g.hook = (op, id) => (op === 'read' && id.indexOf('tr0/') >= 0 ? err(429) : undefined);
    await expect(store.create(T())).rejects.toThrow(/번호를 정할 수 없습니다/);
  });

  it('T47 지운 연수가 남긴 같은 이름 연수증 폴더가 있으면 번호를 올린다', async () => {
    const { g, store } = setup();
    g.dirs.add('18. 연수증/2026학년도/연구부/1. 교원 성인지 연수');
    const c = await store.create(T());
    expect(c.t.no).toBe(2);
    expect(c.t.folderPath).toBe('18. 연수증/2026학년도/연구부/2. 교원 성인지 연수');
  });

  it('T48 손으로 망가뜨린 배열(exempt 객체, people 문자열, remindDates 숫자)도 읽힌다', async () => {
    const { g, store } = setup();
    g.putJson(`${DIR}/연수.json`, { ...T(), exempt: { a: 1 }, people: 'x', remindDates: 5, no: '3' });
    const s = (await store.reload(T())) as ITrainState;
    expect(s.t.exempt).toEqual([]);
    expect(s.t.people).toEqual([]);
    expect(s.t.remindDates).toEqual([]);
    expect(s.t.no).toBe(3);
    expect(statusOf(s, 'a@x.kr')).toBe('missing');
    expect(isTarget({ ...s.t, target: 'pick' }, 'a@x.kr')).toBe(false);
  });

  it('T49 두 담당자가 동시에 고침(412): 다시 읽고 다른 분이 바꾼 것을 지우지 않는다', async () => {
    const { g, store } = setup();
    await store.create(T());
    let once = true;
    g.hook = (op, id) => {
      if (op === 'put' && id === `${DIR}/연수.json` && once) {
        once = false;
        // 다른 담당자가 먼저 마감함
        const cur = g.json<ITraining>(id);
        g.putJson(id, { ...cur, closed: true });
        return err(412);
      }
      return undefined;
    };
    const r = await store.patch(T(), (l) => ({ ...l, desc: '설명' }));
    expect(r.t.closed).toBe(true);
    expect(r.t.desc).toBe('설명');
    expect(g.json<ITraining>(`${DIR}/연수.json`).closed).toBe(true);
  });

  it('T50 계속 412면 안내하고 멈춘다', async () => {
    const { g, store } = setup();
    await store.create(T());
    g.hook = (op) => (op === 'put' ? err(412) : undefined);
    await expect(store.patch(T(), (l) => ({ ...l, desc: 'x' }))).rejects.toThrow(/동시에 고치고/);
  }, 10000);

  it('T51 지운 연수를 고치려 하면 지운 연수라고 알린다', async () => {
    const { store } = setup();
    await expect(store.patch(T(), (l) => l)).rejects.toThrow(/지운 연수/);
  });
});

describe('저장소: 연수증 내기·취소', () => {
  const made = async (): Promise<{ g: G; store: TrainingStore; t: ITraining; folder: string }> => {
    const { g, store } = setup();
    const c = await store.create(T());
    return { g, store, t: c.t, folder: c.t.folderId as string };
  };

  it('T52 예전 제출 기록 읽기가 429면 멈춘다(더 붙이기에서 낸 파일이 기록에서 빠지지 않게)', async () => {
    const { g, store, t } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    g.hook = (op, id) => (op === 'get' && id === `${DIR}/${subFile('a@x.kr')}` ? err(429) : undefined);
    await expect(store.submit(t, ME, [{ name: 'b.pdf', data: buf('b') }], 'add')).rejects.toThrow();
    g.hook = undefined;
    expect((await store.mySubmission(t, 'a@x.kr'))!.files.length).toBe(1);
  });

  it('T53 파일 없이 내면 막는다(빈 제출 기록이 생기지 않게)', async () => {
    const { g, store, t } = await made();
    await expect(store.submit(t, ME, [], 'replace')).rejects.toThrow(/골라/);
    expect(g.files[`${DIR}/${subFile('a@x.kr')}`]).toBeUndefined();
  });

  it('T54 HEIC를 화면 검사 없이 넘겨도 저장소가 막는다', async () => {
    const { store, t } = await made();
    await expect(store.submit(t, ME, [{ name: 'a.HEIC', data: buf('a') }], 'replace')).rejects.toThrow(/HEIC/);
  });

  it('T55 읽어 보니 0바이트면 막고, 앞서 올린 파일은 지운다', async () => {
    const { g, store, t, folder } = await made();
    await expect(store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }, { name: 'b.pdf', data: async () => new ArrayBuffer(0) }], 'replace')).rejects.toThrow(/빈 파일/);
    expect(certNames(g, folder)).toEqual([]);
    expect(g.files[`${DIR}/${subFile('a@x.kr')}`]).toBeUndefined();
  });

  it('T56 같은 이름 선생님(같은 라벨)이 내도 남의 파일을 덮지 않고 _2로 저장', async () => {
    const { g, store, t, folder } = await made();
    await store.submit(t, { name: '김영수', email: 'a@x.kr', label: '김영수' }, [{ name: 'a.pdf', data: buf('A') }], 'replace');
    const r = await store.submit(t, { name: '김영수', email: 'b@x.kr', label: '김영수' }, [{ name: 'b.pdf', data: buf('B') }], 'replace');
    expect(r.sub.files[0].name).toBe('김영수_교원 성인지 연수_2.pdf');
    expect(new TD().decode(g.files[`${folder}/김영수_교원 성인지 연수.pdf`].data)).toBe('A');
    // 다시 내도 내 파일(_2)만 바꿔 쓴다
    const r2 = await store.submit(t, { name: '김영수', email: 'b@x.kr', label: '김영수' }, [{ name: 'c.pdf', data: buf('C') }], 'replace');
    expect(r2.sub.files[0].name).toBe('김영수_교원 성인지 연수_2.pdf');
    expect(certNames(g, folder)).toEqual(['김영수_교원 성인지 연수.pdf', '김영수_교원 성인지 연수_2.pdf']);
  });

  it('T57 두 번째 파일 올리기가 실패(500)하면 첫 파일을 지우고 기록을 쓰지 않는다', async () => {
    const { g, store, t, folder } = await made();
    g.hook = (op, id) => (op === 'upload' && /_2\.jpg$/.test(id) ? err(500) : undefined);
    await expect(store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }, { name: 'b.jpg', data: buf('b') }], 'replace')).rejects.toThrow();
    expect(certNames(g, folder)).toEqual([]);
    expect(g.files[`${DIR}/${subFile('a@x.kr')}`]).toBeUndefined();
  });

  it('T58 연수증 폴더를 누가 지웠으면 새로 만들고 연수에 적는다', async () => {
    const { g, store, t } = await made();
    g.dirs.clear();
    // 폴더 id가 바뀐 것처럼(지운 뒤 같은 경로에 새로 만들면 id가 달라짐)
    const meta = g.json<ITraining>(`${DIR}/연수.json`);
    g.putJson(`${DIR}/연수.json`, { ...meta, folderId: 'gone-id' });
    const r = await store.submit({ ...t, folderId: 'gone-id' }, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    expect(r.state.t.folderId).toBe(t.folderPath);
    expect(g.json<ITraining>(`${DIR}/연수.json`).folderId).toBe(t.folderPath);
  });

  it('T59 마감한 연수에는 내거나 취소할 수 없다', async () => {
    const { store, t } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    await store.patch(t, (l) => ({ ...l, closed: true }));
    await expect(store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'add')).rejects.toThrow(/마감/);
    await expect(store.withdraw(t, ME.email)).rejects.toThrow(/마감/);
  });

  it('T60 붙이기로 10개를 넘기면 막는다', async () => {
    const { store, t } = await made();
    const ten = Array.from({ length: 10 }, (_, i) => ({ name: `${i}.pdf`, data: buf(String(i)) }));
    await store.submit(t, ME, ten, 'replace');
    await expect(store.submit(t, ME, [{ name: 'x.pdf', data: buf('x') }], 'add')).rejects.toThrow(/10개/);
  });

  it('T61 내 제출 기록이 망가졌어도(JSON 깨짐) 새로 낼 수 있고 취소할 수 있다', async () => {
    const { g, store, t } = await made();
    g.putText(`${DIR}/${subFile('a@x.kr')}`, '{ "files": [');
    const r = await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    expect(r.sub.files.length).toBe(1);
    g.putText(`${DIR}/${subFile('a@x.kr')}`, '{ "files": 3 }');
    const w = await store.withdraw(t, ME.email);
    expect(statusOf(w as ITrainState, 'a@x.kr')).toBe('missing');
  });

  it('T62 취소할 때 파일 하나를 못 지우면(423 잠김) 그 파일만 기록에 남기고 알린다', async () => {
    const { g, store, t } = await made();
    const r = await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }, { name: 'b.pdf', data: buf('b') }], 'replace');
    const locked = r.sub.files[1].id;
    g.hook = (op, id) => (op === 'delete' && id === locked ? err(423) : undefined);
    await expect(store.withdraw(t, ME.email)).rejects.toThrow(/1개를 지우지 못했습니다/);
    expect((await store.mySubmission(t, ME.email))!.files.map((f) => f.id)).toEqual([locked]);
  });

  it('T63 두 탭에서 동시에 취소: 기록이 이미 지워졌어도(404) 성공으로 본다', async () => {
    const { g, store, t } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    g.hook = (op, id) => {
      if (op === 'delete' && id === `${DIR}/${subFile('a@x.kr')}`) {
        delete g.files[id];
        return err(404);
      }
      return undefined;
    };
    const w = await store.withdraw(t, ME.email);
    expect(statusOf(w as ITrainState, 'a@x.kr')).toBe('missing');
  });

  it('T64 대문자 이메일로 내도 소문자 기록으로 하나만 생긴다', async () => {
    const { g, store, t } = await made();
    await store.submit(t, { ...ME, email: 'A@X.KR' }, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    await store.submit(t, ME, [{ name: 'b.pdf', data: buf('b') }], 'replace');
    expect(Object.keys(g.files).filter((p) => p.indexOf(`${DIR}/제출 `) === 0)).toEqual([`${DIR}/${subFile('a@x.kr')}`]);
  });
});

describe('저장소: 담당자 확인', () => {
  const sent = async (): Promise<{ g: G; store: TrainingStore; t: ITraining; seen: string }> => {
    const { g, store } = setup();
    const c = await store.create(T());
    const r = await store.submit(c.t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    return { g, store, t: c.t, seen: r.state.subs[0].at };
  };

  it('T65 화면에서 본 뒤 선생님이 다시 냈으면 확인하지 않고 새로 읽은 상태를 준다', async () => {
    const { store, t, seen } = await sent();
    await store.submit(t, ME, [{ name: 'b.pdf', data: buf('b') }], 'replace');
    await expect(store.review(t, ME.email, 'ok', '김', '', seen)).rejects.toMatchObject({ changed: true });
  });

  it("T66 두 담당자가 동시에 '확인'·'다시 요청'을 눌러도 둘 다 사라지지 않고 나중 것이 남는다", async () => {
    const { g, store, t, seen } = await sent();
    // 담당자 A가 '확인'을 쓰고 '다시' 파일을 지우려는 순간, B가 '다시 요청'을 씀
    let once = true;
    g.hook = (op, id) => {
      if (once && op === 'get' && id === `${DIR}/다시 a@x.kr.json`) {
        once = false;
        g.putJson(id, { by: 'B', reason: '흐림' });
      }
      return undefined;
    };
    const s = await store.review(t, ME.email, 'ok', 'A', '', seen);
    expect(statusOf(s, 'a@x.kr')).toBe('redo');
  });

  it('T67 확인 지우기: 확인·다시 요청 모두 지워 제출로 돌아간다', async () => {
    const { store, t, seen } = await sent();
    await store.review(t, ME.email, 'ok', 'A', '', seen);
    const s = await store.review(t, ME.email, undefined, 'A');
    expect(statusOf(s, 'a@x.kr')).toBe('submitted');
  });

  it('T68 제출을 취소한 분에게 다시 요청하면 그사이 바뀌었다고 알린다', async () => {
    const { store, t, seen } = await sent();
    await store.withdraw(t, ME.email);
    await expect(store.review(t, ME.email, 'redo', 'A', '흐림', seen)).rejects.toMatchObject({ changed: true });
  });
});

describe('저장소: 제목 바꾸기', () => {
  const two = async (): Promise<{ g: G; store: TrainingStore; t: ITraining; folder: string }> => {
    const { g, store } = setup();
    const c = await store.create(T());
    const r = await store.submit(c.t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    await store.review(c.t, ME.email, 'ok', '김', '', r.state.subs[0].at);
    return { g, store, t: c.t, folder: c.t.folderId as string };
  };

  it('T69 제목을 바꿔 파일 이름·기록을 고쳐도 확인 완료가 제출로 떨어지지 않는다', async () => {
    const { g, store, t, folder } = await two();
    const nt = { ...t, title: '새 연수' };
    const r = await store.renameCerts(nt, t.title);
    expect(r.failed).toBe(0);
    expect(certNames(g, folder)).toEqual(['최나상_새 연수.pdf']);
    expect((await store.mySubmission(nt, ME.email))!.files[0].name).toBe('최나상_새 연수.pdf');
    expect(statusOf((await store.reload(nt)) as ITrainState, 'a@x.kr')).toBe('ok');
  });

  it('T69-1 담당자가 제목을 바꿔도 관리자가 확인한 담당자 본인 연수증이 제출로 떨어지지 않는다(R4D-3)', async () => {
    const { g, store, t, folder } = await two();
    store.reviewers = () => ['boss@x.kr', ME.email];
    // 확인 파일은 관리자가 썼고, 지금 고치는 분은 담당자 본인(ME)
    const item = g.item.bind(g);
    const by: { [p: string]: string } = {};
    g.item = (p, isFolder) => ({ ...item(p, isFolder), lastModifiedBy: { user: { email: by[p] || ME.email } } }) as never;
    Object.keys(g.files).forEach((p) => /확인 /.test(p) && (by[p] = 'boss@x.kr'));
    const put = g.put.bind(g);
    g.put = (p, data) => {
      delete by[p];
      return put(p, data);
    };
    expect(statusOf((await store.reload(t)) as ITrainState, ME.email)).toBe('ok');
    const nt = { ...t, title: '새 연수' };
    await store.renameCerts(nt, t.title, 'A@x.kr');
    const s = (await store.reload(nt)) as ITrainState;
    expect(statusOf(s, ME.email)).toBe('ok');
    expect(s.untrustedReviews).toBeUndefined();
    // 파일 이름은 바뀌고, 제출 기록의 파일 번호는 그대로라 열린다
    expect(certNames(g, folder)).toEqual(['최나상_새 연수.pdf']);
  });

  it('T70 이름을 바꾸는 사이 선생님이 다시 낸 기록은 옛 기록으로 덮지 않는다(eTag)', async () => {
    const { g, store, t } = await two();
    const rel = `${DIR}/${subFile('a@x.kr')}`;
    let once = true;
    g.hook = (op, id) => {
      if (once && op === 'put' && id === rel) {
        once = false;
        g.putJson(rel, { email: 'a@x.kr', name: '최나상', files: [{ id: 'new', name: '새 파일.pdf', size: 1 }], at: '' });
      }
      return undefined;
    };
    await store.renameCerts({ ...t, title: '새 연수' }, t.title);
    expect(g.json<{ files: { id: string }[] }>(rel).files.map((f) => f.id)).toEqual(['new']);
  });

  it('T71 연수증 파일 목록을 못 읽으면 조용히 넘어가지 않고 알린다', async () => {
    const { g, store, t, folder } = await two();
    g.hook = (op, id) => (op === 'list' && id === folder ? err(503) : undefined);
    const r = await store.renameCerts({ ...t, title: '새 연수' }, t.title);
    expect(r.listFailed).toBe(true);
  });

  it('T72 폴더 이름을 못 바꿔도(423) 파일 이름은 바꾼다', async () => {
    const { g, store, t, folder } = await two();
    g.hook = (op, id) => (op === 'patch' && id === folder ? err(423) : undefined);
    const r = await store.renameCerts({ ...t, title: '새 연수' }, t.title);
    expect(r.folderFailed).toBe(true);
    expect(certNames(g, folder)).toEqual(['최나상_새 연수.pdf']);
  });

  it('T73 못 쓰는 글자만 다른 제목(연수? → 연수/)이면 파일은 그대로', async () => {
    const { g, store, folder } = await two();
    const t2 = { ...T(), title: '연수?' };
    const r = await store.renameCerts({ ...t2, folderId: folder, title: '연수/' }, '연수?');
    expect(r.failed).toBe(0);
    expect(certNames(g, folder)).toEqual(['최나상_교원 성인지 연수.pdf']);
  });
});

describe('저장소: 목록 캐시', () => {
  it('T74 연수증을 낸 뒤에는 처음 화면 캐시가 옛 목록(미제출)을 주지 않는다', async () => {
    const { store } = setup();
    const c = await store.create(T());
    await store.listCached(2026);
    await store.submit(c.t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    const r = await store.listCached(2026);
    expect(statusOf(r.items[0], 'a@x.kr')).toBe('submitted');
  });

  it('T75 목록 읽기가 실패하면 실패를 캐시에 남기지 않는다', async () => {
    const { g, store } = setup();
    await store.create(T());
    g.hook = (op) => (op === 'list' ? err(503) : undefined);
    await expect(store.listCached(2026)).rejects.toThrow();
    g.hook = undefined;
    expect((await store.listCached(2026)).items.length).toBe(1);
  });

  it('T76 연수를 지우면 캐시에서도 빠진다', async () => {
    const { store } = setup();
    const c = await store.create(T());
    await store.listCached(2026);
    await store.remove(c.t);
    expect((await store.listCached(2026)).items).toEqual([]);
  });
});

// ============================================================ 예약 알림 목록

class RG {
  items: { id: string; fields: { [k: string]: unknown } }[] = [];
  n = 1;
  calls = 0;
  failDelete?: number;
  async getSiteId(): Promise<string> {
    this.calls++;
    return 'S';
  }
  async getList(): Promise<{ id: string; webUrl: string }> {
    return { id: 'L', webUrl: '' };
  }
  async addListItem(_s: string, _l: string, fields: { [k: string]: unknown }): Promise<void> {
    this.items.push({ id: String(this.n++), fields });
  }
  async call<X>(method: string, path: string): Promise<X> {
    if (method === 'GET') {
      const m = /NotifyDate eq '([^']+)'/.exec(path);
      return { value: this.items.filter((i) => !m || i.fields.NotifyDate === m[1]) } as unknown as X;
    }
    if (method === 'DELETE') {
      if (this.failDelete) throw err(this.failDelete);
      const id = path.split('/items/')[1];
      this.items = this.items.filter((i) => i.id !== id);
    }
    return undefined as unknown as X;
  }
}

describe('예약 알림 목록', () => {
  const mk = (): { g: RG; r: TrainingReminders } => {
    const g = new RG();
    return { g, r: new TrainingReminders(g as unknown as never, { siteUrl: 'https://x' } as never) };
  };

  it('T77 지울 날이 없으면 목록을 열지 않는다(목록이 없거나 권한이 없어도 오류 없음)', async () => {
    const { g, r } = mk();
    expect(await r.clear('tr1', [])).toBe(0);
    expect(g.calls).toBe(0);
  });

  it('T77-1 한 줄이라도 못 지우면(429 등) 나머지는 지우고 오류를 낸다: 부른 화면이 독촉이 갈 수 있다고 알리게(R3G-2)', async () => {
    const { g, r } = mk();
    await r.add({ trainingId: 'tr1', email: 'a@x.kr', date: '2026-12-18', html: '', sender: '', name: '' });
    await r.add({ trainingId: 'tr1', email: 'b@x.kr', date: '2026-12-18', html: '', sender: '', name: '' });
    const real = g.call.bind(g);
    g.call = (async (m: string, p: string) => {
      if (m === 'DELETE' && g.items.length === 2 && p.indexOf(`/items/${g.items[0].id}`) > 0) throw err(429);
      return real(m, p);
    }) as typeof g.call;
    await expect(r.clear('tr1', ['2026-12-18'])).rejects.toMatchObject({ status: 429 });
    expect(g.items).toHaveLength(1);
    expect(await r.clear('tr1', ['2026-12-18'])).toBe(1);
  });

  it('T78 그사이 흐름이 보냈거나 지워서 404면 지운 것으로 센다', async () => {
    const { g, r } = mk();
    await r.add({ trainingId: 'tr1', email: 'a@x.kr', date: '2026-12-18', html: '', sender: '', name: '' });
    g.failDelete = 404;
    expect(await r.clear('tr1', ['2026-12-18'])).toBe(1);
  });

  it('T79 다른 연수·다른 분·보낸 것은 지우지 않는다(대문자 이메일도 같은 분)', async () => {
    const { g, r } = mk();
    await r.add({ trainingId: 'tr1', email: 'A@x.kr', date: '2026-12-18', html: '', sender: '', name: '' });
    await r.add({ trainingId: 'tr1', email: 'b@x.kr', date: '2026-12-18', html: '', sender: '', name: '' });
    await r.add({ trainingId: 'tr2', email: 'a@x.kr', date: '2026-12-18', html: '', sender: '', name: '' });
    g.items.push({ id: '99', fields: { Title: '연수|tr1|a@x.kr', NotifyDate: '2026-12-18', Sent: true } });
    expect(await r.clear('tr1', ['2026-12-18'], 'a@X.kr')).toBe(1);
    expect(g.items.map((i) => i.fields.Title).sort()).toEqual(['연수|tr1|a@x.kr', '연수|tr1|b@x.kr', '연수|tr2|a@x.kr']);
  });

  it('T80 이메일이 빈 제목·다른 기능 제목은 연수 독촉으로 보지 않는다', () => {
    expect(parseTrainRemind('연수|tr1|')).toBeUndefined();
    expect(parseTrainRemind('당번|tr1|a@x.kr')).toBeUndefined();
    expect(parseTrainRemind(undefined)).toBeUndefined();
  });
});

describe('기타', () => {
  it('T81 확인 파일 이름은 이메일 대소문자와 관계없이 하나', () => {
    expect(okFile('A@X.kr')).toBe(okFile('a@x.KR'));
  });
});

describe('3회차 검토', () => {
  it('T82 2월에 지난 학년도로 등록한 3월 마감 연수는 새 학년도 목록에도 보인다(마감한 것·2월 마감은 빼고)', async () => {
    const { store } = setup();
    await store.create(T({ id: 'feb', year: 2025, end: '2026-03-10', title: '신학기 연수' }));
    await store.create(T({ id: 'old', year: 2025, end: '2026-02-20', title: '지난 연수' }));
    await store.create(T({ id: 'shut', year: 2025, end: '2026-03-12', title: '마감한 연수', closed: true }));
    await store.create(T({ id: 'now', year: 2026, end: '2026-04-01', title: '올해 연수' }));
    const r = await store.listOpen(2026);
    expect(r.items.map((x) => x.t.id).sort()).toEqual(['feb', 'now']);
  });
});

describe('2회차 g4: 시작 전 제출·바꿔 내기·확인 뒤 취소', () => {
  const made = async (o: Partial<ITraining> = {}): Promise<{ g: G; store: TrainingStore; t: ITraining; folder: string }> => {
    const { g, store } = setup();
    const c = await store.create(T(o));
    return { g, store, t: c.t, folder: c.t.folderId as string };
  };

  it('U-24 시작일 전에는 저장소도 제출을 막는다(시작일을 비운 연수는 미리 낼 수 있음)', async () => {
    expect(submitOpen({ start: '2099-03-02' }, '2026-12-10')).toBe(false);
    expect(submitOpen({ start: '' }, '2026-12-10')).toBe(true);
    const { g, store, t, folder } = await made({ start: '2099-03-02', end: '2099-03-20' });
    await expect(store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace')).rejects.toThrow(NOT_STARTED_MSG(t));
    expect(certNames(g, folder)).toEqual([]);
  });

  it('U-26 바꿔 내기 중 실패하면 옛 연수증·기록이 그대로 남는다', async () => {
    const { g, store, t, folder } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('OLD') }], 'replace');
    const old = `${folder}/${certFileName(ME.label, t.title, 'pdf', 0)}`;
    // 두 번째 파일을 올리다 실패
    g.hook = (op, id) => (op === 'upload' && id.indexOf('_3.') >= 0 ? err(500) : undefined);
    await expect(store.submit(t, ME, [{ name: 'b.pdf', data: buf('N1') }, { name: 'c.pdf', data: buf('N2') }], 'replace')).rejects.toBeTruthy();
    expect(certNames(g, folder)).toEqual([old.slice(folder.length + 1)]);
    expect(new TD().decode(g.files[old].data)).toBe('OLD');
    g.hook = undefined;
    // 성공하면 옛 파일을 지우고 이름 규칙대로 되돌린다
    const r = await store.submit(t, ME, [{ name: 'b.pdf', data: buf('NEW') }], 'replace');
    expect(r.sub.files.map((f) => f.name)).toEqual([certFileName(ME.label, t.title, 'pdf', 0)]);
    expect(new TD().decode(g.files[old].data)).toBe('NEW');
  });

  it('U-27 담당자가 확인한 연수증은 취소할 수 없다', async () => {
    const { store, t } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    await store.review(t, ME.email, 'ok', '담당', '', undefined, { email: 'm@x.kr', role: 'manager' });
    await expect(store.withdraw(t, ME.email)).rejects.toThrow(WITHDRAW_AFTER_OK_MSG);
  });

  it('U-29 자기 연수증은 스스로 확인할 수 없다', async () => {
    const { store, t } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    await expect(store.review(t, ME.email, 'ok', '나', '', undefined, { email: ME.email, role: 'manager' })).rejects.toThrow();
  });
});
