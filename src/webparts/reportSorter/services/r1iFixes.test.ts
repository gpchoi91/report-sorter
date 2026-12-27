/**
 * 1회차 점검에서 고친 것(바탕 저장·관리대장·확인서·안내 글). 가짜 SharePoint만 쓰고 학교 시스템에는 닿지 않는다. 이름은 지어낸 값.
 *  COR-1  방금 저장한 JSON을 곧바로 다시 고쳐도 앞에 저장한 것이 남는다
 *  COR-2  원드라이브가 없는 선생님께 할 일을 그대로 보인다
 *  COR-4  휴대폰 Teams 앱에서도 내려받기 안내
 *  NYR-1·VOL-2  명단이 아직 지난 학년도면 기록도 그 학년도
 *  VOL-1·4·5  관리대장 학년도, 빠지는 학생, 확인서에서 읽지 못한 쪽
 */
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import * as fs from 'fs';
import * as path from 'path';
import JSZip from 'jszip';
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

import { rosterYearFor } from './clubRoster';
import { APP_WEB_URL, downloadHint, inTeamsDesktop } from './download';
import { Graph, friendlyError } from './graph';
import { handoverFacts } from './handoverDoc';
import { rosterRecordYearOf } from './myClass';
import { CARRY_FILE, decideCarry } from './photoCarry';
import { PW_GRANT_FILE } from './pwGrant';
import { PW_DAILY } from './pwGrantStore';
import { PW_RUNBOOK_NAME } from './pwGrantRunbook';
import { NoOneDriveError } from './savedMsgs';
import { readJsonTagged, updateJson } from './store';
import { ttFileName } from './ttStore';
import { IVol } from './volunteer';
import { certSkips } from './volunteerCert';
import { IRegStudent, fillRegister, registerStudents } from './volunteerRegister';
import { VolunteerStore } from './volunteerStore';
import { YEAR_STEPS, stepBrief } from './yearChecklist';

// ---------------------------------------------------------------- 저장한 직후 옛 내용을 주는 가짜 SharePoint

const bytes = (t: string): ArrayBuffer => {
  const u = new NodeTextEncoder().encode(t);
  const out = new ArrayBuffer(u.length);
  new Uint8Array(out).set(u);
  return out;
};
const textOf = (b: unknown): string => new NodeTextDecoder().decode(new Uint8Array(b as ArrayBuffer));
const reply = (status: number, body: unknown, raw?: ArrayBuffer): Response =>
  ({
    ok: status < 300,
    status,
    statusText: '',
    headers: { get: (k: string) => (k === 'Content-Type' ? (raw ? 'application/octet-stream' : 'application/json') : null) },
    json: async () => body,
    text: async () => JSON.stringify(body),
    arrayBuffer: async () => raw || new ArrayBuffer(0)
  }) as unknown as Response;

class LagDrive {
  public files: { [key: string]: { id: string; vers: string[] } } = {};
  /** 내려받기가 앞 판 내용을 줄 횟수(올릴 때마다 lagEach로) */
  public lag = 0;
  public lagEach = 1;
  public size = true;
  public downloads = 0;
  /** 다른 사람이 저장 */
  public other(end: string, v: unknown): void {
    const k = Object.keys(this.files).filter((x) => x.slice(-end.length) === end)[0];
    this.files[k].vers.push(JSON.stringify(v));
    this.lag = this.lagEach;
  }
  public json(end: string): any { // eslint-disable-line @typescript-eslint/no-explicit-any
    const k = Object.keys(this.files).filter((x) => x.slice(-end.length) === end)[0];
    return k && JSON.parse(this.files[k].vers[this.files[k].vers.length - 1]);
  }
  private meta(f: { id: string; vers: string[] }): object {
    return { id: f.id, name: 'x', webUrl: '', eTag: `"${f.id},${f.vers.length}"`, ...(this.size ? { size: bytes(f.vers[f.vers.length - 1]).byteLength } : {}) };
  }
  public fetch = async (url: unknown, init?: RequestInit): Promise<Response> => {
    const p = decodeURIComponent(String(url).replace('https://graph.microsoft.com/v1.0', '')).split('?')[0];
    const put = ((init && init.method) || 'GET') === 'PUT';
    const m = /items\/(f\d+)(\/content)?$/.exec(p);
    if (m) {
      const f = Object.keys(this.files).map((k) => this.files[k]).filter((x) => x.id === m[1])[0];
      if (put) {
        const want = ((init && init.headers) as { [k: string]: string })['If-Match'];
        if (want && want !== `"${f.id},${f.vers.length}"`) return reply(412, { error: { code: 'x', message: 'x' } });
        f.vers.push(textOf(init!.body));
        this.lag = this.lagEach;
        return reply(200, this.meta(f));
      }
      if (!m[2]) return reply(200, this.meta(f));
      this.downloads++;
      const old = this.lag > 0 && f.vers.length > 1;
      if (this.lag > 0) this.lag--;
      return reply(200, {}, bytes(f.vers[f.vers.length - (old ? 2 : 1)]));
    }
    const key = p.replace(/:\/content$/, '');
    if (put) {
      this.files[key] = { id: `f${Object.keys(this.files).length + 1}`, vers: [textOf(init!.body)] };
      return reply(201, this.meta(this.files[key]));
    }
    return this.files[key] ? reply(200, this.meta(this.files[key])) : reply(404, { error: { code: 'itemNotFound', message: 'x' } });
  };
}

describe('COR-1 방금 저장한 JSON을 곧바로 다시 고치기', () => {
  const real = global.fetch;
  let d: LagDrive;
  let g: Graph;
  const loc = { driveId: 'd', folderId: 'cfg' };
  beforeEach(() => {
    d = new LagDrive();
    global.fetch = d.fetch as unknown as typeof global.fetch;
    g = new Graph({ getToken: async () => 'a.b.c' });
  });
  afterEach(() => {
    global.fetch = real;
  });
  const add = (id: string) => (cur: { l: string[] } | undefined): { l: string[] } => ({ l: (cur ? cur.l : []).concat(id) });

  it('저장 직후 서버가 옛 내용을 줘도 이어서 고친 것이 모두 남는다', async () => {
    for (const id of ['A', 'B', 'C', 'D']) await updateJson(g, loc, 'x.json', add(id));
    expect(d.json('x.json')).toEqual({ l: ['A', 'B', 'C', 'D'] });
  });
  it('봉사활동 ‘넣었어요’를 이어 눌러도 앞 표시가 남는다', async () => {
    const st = new VolunteerStore(g, loc, 'd', 2026);
    const mark = { '10401': { at: 'x', n: '한가온', sig: { h: 1 } } } as never;
    for (const id of ['A', 'B', 'C']) await st.changeClass('1-4', (c) => ({ ...c, put: { ...c.put, [id]: mark } }));
    expect(Object.keys((await st.cls('1-4')).put)).toEqual(['A', 'B', 'C']);
  });
  it('다른 분이 방금 저장한 판의 내용이 옛것이면(크기가 다름) 다시 받아 그 위에 고친다', async () => {
    await updateJson(g, loc, 'x.json', add('A'));
    d.other('x.json', { l: ['A', '다른 선생님'] });
    await updateJson(g, loc, 'x.json', add('B'));
    expect(d.json('x.json')).toEqual({ l: ['A', '다른 선생님', 'B'] });
  });
  it('내가 올린 뒤 다른 분이 고쳤으면 내가 올린 내용을 쓰지 않고 새로 받는다. 크기가 맞으면 한 번만 받는다', async () => {
    await updateJson(g, loc, 'x.json', add('A'));
    d.lagEach = 0;
    d.other('x.json', { l: ['다른 분'] });
    d.downloads = 0;
    expect((await readJsonTagged(g, loc, 'x.json')).value).toEqual({ l: ['다른 분'] });
    expect(d.downloads).toBe(1);
  });
  it('사진 옮기기 확인을 이어 눌러도 앞 확인이 남는다', async () => {
    const at = { driveId: 'd', path: '설정/02. 학생 사진/2027' };
    const pair = (n: number): object => ({ a: `1010${n}`, an: `가상${n}`, b: `2010${n}`, bn: `가상${n}`, ask: true });
    // 폴더 이름은 코드가 정하므로 처음 한 번 파일을 만들 때 그 경로를 그대로 쓴다
    const { photoYearPath } = await import('./studentPhotos');
    await updateJson(g, { ...at, path: photoYearPath(2027) }, CARRY_FILE, () => ({ v: 1, from: 2026, to: 2027, at: 'x', pairs: [pair(1), pair(2), pair(3)] }));
    await decideCarry(g, 'd', 2027, ['20101'], true);
    await decideCarry(g, 'd', 2027, ['20102'], false);
    const f = await decideCarry(g, 'd', 2027, ['20103'], true);
    expect(f!.pairs.map((p) => [!!p.ask, !!p.no])).toEqual([[false, false], [true, true], [false, false]]);
    expect(d.json(CARRY_FILE).pairs).toEqual(f!.pairs);
    expect(await decideCarry(g, 'd', 2028, ['20101'], true)).toBeUndefined();
  });
});

describe('COR-2·COR-4 안내', () => {
  it('원드라이브가 없으면 할 일을 그대로 보인다', () => {
    expect(friendlyError(new NoOneDriveError())).toBe('내 OneDrive가 아직 없습니다. office.com에서 OneDrive를 한 번 열어 만든 뒤 다시 해 주세요.');
  });
  it('휴대폰 Teams 앱에서도 내려받기 안내가 붙고, 휴대폰 앱이라고 적는다', () => {
    const phone = 'Mozilla/5.0 (Linux; Android 15; wv) AppleWebKit/537.36 Chrome/130 Mobile Safari/537.36 TeamsMobile-Android/1416';
    expect(inTeamsDesktop(phone)).toBe(true);
    expect(downloadHint(APP_WEB_URL, phone)).toContain('Teams 휴대폰 앱이 내려받기를 막았을 수');
    expect(inTeamsDesktop('Mozilla/5.0 (Linux; Android 15) Chrome/130 Mobile Safari/537.36')).toBe(false);
    expect(downloadHint(APP_WEB_URL, 'Teams/24.1')).toContain('Teams 데스크톱 앱이');
  });
});

describe('NYR-1·VOL-2 반 기록의 학년도', () => {
  const at = (rosterYear: number | undefined, now: Date): number => rosterRecordYearOf(rosterYearFor({ settings: {}, rosterYear }, now));
  it('3월에 명단이 아직 지난 학년도 것이면 지난 학년도, 바꾸면 새 학년도', () => {
    expect(at(2026, new Date(2027, 1, 28))).toBe(2026);
    expect(at(2026, new Date(2027, 2, 3))).toBe(2026);
    expect(at(2027, new Date(2027, 2, 3))).toBe(2027);
    expect(at(2027, new Date(2027, 1, 25))).toBe(2027);
  });
  it('짐작뿐이면(명단 학년도를 알 수 없음) 지금 학년도 그대로', () => {
    expect(at(undefined, new Date(2027, 2, 3))).toBe(2027);
  });
  it('봉사활동과 우리 반(자리표·학생 정보·출결)이 같은 학년도를 쓴다', () => {
    const src = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');
    expect(src('useVolunteer.ts')).toContain('const year = rosterRecordYearOf(rosterYearFor(data));');
    expect(src('MyClassView.tsx')).toContain('const year = rosterRecordYearOf(ry);');
    // 그 학년도 반 파일을 지난 학년도로 보고 관리자만 열게 잠그지 않는다
    expect(src('AdminMyClass.tsx')).toContain('useClassFileLock(props, rosterRecordYearOf(ry), rosterStale !== undefined, uploads)');
  });
});

describe('봉사활동 관리대장·확인서', () => {
  const vol = (o: Partial<IVol>): IVol =>
    ({ id: 'v', name: '급식 도우미', at: 'x', by: { name: '김담당', email: 'me@school.kr' }, kind: '학교', from: '2026-05-02', to: '', hours: 4, place: '학교', what: '배식', area: '', fixedAt: 'x', students: [], ...o }) as IVol;
  it('VOL-1 활동 이름 속 학년도는 그대로 두고 제목의 학년도만 바꾼다(두 양식 모두)', async () => {
    const students: IRegStudent[] = [{ num: 7, name: '김가상', acts: [{ name: '2027학년도 신입생 맞이', from: '2027-02-10', to: '2027-02-10', place: '학교', kind: '학교', what: '안내', h: 3 }] }];
    for (const kind of ['class', 'page'] as const) {
      const f = await fillRegister({ year: 2026, grade: 1, cls: 4, teacher: '민하늬', students }, kind);
      const xml = await (await JSZip.loadAsync(f.data)).file('Contents/section0.xml')!.async('string');
      expect(xml).toContain('2027학년도 신입생 맞이');
      expect(xml).not.toContain('2026학년도 신입생 맞이');
      expect(xml).toContain('2026학년도');
    }
  });
  it('VOL-4 명단과 번호·이름이 맞지 않아 빠지는 학생을 알려 준다(확정된 활동, 우리 반만)', () => {
    const roster = [{ id: '10407', name: '김새롬' }, { id: '10408', name: '나나래' }];
    const s = [{ id: '10407', name: '김가상' }, { id: '10408', name: '나나래' }, { id: '10501', name: '딴반' }];
    const r = registerStudents([vol({ students: s }), vol({ id: 'w', name: '도서관', students: s, hours: 2 }), vol({ id: 'z', students: s, fixedAt: undefined })], '1-4', roster);
    expect(r.gone).toEqual([{ num: 7, name: '김가상', acts: [{ name: '급식 도우미', h: 4 }, { name: '도서관', h: 2 }] }]);
    expect(r.students[0].acts).toHaveLength(0);
    expect(r.students[1].acts).toHaveLength(2);
  });
  it('VOL-5 표를 못 찾은 쪽과 읽지 않은 쪽을 글로', () => {
    const pages = Array.from({ length: 8 }, () => ({ rows: [] }));
    expect(certSkips({ pages, ocr: true })).toEqual([]);
    expect(certSkips({ pages, ocr: true, noTable: [], total: 8 })).toEqual([]);
    expect(certSkips({ pages, ocr: true, noTable: [3, 5], total: 12 })).toEqual(['3, 5쪽에서는 표를 찾지 못했습니다.', '8쪽까지만 읽었습니다(모두 12쪽).']);
    expect(certSkips({ pages, ocr: true, noTable: [3] }, '2반.pdf')).toEqual(['2반.pdf: 3쪽에서는 표를 찾지 못했습니다.']);
    // 읽기 도구(웹에만, 여기서 돌릴 수 없음)가 그 값을 담는다
    const web = fs.readFileSync(path.join(__dirname, '../../../../web/certReaders.ts'), 'utf8');
    expect(web).toContain('noTable.push(i + 1)');
    expect(web).toContain('total: doc.numPages');
  });
});

describe('NYR-2·NYR-6 새 학년도 체크리스트·인수인계 문서', () => {
  const step = (id: string): (typeof YEAR_STEPS)[0] => YEAR_STEPS.filter((s) => s.id === id)[0];
  it('명단을 바꾸기 전에 출결 기록을 받아 두라고 하고, 반 파일이 있어야 기록이 남는다고 적는다', () => {
    expect((step('rosterStudents').cautions || []).join('\n')).toContain('출결 기록에서 ‘전체’를 고르고 ‘엑셀로 받기’');
    expect((stepBrief(step('rosterStudents')).key || []).join('\n')).toContain('출결 기록도 엑셀로 받아 두라고');
    expect((step('studentDetails').cautions || []).join('\n')).toContain('반마다 파일이 있어야 담임이 출결 기록을 남길 수 있으니');
    expect((stepBrief(step('studentDetails')).key || []).join('\n')).toContain('출결 기록');
  });
  it('인수인계 문서에 출결 기록·학생 비밀번호 변경 권한·시간표 짜기 초안 자리가 있다', () => {
    const facts = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' });
    const of = (label: string): string => facts.filter((f) => f.label === label)[0].value;
    expect(of('출결 기록 저장 위치')).toContain('‘출결’ 시트');
    for (const t of [PW_GRANT_FILE, PW_RUNBOOK_NAME, PW_DAILY]) expect(of('학생 비밀번호 변경 권한')).toContain(t);
    expect(of('시간표 짜기 초안')).toContain(ttFileName());
  });
});
