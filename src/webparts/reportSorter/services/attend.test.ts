jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import * as util from 'util';
import JSZip from 'jszip';
import { ATTEND_LIVE, ATTEND_SHEET, IAttend, attendExport, attendOpen, attendProblem, attendRows, doctorNote, missedPeriods, proofState, putAttend, readAttendRows, schoolDays, spanText } from './attend';
import { attendFileName, blankForm, fillAttendDoc, periodTexts, schoolYearOf } from './attendDocs';
import { attendLogOf, saveAttendLog } from './attendStore';
import { SEAL_FILE } from './hwpxSeal';
import { DetailOk, detailBook, readDetailBook } from './myClassStore';
import { setAppEnv } from './env';
import { guideDef, tabDefs } from './guides';
import { ISavedSeal, clearPaper, loadSeal, mySealFor, removeSeal, saveSeal } from './sealStore';
import { fillRegister } from './volunteerRegister';
import { loadWorkbook } from './excelSplit';
import { Graph } from './graph';
import { badGraphUrl } from './graphRule.testkit';
import { readDetail, saveDetail } from './myClassStore';

const G = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!G.TextEncoder) G.TextEncoder = util.TextEncoder;
if (!G.TextDecoder) G.TextDecoder = util.TextDecoder;
jest.setTimeout(30000);

// 이름은 모두 지어낸 것, 직인은 1픽셀 그림
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const seal: ISavedSeal = { png: PNG, w: 200, h: 100, on: true, at: '' };
const base: IAttend = {
  key: 'k1', id: '10304', name: '노을찬', code: '질병', what: '조퇴', from: '2026-12-28', to: '2026-12-28', days: 1, p: 5, periods: [],
  reason: '감기로 병원 진료', proofs: ['진료확인서'], proofText: '', hows: ['전화'], howText: '', seen: '2026-12-28', wrote: '2026-12-28', got: false, told: 0, at: '2026-12-25'
};
const who = { grade: 1, cls: 3, num: 4, teacher: '봄가람' };
const open = async (d: ArrayBuffer): Promise<{ zip: JSZip; xml: string; hpf: string; text: string }> => {
  const zip = await JSZip.loadAsync(d);
  const xml = await zip.file('Contents/section0.xml')!.async('string');
  return { zip, xml, hpf: await zip.file('Contents/content.hpf')!.async('string'), text: xml.replace(/<hp:shapeComment>[^<]*<\/hp:shapeComment>/g, '').replace(/<\/hp:p>/g, '\n').replace(/<[^>]*>/g, '') };
};

describe('질병 신고서·출석인정 신고서 채우기', () => {
  it('질병 조퇴: 고른 칸만 채우고 학생·보호자 도장 자리는 비워 둔다', async () => {
    const { zip, xml, hpf, text } = await open(await fillAttendDoc(base, who));
    expect(Object.keys(zip.files)[0]).toBe('mimetype');
    expect(text).toContain('질병(□결석 □지각 ☑조퇴 □결과) 신고서');
    expect(text).toContain('조퇴를 하였기에');
    expect(text).toContain('성명 :  노을찬');
    expect(text).toContain('2026년 12월 28일 ( 5 )교시부터');
    expect(text).toContain('☐ 결석');
    expect(text).toContain('☑ 조퇴');
    expect(text).toContain('☑ 진료확인서');
    expect(text).toContain('□ 진단서');
    expect(text).toContain('☑ 전화');
    expect(text).toContain('담임교사   봄가람   (인)');
    expect(text).toContain('학  생 :    노을찬     (인)');
    expect(text).toMatch(/보호자 : +\(인\)/);
    expect(xml).not.toContain('linesegarray');
    // 직인이 없으면 그림도 없다. 만든 이 정보도 없다
    expect(xml).not.toContain('<hp:pic ');
    expect(hpf).toContain('<opf:meta name="lastsaveby" content="text"/>');
    expect(zip.file(SEAL_FILE)).toBeNull();
    expect(zip.file('Preview/PrvImage.png')).toBeNull();
  });
  it('출석인정 결석: 사유·증빙 글, 담임 이름과 직인', async () => {
    const a = { ...base, code: '출석인정' as const, what: '결석' as const, from: '2026-12-21', to: '2026-12-22', days: 2, reason: '감염병 <확진>', proofText: '진료확인서', wrote: '2026-12-23' };
    const { zip, xml, hpf, text } = await open(await fillAttendDoc(a, { ...who, seal }));
    expect(text).toContain('출석인정(☑결석');
    expect(text).toContain('2026년 12월 21일  ~  12월 22일 ( 2 일간 )');
    expect(xml).toContain('감염병 &lt;확진&gt;');
    expect(text).toContain('2026년 12월 23일');
    expect(text).toContain('담임 :   봄가람   (인)');
    expect((xml.match(/<hp:pic /g) || []).length).toBe(1);
    expect(xml).toMatch(/<hp:pic [\s\S]*?binaryItemIDRef="seal1"[\s\S]*?<\/hp:pic><hp:t>담임 :/);
    expect(hpf).toContain(`href="${SEAL_FILE}" media-type="image/png"`);
    expect((await zip.file(SEAL_FILE)!.async('base64'))).toBe(PNG);
    // 가로로 긴 직인은 비율을 지킨다
    expect(xml).toContain('<hp:sz width="3118" widthRelTo="ABSOLUTE" height="1559"');
  });
  it('기타 서류·방법은 괄호 안에, 결과는 여러 교시', async () => {
    const { text } = await open(await fillAttendDoc({ ...base, what: '결과', periods: [3, 2], proofs: ['기타', '약봉투'], proofText: '영수증', hows: ['기타'], howText: '문자' }, who));
    expect(text).toContain('( 2, 3 )교시');
    expect(text).toContain('☑ 기타( 영수증 )');
    expect(text).toContain('☑ 약제비 계산서가 인쇄된 약봉투');
    expect(text).toContain('☑ 기타( 문자 )');
    expect(text).toContain('결과를 하였기에');
  });
  it('해가 바뀌면 연도도 바뀐다: 2027년 1·2월, 3월, 해를 넘긴 결석', async () => {
    expect([schoolYearOf('2027-01-05'), schoolYearOf('2027-02-28'), schoolYearOf('2027-03-02')]).toEqual([2026, 2026, 2027]);
    for (const [d, form] of [['2027-01-05', '2026서식'], ['2027-02-10', '2026서식'], ['2027-03-02', '2027서식'], ['2028-05-08', '2028서식']]) {
      const y = d.slice(0, 4);
      for (const code of ['질병', '출석인정'] as const) {
        const { text } = await open(await fillAttendDoc({ ...base, code, from: d, to: d, seen: '', wrote: d }, who));
        expect(text).toContain(form);
        // 빈 날짜 칸을 포함해 모든 '○○○○년'이 그 해
        expect(Array.from(new Set(text.match(/\d{4}년/g)))).toEqual([`${y}년`]);
      }
    }
    const { text } = await open(await fillAttendDoc({ ...base, what: '결석', from: '2026-12-30', to: '2027-01-04', days: 3, wrote: '2027-01-05' }, who));
    expect(text).toContain('2026년 12월 30일  ~  2027년 1월 4일 ( 3 일간 )');
    expect(text).toContain('2027년 1월 5일');
  });
  it('빈 양식 두 개: 채우지 않고 연도만 받는 해로', async () => {
    for (const k of ['parent', 'trip'] as const)
      for (const [d, y] of [['2026-12-25', '2026'], ['2027-02-01', '2027'], ['2027-03-02', '2027']]) {
        const { zip, text, hpf } = await open(await blankForm(k, d));
        expect(Object.keys(zip.files)[0]).toBe('mimetype');
        expect(Array.from(new Set(text.match(/\d{4}년/g)))).toEqual([`${y}년`]);
        expect(text).toMatch(/\d{4}년\s+월\s+일/);
        expect(hpf).toContain('<opf:meta name="lastsaveby" content="text"/>');
      }
    expect((await open(await blankForm('trip', '2026-12-25'))).text).toContain('7일 이내');
  });
  it('파일 이름과 기간 글', () => {
    expect(attendFileName(base, who)).toBe('질병 신고서 1-3 4번 노을찬 12월 28일 조퇴.hwpx');
    expect(periodTexts({ ...base, what: '지각', p: 2 }).지각).toBe('2026년 12월 28일 ( 2 )교시까지');
    expect(periodTexts(base).결석).toBe('2026년    월    일  ~     월    일 (   일간 )');
  });
});

describe('봉사활동 관리대장에도 같은 직인', () => {
  const act = { name: '환경지킴이', from: '2026-04-03', to: '2026-04-03', place: '교내', kind: '학교', what: '정리', h: 2 };
  const reg = { year: 2026, grade: 1, cls: 3, teacher: '봄가람', students: [{ num: 1, name: '강이루', acts: [act] }, { num: 2, name: '고아람', acts: [act] }] };
  it('학생마다 한 쪽: 쪽마다 지도교사 자리에만, 그림 파일은 하나', async () => {
    const { zip, xml, hpf } = await open((await fillRegister({ ...reg, seal }, 'page')).data);
    const pics = xml.match(/<\/hp:pic><hp:t>[^<]*/g) || [];
    expect(pics).toHaveLength(2);
    pics.forEach((p) => expect(p).toContain('지도교사 서명'));
    expect(Array.from(new Set(xml.match(/<hp:pic id="\d+"/g)))).toHaveLength(2);
    expect(Object.keys(zip.files).filter((f) => f.indexOf('BinData') === 0 && !zip.files[f].dir)).toEqual([SEAL_FILE]);
    expect(hpf.split(SEAL_FILE).length - 1).toBe(1);
  });
  it('반 전체 한 표, 직인이 없으면 전과 같음', async () => {
    const on = await open((await fillRegister({ ...reg, seal }, 'class')).data);
    expect(on.xml).toMatch(/<\/hp:pic><hp:t>지도교사 성명/);
    const off = await open((await fillRegister(reg, 'class')).data);
    expect(off.xml).not.toContain('<hp:pic ');
    expect(off.hpf).not.toContain('seal1');
  });
});

describe('규칙', () => {
  it('날수는 평일에서 공휴일을 뺀다', () => {
    // 12/24(목) 12/25(성탄절) 12/28(월)
    expect(schoolDays('2026-12-24', '2026-12-28')).toEqual(['2026-12-24', '2026-12-28']);
    expect(schoolDays('2026-12-26', '2026-12-27')).toEqual([]);
    expect(schoolDays('2026-12-31', '2027-01-04')).toEqual(['2026-12-31', '2027-01-04']);
  });
  it('질병 결석 3일부터 소견서나 진단서, 하루 이틀은 지필고사 규칙만', () => {
    const sick = { ...base, what: '결석' as const };
    expect(doctorNote({ ...sick, days: 3 })!.level).toBe('need');
    expect(doctorNote({ ...sick, days: 3, proofs: ['진단서'] })!.level).toBe('ok');
    expect(doctorNote({ ...sick, days: 2 })!.text).toContain('지필고사');
    expect(doctorNote(base)).toBeUndefined();
    expect(doctorNote({ ...sick, code: '출석인정', days: 5 })).toBeUndefined();
    expect(proofState({ ...sick, days: 3 })!.text).toBe('소견서나 진단서 필요');
    expect(proofState({ ...sick, days: 3, got: true })!.level).toBe('ok');
    expect(proofState({ ...sick, code: '미인정' })).toBeUndefined();
  });
  it('알릴 교시: 지각은 그 교시까지 모두', () => {
    expect(missedPeriods({ what: '지각', p: 3, periods: [] })).toEqual([1, 2, 3]);
    expect(spanText({ ...base, what: '지각', p: 3 })).toBe('3교시까지');
    expect(attendProblem({ ...base, what: '결과' })).toContain('교시');
    expect(attendProblem({ ...base, what: '결석', days: 0 })).toContain('날수');
    expect(attendProblem(base)).toBeUndefined();
  });
});

describe("기록: 반 파일의 '출결' 시트", () => {
  const book = async (others: { name: string; rows: string[][] }[]): Promise<DetailOk> => {
    const buf = await detailBook([{ id: '10304', grade: 1, cls: 3, num: 4, name: '노을찬' }] as never, [{ date: '2026-12-01', id: '10304', name: '노을찬', kind: '진로', text: '상담', by: '봄가람' }] as never, { others });
    return { state: 'ok', item: { id: 'i' } as never, ...readDetailBook(await loadWorkbook('a.xlsx', buf)) } as DetailOk;
  };
  it('엑셀에 썼다 읽어도 그대로, 모르는 줄과 다른 시트는 남는다', async () => {
    const l = [base, { ...base, key: 'k2', what: '결과' as const, p: 1, periods: [2, 3], told: 3, got: true, from: '2026-11-02', to: '2026-11-02' }];
    const rows = attendRows({ list: l, rest: [] });
    rows.push(rows[0].map((_, i) => (i === 4 ? '손으로 적은 줄' : '')));
    const d = await book([{ name: ATTEND_SHEET, rows }, { name: '담임 메모', rows: [['가', '나']] }]);
    const log = attendLogOf(d);
    expect(log.list).toEqual(l);
    expect(log.rest).toHaveLength(1);
    expect(d.counsels).toHaveLength(1);
    expect(attendRows(log)[3][4]).toBe('손으로 적은 줄');
    expect((d.others || []).map((x) => x.name)).toEqual([ATTEND_SHEET, '담임 메모']);
    expect(readAttendRows([['날짜', '이름'], ['2026-01-01', '가']]).broken).toBe(true);
    expect(putAttend(l, { ...base, reason: '고침' }).map((x) => x.reason)).toEqual(['고침', '감기로 병원 진료']);
    expect(attendExport(l)[1].slice(0, 6)).toEqual(['11/2(월)', '10304', '노을찬', '질병', '결과', '2·3교시']);
  });
  it('저장: 상담·학생·다른 시트를 건드리지 않고, 파일이 없으면 까닭을 알린다', async () => {
    const d = await book([{ name: '담임 메모', rows: [['가', '나']] }]);
    const buf = await detailBook(d.students, d.counsels, { others: d.others, raw: d.raw });
    const graph = { getItemByPath: async () => ({ id: 'i', name: 'a.xlsx', eTag: 'e1' }), downloadItem: async () => buf } as unknown as Graph;
    const saves: DetailOk[] = [];
    const c = { graph, loc: { driveId: 'd', path: 'p' }, year: 2026, grade: 1, cls: 3, detail: d, waits: [], save: async (x: DetailOk) => { saves.push(x); } };
    await saveAttendLog(c, (l) => putAttend(l, base));
    expect(attendLogOf(saves[0]).list).toEqual([base]);
    expect((saves[0].others || []).map((x) => x.name)).toEqual(['담임 메모', ATTEND_SHEET]);
    expect(saves[0].counsels).toEqual(d.counsels);
    await expect(saveAttendLog({ ...c, detail: { state: 'none' } }, (l) => l)).rejects.toThrow('기록은 남기지 못했습니다');
    const bad = await book([{ name: ATTEND_SHEET, rows: [['아무', '표'], ['1', '2']] }]);
    const bbuf = await detailBook(bad.students, bad.counsels, { others: bad.others, raw: bad.raw });
    await expect(saveAttendLog({ ...c, graph: { ...graph, getItemByPath: async () => ({ id: 'i', name: 'a.xlsx', eTag: 'e1' }), downloadItem: async () => bbuf } as unknown as Graph }, (l) => l)).rejects.toThrow('덮어쓰지 않았습니다');
    expect(saves).toHaveLength(1);
  });
});

describe('직인', () => {
  it('내 이름으로 된 칸에만, 켜 두었을 때만 찍는다', () => {
    expect(mySealFor(seal, '봄가람(과학)', '봄가람')).toBe(seal);
    expect(mySealFor(seal, '봄가람', '하늘빛')).toBeUndefined();
    expect(mySealFor({ ...seal, on: false }, '봄가람', '봄가람')).toBeUndefined();
    expect(mySealFor(seal, '', '')).toBeUndefined();
  });
  it('흰 종이는 투명하게, 도장만 잘라 낸다', () => {
    const w = 60;
    const h = 40;
    const px = new Uint8ClampedArray(w * h * 4).fill(245);
    for (let i = 0; i < w * h; i++) px[i * 4 + 3] = 255;
    for (let y = 10; y < 30; y++) for (let x = 20; x < 40; x++) px.set([200, 30, 30, 255], (y * w + x) * 4);
    expect(clearPaper(px, w, h)).toEqual({ x: 20, y: 10, w: 20, h: 20 });
    expect(px[3]).toBe(0);
    expect(px[(15 * w + 25) * 4 + 3]).toBe(255);
    const plain = new Uint8ClampedArray(w * h * 4).fill(250);
    expect(clearPaper(plain, w, h)).toBeUndefined();
  });
  it('본인 원드라이브에만 저장하고, 지우면 파일째 지운다', async () => {
    const calls: string[] = [];
    let file: ArrayBuffer | undefined;
    const graph = {
      myDriveId: async () => 'od',
      getItemByPath: async (d: string, p: string) => (calls.push(`${d}:${p}`), file ? { id: 'i1', eTag: 'e1' } : undefined),
      call: async (m: string, u: string) => {
        if (m === 'DELETE') {
          calls.push(u);
          file = undefined;
          return undefined;
        }
        return JSON.parse(new util.TextDecoder().decode(new Uint8Array(file!)));
      },
      upload: async (_d: string, _p: string, data: ArrayBuffer) => ((file = data), { id: 'i1', eTag: 'e1' }),
      replaceContent: async (_d: string, _i: string, data: ArrayBuffer) => ((file = data), { id: 'i1', eTag: 'e2' })
    } as unknown as Graph;
    expect(await loadSeal(graph)).toBeUndefined();
    await saveSeal(graph, seal);
    expect(await loadSeal(graph)).toMatchObject({ png: PNG, on: true });
    expect(calls.every((c) => c === 'od:앱 자료/대진고 편의 기능/내 직인.json')).toBe(true);
    await removeSeal(graph);
    expect(calls[calls.length - 1]).toBe('/drives/od/items/i1');
    expect(await loadSeal(graph)).toBeUndefined();
  });
});

describe('운영에서는 닫아 두기(허락받기 전)', () => {
  afterEach(() => setAppEnv('production'));
  it('운영은 예전 출결·학적 알림 그대로, 테스트 주소에서만 새 화면', () => {
    const tab = (): string => tabDefs('myclass').filter((t) => t.key === 'notify')[0].name;
    expect(ATTEND_LIVE).toBe(false);
    setAppEnv('production');
    expect([attendOpen(), tab()]).toEqual([false, '출결·학적 알림']);
    setAppEnv('test');
    expect([attendOpen(), tab()]).toEqual([true, '출결 서류·알림']);
    // 도움말은 운영과 함께 쓰는 글이라 열기 전에는 서류·직인 이야기가 없다
    const help = guideDef('myclass')!.lines.map((l) => l.text).join('\n');
    expect(help).toContain('**출결·학적 알림**');
    expect(help).not.toMatch(/질병 신고서|내 직인/);
  });
});

describe('서버로 실제 나가는 요청', () => {
  const old = (global as unknown as { fetch: unknown }).fetch;
  afterEach(() => {
    (global as unknown as { fetch: unknown }).fetch = old;
    setAppEnv('production');
  });
  /** Graph 주소를 그대로 받는 가짜 서버: 문서에 있는 꼴(경로·번호로 찾기, 내용 올리기, 지우기)만 받고 나머지는 400 */
  const server = (): { log: string[]; files: { [k: string]: { data: ArrayBuffer; tag: number } } } => {
    const log: string[] = [];
    const files: { [k: string]: { data: ArrayBuffer; tag: number } } = {};
    let n = 0;
    const res = (status: number, body?: unknown, type: string = 'application/json'): unknown => ({
      ok: status < 300,
      status,
      statusText: String(status),
      headers: { get: (h: string) => (h.toLowerCase() === 'content-type' ? type : null) },
      json: async () => body,
      arrayBuffer: async () => body
    });
    const item = (k: string): unknown => ({ id: encodeURIComponent(k), name: k.split('/').pop(), eTag: `"${files[k].tag}"`, size: files[k].data.byteLength });
    (global as unknown as { fetch: unknown }).fetch = async (u: string, init: { method?: string; headers?: { [h: string]: string }; body?: ArrayBuffer }) => {
      const m = (init && init.method) || 'GET';
      const url = u.replace('https://graph.microsoft.com/v1.0', '');
      log.push(`${m} ${decodeURIComponent(url)}`);
      if (badGraphUrl(url)) return res(400, { error: { code: 'invalidRequest', message: '잘못된 요청' } });
      if (m === 'GET' && url === '/me/drive?$select=id') return res(200, { id: 'od' });
      const byPath = /^\/drives\/([^/]+)\/root:(\/[^:?]+)(:\/content\?@microsoft\.graph\.conflictBehavior=fail)?$/.exec(url);
      const byId = /^\/drives\/([^/]+)\/items\/([^/?]+)(\/content)?$/.exec(url);
      const k = byPath ? `${byPath[1]}:${decodeURIComponent(byPath[2])}` : byId ? decodeURIComponent(byId[2]) : '';
      if (byPath && m === 'GET' && !byPath[3]) return files[k] ? res(200, item(k)) : res(404, { error: { code: 'itemNotFound', message: '없음' } });
      if (byPath && m === 'PUT' && byPath[3]) {
        if (files[k]) return res(409, { error: { code: 'nameAlreadyExists', message: '있음' } });
        files[k] = { data: init.body!, tag: ++n };
        return res(201, item(k));
      }
      if (byId && files[k]) {
        if (m === 'GET' && byId[3]) {
          // 브라우저처럼 화면과 같은 종류의 ArrayBuffer로 돌려준다(시험 환경은 Node의 것과 다름)
          const out = new Uint8Array(new ArrayBuffer(files[k].data.byteLength));
          out.set(new Uint8Array(files[k].data));
          return res(200, out.buffer, 'application/octet-stream');
        }
        if (m === 'PUT' && byId[3]) {
          const want = (init.headers || {})['If-Match'];
          if (want && want !== `"${files[k].tag}"`) return res(412, { error: { code: 'preconditionFailed', message: '바뀜' } });
          files[k] = { data: init.body!, tag: ++n };
          return res(200, item(k));
        }
        if (m === 'DELETE' && !byId[3]) {
          delete files[k];
          return res(204);
        }
      }
      return res(400, { error: { code: 'invalidRequest', message: `문서에 없는 꼴: ${m} ${url}` } });
    };
    return { log, files };
  };
  it('직인: 폴더도 파일도 없을 때 처음 저장, 다시 저장, 지우기(테스트 주소의 안전장치를 지나서)', async () => {
    const s = server();
    setAppEnv('test');
    const g = new Graph({ getToken: async () => 't' });
    expect(await loadSeal(g)).toBeUndefined();
    await saveSeal(g, seal);
    expect(Object.keys(s.files)).toEqual(['od:/앱 자료/대진고 편의 기능/내 직인(테스트).json']);
    await saveSeal(g, { ...seal, on: false });
    expect(await loadSeal(g)).toMatchObject({ png: PNG, on: false });
    await removeSeal(g);
    expect(Object.keys(s.files)).toEqual([]);
    expect(await loadSeal(g)).toBeUndefined();
    expect(s.log.filter((x) => x.indexOf('PUT') === 0)).toHaveLength(2);
  });
  it('출결 기록: 반 파일에 처음 적기와 이어 적기, 그 판일 때만 덮어쓴다', async () => {
    const s = server();
    const g = new Graph({ getToken: async () => 't' });
    const loc = { driveId: 'D', path: '설정' };
    await saveDetail(g, loc, 2026, 1, 3, [], []);
    const write = async (a: IAttend): Promise<void> => {
      const detail = await readDetail(g, loc, 2026, 1, 3);
      await saveAttendLog(
        { graph: g, loc, year: 2026, grade: 1, cls: 3, detail, waits: [], save: async (x) => { await saveDetail(g, loc, 2026, 1, 3, x.students, x.counsels, x.item, { others: x.others, raw: x.raw }); } },
        (l) => putAttend(l, a)
      );
    };
    await write(base);
    await write({ ...base, key: 'k2', what: '결석', p: 0 });
    expect(attendLogOf(await readDetail(g, loc, 2026, 1, 3)).list.map((a) => a.key).sort()).toEqual(['k1', 'k2']);
    expect(Object.keys(s.files)).toHaveLength(1);
    expect(s.log.filter((x) => /^PUT .*\/items\//.test(x))).toHaveLength(2);
  });
});
