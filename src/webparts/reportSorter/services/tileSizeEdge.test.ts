/**
 * 처음 화면 타일 크기(▦ 설명까지 / ☰ 이름만) 오류 상황 회귀 테스트(1.65 점검).
 * 상황 번호 S01~S25. 화면 상황(S26~)은 Playwright 미리보기로 따로 시험했다.
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import * as fs from 'fs';
import * as path from 'path';
import { cleanKeys, homeOrder, nextMyOrder, tileSizeOf } from './homeTiles';
import { featureState, orderFeatures, TILE_NAME_MAX, clampText, IAppSettings } from './config';
import { featureName } from './guides';
import { mergeChanged, userFileName, IUserData } from './store';
import type { Graph } from './graph';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const tick = (): Promise<void> => Promise.resolve().then(() => undefined);
const status = (s: number, m: string): Error => Object.assign(new Error(m), { status: s });
const enc = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};

/** 사용자 설정 파일 하나만 있는 가짜 Graph(판 eTag는 쓸 때마다 바뀜, If-Match를 지킴) */
class FakeGraph {
  public file: string | undefined;
  public readError: Error | undefined;
  public writes: string[] = [];
  public ver = 1;
  /** 쓰기를 모두 막음(권한 없음 403) */
  public failWrites = false;
  private meta(): { id: string; name: string; webUrl: string; eTag: string } {
    return { id: 'U1', name: 'u.json', webUrl: '', eTag: `"v${this.ver}"` };
  }
  private write(buf: ArrayBuffer): { id: string; name: string; webUrl: string; eTag: string } {
    if (this.failWrites) throw status(403, 'denied');
    const t = new TextDecoder().decode(buf);
    this.writes.push(t);
    this.file = t;
    this.ver++;
    return this.meta();
  }
  async downloadAt(): Promise<ArrayBuffer> {
    await tick();
    if (this.readError) throw this.readError;
    if (this.file === undefined) throw status(404, 'itemNotFound');
    return enc(this.file);
  }
  async childAt(): Promise<unknown> {
    await tick();
    if (this.readError) throw this.readError;
    return this.file === undefined ? undefined : this.meta();
  }
  async call(method: string): Promise<unknown> {
    await tick();
    if (method !== 'GET' || this.file === undefined) throw status(404, 'itemNotFound');
    return enc(this.file);
  }
  async replaceContent(_d: string, _id: string, buf: ArrayBuffer, ifMatch?: string): Promise<unknown> {
    await tick();
    if (ifMatch && ifMatch !== this.meta().eTag) throw status(412, 'precondition');
    return this.write(buf);
  }
  async uploadIn(_d: string, _f: string, _rel: string, buf: ArrayBuffer, conflict: string): Promise<unknown> {
    await tick();
    if (this.file !== undefined && conflict === 'fail') throw status(409, 'nameAlreadyExists');
    return this.write(buf);
  }
  async uploadAt(_d: string, _f: string, _rel: string, buf: ArrayBuffer): Promise<void> {
    await tick();
    this.write(buf);
  }
}
const asGraph = (g: FakeGraph): Graph => g as unknown as Graph;
const LOC = { driveId: 'D', folderId: 'F' };

type StoreMod = typeof import('./store');
/** 앱 한 벌(전역 캐시가 따로인 store) */
function session(): StoreMod {
  let m: StoreMod | undefined;
  jest.isolateModules(() => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    m = require('./store') as StoreMod;
  });
  return m as StoreMod;
}
const SRC = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', rel), 'utf8');

describe('타일 크기 읽기 tileSizeOf (S01~S10)', () => {
  it("S01 깨진 값 'SMALL'(대문자)은 기본값", () => {
    expect(tileSizeOf('SMALL', false)).toBe('large');
    expect(tileSizeOf('SMALL', true)).toBe('small');
  });
  it('S02 숫자 1·0은 기본값', () => {
    expect(tileSizeOf(1, false)).toBe('large');
    expect(tileSizeOf(0, true)).toBe('small');
  });
  it('S03 null·undefined는 PC=설명까지, 휴대폰=이름만', () => {
    expect(tileSizeOf(undefined, false)).toBe('large');
    expect(tileSizeOf(undefined, true)).toBe('small');
    expect(tileSizeOf(null, false)).toBe('large');
    expect(tileSizeOf(null, true)).toBe('small');
  });
  it('S04 객체·배열·불리언은 기본값', () => {
    expect(tileSizeOf({ a: 1 }, false)).toBe('large');
    expect(tileSizeOf(['small'], false)).toBe('large');
    expect(tileSizeOf(true, false)).toBe('large');
    expect(tileSizeOf(['large'], true)).toBe('small');
  });
  it("S05 앞뒤 공백 ' small'·빈 글자는 기본값", () => {
    expect(tileSizeOf(' small', false)).toBe('large');
    expect(tileSizeOf('', true)).toBe('small');
  });
  it('S06 올바른 값은 휴대폰·PC 구분 없이 그대로', () => {
    expect(tileSizeOf('small', false)).toBe('small');
    expect(tileSizeOf('large', true)).toBe('large');
  });
  it('S07 String 객체(new String)·함수·심볼도 던지지 않고 기본값', () => {
    // eslint-disable-next-line no-new-wrappers
    expect(tileSizeOf(new String('small'), false)).toBe('large');
    expect(tileSizeOf((): void => undefined, true)).toBe('small');
    expect(tileSizeOf(Symbol('x'), false)).toBe('large');
  });
  it('S08 NaN·Infinity·빈 배열', () => {
    expect(tileSizeOf(NaN, true)).toBe('small');
    expect(tileSizeOf(Infinity, false)).toBe('large');
    expect(tileSizeOf([], false)).toBe('large');
  });
  it("S09 JSON으로 저장했다 읽은 깨진 값 '\"small\"'(따옴표 두 겹)는 기본값", () => {
    expect(tileSizeOf('"small"', false)).toBe('large');
  });
  it("S10 'Small'·'LARGE' 대소문자 섞임도 기본값(대소문자 구분)", () => {
    expect(tileSizeOf('Small', false)).toBe('large');
    expect(tileSizeOf('LARGE', true)).toBe('small');
  });
});

describe('저장·읽기(store) (S11~S19)', () => {
  it('S11 휴대폰(tileSizePhone)과 PC(tileSize)는 서로 다른 칸에 저장', async () => {
    const s = session();
    const g = new FakeGraph();
    await s.initUserData(asGraph(g), LOC, 'a@b.kr');
    s.userSet('tileSize', 'small');
    s.userSet('tileSizePhone', 'large');
    expect(s.userGet('tileSize')).toBe('small');
    expect(s.userGet('tileSizePhone')).toBe('large');
    expect(tileSizeOf(s.userGet('tileSize'), false)).toBe('small');
    expect(tileSizeOf(s.userGet('tileSizePhone'), true)).toBe('large');
  });
  it('S12 파일을 아직 읽지 않은 앱은 userCanSave=false(저장하지 않음)', () => {
    expect(session().userCanSave()).toBe(false);
  });
  it('S13 파일이 없으면(404) 저장 가능, 빈 설정', async () => {
    const s = session();
    await s.initUserData(asGraph(new FakeGraph()), LOC, 'a@b.kr');
    expect(s.userCanSave()).toBe(true);
    expect(s.userGet('tileSize')).toBeUndefined();
  });
  it('S14 파일 읽기 오류(500)면 userCanSave=false, 그래도 userSet은 이 창에서 기억하고 저장은 하지 않음', async () => {
    const s = session();
    const g = new FakeGraph();
    g.readError = status(500, 'boom');
    await s.initUserData(asGraph(g), LOC, 'a@b.kr');
    expect(s.userCanSave()).toBe(false);
    s.userSet('tileSize', 'small');
    expect(s.userGet('tileSize')).toBe('small');
    await s.flushUserData();
    expect(g.writes.length).toBe(0);
  });
  it('S15 깨진 JSON 파일이면 저장하지 않는다(덮어쓰기 방지)', async () => {
    const s = session();
    const g = new FakeGraph();
    g.file = '{{{ not json';
    await s.initUserData(asGraph(g), LOC, 'a@b.kr');
    expect(s.userCanSave()).toBe(false);
    s.userSet('tileSize', 'large');
    await s.flushUserData();
    expect(g.writes.length).toBe(0);
    expect(g.file).toBe('{{{ not json');
  });
  it('S16 저장된 깨진 크기값(1)은 읽혀도 tileSizeOf가 기본값으로', async () => {
    const s = session();
    const g = new FakeGraph();
    g.file = JSON.stringify({ tileSize: 1, tileSizePhone: 'SMALL' });
    await s.initUserData(asGraph(g), LOC, 'a@b.kr');
    expect(tileSizeOf(s.userGet('tileSize'), false)).toBe('large');
    expect(tileSizeOf(s.userGet('tileSizePhone'), true)).toBe('small');
  });
  it('S17 크기를 연달아 20번 바꿔도 저장은 마지막 값 한 번', async () => {
    jest.useFakeTimers();
    try {
      const s = session();
      const g = new FakeGraph();
      await s.initUserData(asGraph(g), LOC, 'a@b.kr');
      for (let i = 0; i < 20; i++) s.userSet('tileSize', i % 2 ? 'large' : 'small');
      jest.advanceTimersByTime(900);
      jest.useRealTimers();
      await s.flushUserData();
      await new Promise((resolve) => setTimeout(resolve, 20));
      expect(g.writes.length).toBe(1);
      expect((JSON.parse(g.writes[0]) as IUserData).tileSize).toBe('large');
    } finally {
      jest.useRealTimers();
    }
  });
  it('S18 크기만 바꿔 저장해도 다른 칸(내 순서·숨긴 타일)은 그대로', async () => {
    const s = session();
    const g = new FakeGraph();
    g.file = JSON.stringify({ myTileOrder: ['b', 'a'], myHiddenTiles: ['x'], todayHidden: ['meal'] });
    await s.initUserData(asGraph(g), LOC, 'a@b.kr');
    s.userSet('tileSize', 'small');
    await s.flushUserData();
    await new Promise((resolve) => setTimeout(resolve, 20));
    const j = JSON.parse(g.file || '{}') as IUserData;
    expect(j).toEqual({ myTileOrder: ['b', 'a'], myHiddenTiles: ['x'], todayHidden: ['meal'], tileSize: 'small' });
  });
  it('S19 사용자 설정 파일 이름: 대문자·특수문자 정리(PC와 휴대폰은 같은 파일)', () => {
    expect(userFileName('A.B@School.KR')).toBe('사용자 설정/a.b@school.kr.json');
    expect(userFileName('a/b:c@x.kr')).toBe('사용자 설정/a_b_c@x.kr.json');
  });
});

describe('PC·휴대폰 동시 사용 병합 mergeChanged (S20~S21)', () => {
  it('S20 PC는 tileSize, 휴대폰은 tileSizePhone을 바꾸면 서로 덮어쓰지 않는다', () => {
    const start: IUserData = {};
    const pc: IUserData = { tileSize: 'small' };
    const fileAfterPhone: IUserData = { tileSizePhone: 'large' };
    expect(mergeChanged(pc, start, fileAfterPhone)).toEqual({ tileSize: 'small', tileSizePhone: 'large' });
  });
  it('S21 두 기기가 같은 칸(tileSize)을 서로 다르게 바꾸면 나중에 저장한 쪽 값', () => {
    const start: IUserData = { tileSize: 'large' };
    expect(mergeChanged({ tileSize: 'small' }, start, { tileSize: 'large', myTileOrder: ['a'] })).toEqual({ tileSize: 'small', myTileOrder: ['a'] });
  });
});

describe('기능 이름·상태·순서 값(처음 화면 타일에 들어가는 글) (S22~S25)', () => {
  it('S22 관리자가 바꾼 기능 이름: 공백뿐·빈 글자는 기본 이름, 앞뒤 공백은 잘라 씀', () => {
    expect(featureName('chat', '기본', { names: { chat: '   ' } })).toBe('기본');
    expect(featureName('chat', '기본', { names: { chat: '' } })).toBe('기본');
    expect(featureName('chat', '기본', { names: { chat: '  새 이름 ' } })).toBe('새 이름');
  });
  it(`S23 이름 길이 상한 ${TILE_NAME_MAX}자: 넘으면 clampText가 자른다(타일에는 잘린 것이 그대로 들어감)`, () => {
    const long = '가'.repeat(TILE_NAME_MAX + 5);
    expect(clampText(long, TILE_NAME_MAX).length).toBe(TILE_NAME_MAX);
    expect(clampText('가'.repeat(TILE_NAME_MAX), TILE_NAME_MAX).length).toBe(TILE_NAME_MAX);
  });
  it('S24 featureState: 깨진 값({}·문자열·null)은 기본 상태, 예전 off는 admin', () => {
    const mk = (v: unknown): IAppSettings => ({ features: { chat: v } } as unknown as IAppSettings);
    expect(featureState(mk({}), 'chat').mode).toBe('all');
    expect(featureState(mk('x'), 'chat').mode).toBe('all');
    expect(featureState(mk(null), 'chat').mode).toBe('all');
    expect(featureState(mk({ mode: 'off' }), 'chat').mode).toBe('admin');
    expect(featureState({}, 'duty')).toEqual({ mode: 'admin', hide: true });
  });
  it('S25 cleanKeys·homeOrder: 깨진 순서 값(숫자·중복·빈 글자·객체)과 0개·1개 목록', () => {
    expect(cleanKeys([1, 'a', 'a', '', null, { x: 1 }, 'b'])).toEqual(['a', 'b']);
    expect(cleanKeys('a')).toEqual([]);
    expect(cleanKeys(undefined)).toEqual([]);
    expect(homeOrder([], ['a'])).toEqual([]);
    const one = [{ key: 'chat' }];
    expect(homeOrder(one, [])).toEqual(one);
    const list = [{ key: 'a' }, { key: 'b' }, { key: 'admin' }];
    expect(homeOrder(list, ['b']).map((f) => f.key)).toEqual(['b', 'a', 'admin']);
    expect(orderFeatures(list, ['zzz', 'b']).map((f) => f.key)).toEqual(['b', 'a', 'admin']);
  });
});

describe('소스 계약(깨지면 1.65 크기 전환이 어긋남) (S116~S121, 화면 시험 번호와 겹치지 않게 a~f)', () => {
  const tsx = SRC('ReportSorter.tsx');
  const scss = SRC('ReportSorter.module.scss');
  it('S116 휴대폰은 tileSizePhone, PC는 tileSize 칸으로 읽고 쓴다', () => {
    expect(tsx).toMatch(/userGet\(phone \? 'tileSizePhone' : 'tileSize'\)/);
    expect(tsx).toMatch(/userSet\(phone \? 'tileSizePhone' : 'tileSize', v\)/);
  });
  it('S117 크기 단추 두 개는 aria-pressed와 그룹 aria-label을 가진다', () => {
    expect(tsx).toMatch(/role="group" aria-label="기능 타일 크기"/);
    expect((tsx.match(/aria-pressed=\{tileSize === '(large|small)'\}/g) || []).length).toBe(2);
  });
  // 2.4.41: 처음 화면이 묶음(HomeTiles)으로 바뀌어 상태 글은 크기와 상관없이 늘 보이고, '새 기능 준비 중'은 맨 아래 한 줄이 됐다
  it('S118 점검 중·확인 중 상태 글은 이름만일 때도 보인다', () => {
    const home = SRC('HomeTiles.tsx');
    expect(home).toMatch(/className=\{styles\.nState\}>\{wait \? '⏳ 담당자 확인 중' : '🔧 점검 중'\}/);
    expect(home).toMatch(/t\.state \? <OffTile/);
    expect(scss).toMatch(/\.nTilesSmall \.nTileOff \.nText > \.nState \{ display: block;/);
  });
  it('S119 새 기능 준비 중 안내는 타일 크기와 상관없이 맨 아래에 한 줄로 보인다', () => {
    expect(tsx).toMatch(/className=\{styles\.nFoot\}>[\s\S]{0,160}\{soon\.next\}/);
  });
  it('S120 휴대폰 판정은 화면을 연 때 한 번(useState 초기값), 이후 resize 감지 없음', () => {
    expect(tsx).toMatch(/const \[phone\] = React\.useState\(narrowScreen\)/);
    expect(tsx).toMatch(/matchMedia\('\(max-width: 600px\)'\)/);
  });
  it('S121 새 줄임말·잘림(text-overflow: ellipsis, -webkit-line-clamp)을 1.65 블록에서 쓰지 않는다(사용자 규칙: 글자 잘림 금지)', () => {
    const block = scss.slice(scss.indexOf('// ---------- 1.65'));
    expect(block).not.toMatch(/text-overflow:\s*ellipsis/);
    expect(block).not.toMatch(/line-clamp/);
  });
});

describe('1.65 오류 시험에서 찾아 고친 것(회귀)', () => {
  class FailWrite extends FakeGraph {
    public failWrites = true;
  }
  it('F01(순서 S41) 바꾼 직후(저장 대기 중) 다시 불러와도 바꾼 값이 먼저 저장되어 남는다', async () => {
    jest.useFakeTimers();
    try {
      const s = session();
      const g = new FakeGraph();
      g.file = JSON.stringify({ myTileOrder: ['duty'] });
      jest.useRealTimers();
      await s.initUserData(asGraph(g), LOC, 'a@b.kr');
      jest.useFakeTimers();
      s.userSet('myTileOrder', ['chat', 'duty']);
      jest.useRealTimers();
      await s.initUserData(asGraph(g), LOC, 'a@b.kr');
      expect(s.userGet('myTileOrder')).toEqual(['chat', 'duty']);
      expect((JSON.parse(g.file || '{}') as IUserData).myTileOrder).toEqual(['chat', 'duty']);
    } finally {
      jest.useRealTimers();
    }
  });
  it('F02(순서 S37) 저장이 실패하면 userSaveFailed=true, 다음 저장이 되면 false', async () => {
    const s = session();
    const g = new FailWrite();
    await s.initUserData(asGraph(g), LOC, 'a@b.kr');
    expect(s.userSaveFailed()).toBe(false);
    s.userSet('tileSize', 'small');
    await s.flushUserData();
    expect(s.userSaveFailed()).toBe(true);
    g.failWrites = false;
    s.userSet('tileSize', 'large');
    await s.flushUserData();
    expect(s.userSaveFailed()).toBe(false);
  });
  it('F03(순서 S29) 옮겼다 제자리로 돌려 학교 순서와 같아지면 내 순서는 빈 값', () => {
    const school = ['a', 'b', 'c'];
    expect(nextMyOrder(['b', 'a', 'c'], ['b', 'a', 'c'], 0, 1, school)).toEqual([]);
    expect(nextMyOrder(school, school, 0, 2, school)).toEqual(['b', 'c', 'a']);
  });
  it('F04(크기 S63) 관리자로 열기 단추가 있는 점검 중 타일은 aria-disabled를 붙이지 않는다', () => {
    // 2.4.41: 회색 타일은 단추가 아닌 칸(HomeTiles의 OffTile)이고 '관리자로 열기'만 단추다
    const home = SRC('HomeTiles.tsx');
    expect(home.slice(home.indexOf('function OffTile'), home.indexOf('function Tiles'))).not.toContain('aria-disabled');
    expect(home).toMatch(/t\.adminOpen && <button type="button"/);
    expect(SRC('ReportSorter.tsx')).toMatch(/adminOpen: adminCanOpen\(f\.key\)/);
  });
  it('F05(크기 S82) 고대비에서 선택된 크기 단추는 Highlight로 구분', () => {
    expect(SRC('ReportSorter.module.scss')).toMatch(/\.segment button\.segOn, \.segment button\[aria-pressed="true"\] \{ forced-color-adjust: none; background: Highlight; color: HighlightText; \}/);
  });
  it('F06(순서 S51) 바둑판 끌기를 창 밖에서 놓으면 옮기지 않는다', () => {
    expect(SRC('DragSort.tsx')).toMatch(/grids\.current\[list\] && \(e\.clientY < 0 \|\| e\.clientY > window\.innerHeight/);
  });
  it('F07(순서 P12·P13) 시작 안내 말은 손잡이 모양과 같은 기준(any-pointer: coarse)', () => {
    const t = SRC('ReportSorter.tsx');
    expect(t).toMatch(/matchMedia\('\(any-pointer: coarse\)'\)/);
    expect(t).toMatch(/setArrangeSay\(on \? \(touchUi\(\)/);
  });
  it('F08(순서 S40) 옮김 안내 말에 전체 개수, 안내 영역은 늘 그려 둔다', () => {
    const t = SRC('ReportSorter.tsx');
    // 2.4.41: 옮기는 일은 HomeTiles의 ArrangeGroups가 하고, 어느 묶음으로 갔는지도 함께 말한다
    expect(SRC('HomeTiles.tsx')).toMatch(/묶음 \$\{n\}개 중 \$\{i \+ 1\}번째로 옮겼습니다/);
    expect(t.indexOf('role="status" aria-live="polite"')).toBeGreaterThan(0);
    expect(t.indexOf('role="status" aria-live="polite"')).toBeLessThan(t.indexOf('<ArrangeGroups'));
  });
});
