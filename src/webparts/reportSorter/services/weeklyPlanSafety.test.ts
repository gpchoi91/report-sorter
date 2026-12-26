/**
 * 주간 업무 계획 2차 고침(round 2)
 *  - W-3·W-4 Word 다시 만들기: 일부 부서를 못 읽으면 만들지 않고, 다시 읽기 실패·계속 바뀜은 '최신 아님'으로 알림
 *  - W-6 Word 파일 잠김 구별, W-10·W-11 Copilot 예시·오류 문구, W-12 붙여 넣기에서 빠진 그림 세기
 *  - W-13 전체 크기 상한, W-15 채널 올리기 단계별 오류, R1U-5 충돌 때 내 글 복사
 *  - W-33 빈 선생님 요일·교시 범위, W-47 새 버전(청크) 오류
 */
import type { Graph, IDriveItem } from './graph';
import type { IAppSettings } from './config';
import {
  COPILOT_EXAMPLES,
  IWpEntry,
  WP_MAX_CELL,
  WP_MAX_TOTAL,
  copilotErrorText,
  copilotPrompt,
  entryAsText,
  entrySize,
  entryTooBig,
  isFileLocked,
  isWeekReadError,
  listWeeks,
  loadWeek,
  readWeek,
  rebuildWord,
  wpPostFailText
} from './weeklyPlan';
import { lostImages } from './weeklyHtml';
import { IScheduleGrid, freeTeachers, slotError } from './schedule';
import { isChunkLoadError } from './version';

const MON = '2026-12-14';
const E = { html: '', text: '' };
const entry = (deptId: string, text: string, at: string = '2026-12-14T00:00:00Z'): IWpEntry => ({
  v: 1,
  monday: MON,
  deptId,
  deptName: deptId,
  days: [{ html: text ? `<p>${text}</p>` : '', text }, E, E, E, E],
  note: E,
  at
});
const status = (s: number, m: string = 'x'): Error => Object.assign(new Error(m), { status: s });
const item = (n: number): IDriveItem => ({ id: `W${n}`, name: 'w.docx', webUrl: `https://x/w${n}` }) as IDriveItem;

describe('보관함 목록(R6A-3)', () => {
  const graph = (o: Partial<Graph>): Graph => o as Graph;
  const loc = { driveId: 'd', path: 'p' } as Parameters<typeof listWeeks>[1];
  it('폴더가 아직 없으면 빈 목록, 읽지 못하면 빈 목록이 아니라 오류', async () => {
    expect(await listWeeks(graph({ getItemByPath: async () => undefined }), loc)).toEqual([]);
    await expect(listWeeks(graph({ getItemByPath: () => Promise.reject(status(503)) }), loc)).rejects.toMatchObject({ status: 503 });
    const folder = { getItemByPath: async () => item(1), listChildren: async () => [{ ...item(2), name: MON }, { ...item(3), name: '메모' }] };
    expect(await listWeeks(graph(folder), loc)).toEqual([MON]);
    await expect(listWeeks(graph({ ...folder, listChildren: () => Promise.reject(status(403)) }), loc)).rejects.toMatchObject({ status: 403 });
  });
});

describe('W-3·W-4 Word 다시 만들기', () => {
  it('W3-01 처음 읽기가 실패하면 Word를 만들지 않고 오류를 그대로 던진다', async () => {
    const built: number[] = [];
    await expect(
      rebuildWord({
        load: () => Promise.reject(status(503)),
        build: async () => {
          built.push(1);
          return new ArrayBuffer(1);
        },
        upload: async () => item(1)
      })
    ).rejects.toMatchObject({ status: 503 });
    expect(built).toEqual([]);
  });
  it('W4-01 만든 뒤 다시 읽어 같으면 한 번만 만든다', async () => {
    const week = { a: entry('a', '가') };
    let ups = 0;
    const r = await rebuildWord({
      load: async () => week,
      build: async () => new ArrayBuffer(1),
      upload: async () => item(++ups)
    });
    expect(ups).toBe(1);
    expect(r.stale).toBe(false);
  });
  it('W4-02 그사이 다른 부서가 저장하면 다시 만들어 그 내용까지 넣는다', async () => {
    const reads: { [id: string]: IWpEntry }[] = [{ a: entry('a', '가') }, { a: entry('a', '가'), b: entry('b', '나') }, { a: entry('a', '가'), b: entry('b', '나') }];
    let n = 0;
    const seen: string[][] = [];
    const r = await rebuildWord({
      load: async () => reads[Math.min(n++, reads.length - 1)],
      build: async (all) => {
        seen.push(Object.keys(all).sort());
        return new ArrayBuffer(1);
      },
      upload: async () => item(seen.length)
    });
    expect(seen).toEqual([['a'], ['a', 'b']]);
    expect(r.item.id).toBe('W2');
    expect(r.stale).toBe(false);
  });
  it('W4-03 다시 읽기가 두 번 실패하면 멈추되 stale(최신 아닐 수 있음)로 알린다', async () => {
    let n = 0;
    const r = await rebuildWord({
      load: async () => {
        if (n++ === 0) return { a: entry('a', '가') };
        throw status(503);
      },
      build: async () => new ArrayBuffer(1),
      upload: async () => item(1)
    });
    expect(r.stale).toBe(true);
  });
  it('W4-04 다시 읽기가 한 번만 실패하면 한 번 더 읽어 확인한다', async () => {
    let n = 0;
    const r = await rebuildWord({
      load: async () => {
        n++;
        if (n === 2) throw status(503);
        return { a: entry('a', '가') };
      },
      build: async () => new ArrayBuffer(1),
      upload: async () => item(1)
    });
    expect(n).toBe(3);
    expect(r.stale).toBe(false);
  });
  it('W4-05 세 번째에도 바뀌면 stale', async () => {
    let n = 0;
    const r = await rebuildWord({
      load: async () => ({ a: entry('a', '가', `t${n++}`) }),
      build: async () => new ArrayBuffer(1),
      upload: async () => item(1)
    });
    expect(r.stale).toBe(true);
  });
  it('W4-06 방금 저장한 내 부서는 목록이 옛것이어도 넣는다', async () => {
    const mine = entry('a', '새 글', '2026-12-14T10:00:00Z');
    const seen: string[] = [];
    await rebuildWord({
      load: async () => ({ a: entry('a', '옛 글', '2026-12-14T09:00:00Z') }),
      mine,
      build: async (all) => {
        seen.push(all.a.days[0].text);
        return new ArrayBuffer(1);
      },
      upload: async () => item(1)
    });
    expect(seen).toEqual(['새 글']);
  });
});

/** 저장 폴더를 흉내 내는 아주 작은 가짜(주 폴더 목록과 부서 파일 읽기) */
function weekGraph(files: { [name: string]: string | Error }): Graph {
  return {
    childAt: async () => ({ id: 'WEEK' }) as IDriveItem,
    listChildren: async () => Object.keys(files).map((name) => ({ id: name, name }) as IDriveItem),
    downloadAt: async (_d: string, _f: string, rel: string) => {
      const name = rel.split('/').pop() || '';
      const v = files[name];
      if (v === undefined) throw status(404);
      if (v instanceof Error) throw v;
      const b = new TextEncoder().encode(v);
      const out = new ArrayBuffer(b.length);
      new Uint8Array(out).set(b);
      return out;
    }
  } as unknown as Graph;
}
const SETTINGS = {
  deptGroups: [
    { id: 'gm', name: '교무부' },
    { id: 'yg', name: '연구부' }
  ]
} as unknown as IAppSettings;
const DATA = { settingsLoc: { driveId: 'D', folderId: 'F' }, settings: SETTINGS };

describe('W-3 그 주 읽기: 404만 안 씀, 다른 오류는 모은다', () => {
  const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
  beforeAll(() => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const u = require('util') as { TextEncoder: unknown; TextDecoder: unknown };
    if (!g0.TextEncoder) g0.TextEncoder = u.TextEncoder;
    if (!g0.TextDecoder) g0.TextDecoder = u.TextDecoder;
  });
  it('W3-02 한 부서를 못 읽으면 failed에 이름이 들어가고 나머지는 읽힌다', async () => {
    const g = weekGraph({ 'gm.json': JSON.stringify(entry('gm', '교무 일')), 'yg.json': status(503) });
    const r = await readWeek(g, DATA, MON);
    expect(Object.keys(r.entries)).toEqual(['gm']);
    expect(r.failed).toEqual(['연구부']);
  });
  it('W3-03 loadWeek은 그때 WpWeekReadError(503)를 던진다(빠진 부서로 Word를 덮지 않게)', async () => {
    const g = weekGraph({ 'gm.json': JSON.stringify(entry('gm', '교무 일')), 'yg.json': '{깨진' });
    let err: unknown;
    try {
      await loadWeek(g, DATA, MON);
    } catch (e) {
      err = e;
    }
    expect(isWeekReadError(err)).toBe(true);
    expect((err as { status: number }).status).toBe(503);
    expect((err as { failed: string[] }).failed).toEqual(['연구부']);
    expect(Object.keys((err as { partial: object }).partial)).toEqual(['gm']);
  });
  it('W3-04 모두 읽히면 그대로', async () => {
    const g = weekGraph({ 'gm.json': JSON.stringify(entry('gm', '교무 일')) });
    expect(Object.keys(await loadWeek(g, DATA, MON))).toEqual(['gm']);
  });
});

describe('W-6 Word 파일 잠김', () => {
  it('W6-01 423·resourceLocked는 잠김, 다른 오류는 아님', () => {
    expect(isFileLocked(status(423))).toBe(true);
    expect(isFileLocked(Object.assign(new Error('x'), { code: 'resourceLocked' }))).toBe(true);
    expect(isFileLocked(status(403))).toBe(false);
    expect(isFileLocked(undefined)).toBe(false);
  });
});

describe('W-10·W-11 Copilot', () => {
  it('W10-01 예시에 근거·자료를 찾아 보충하라는 말이 없고, 부탁에 지어내지 말라는 말이 들어간다', () => {
    expect(COPILOT_EXAMPLES.some((x) => /근거|찾아|보충/.test(x))).toBe(false);
    const p = copilotPrompt(entry('gm', '회의'), '근거를 찾아서 보충해 줘');
    expect(p).toMatch(/원문에 없는 사실/);
  });
  it('W11-01 오류마다 다른 안내', () => {
    expect(copilotErrorText(Object.assign(new Error('x'), { errorCode: 'popup_window_error' }))).toMatch(/팝업/);
    expect(copilotErrorText(Object.assign(new Error('x'), { errorCode: 'user_cancelled' }))).toMatch(/닫았습니다/);
    expect(copilotErrorText(Object.assign(new Error('x'), { errorCode: 'interaction_in_progress' }))).toMatch(/다른 로그인 창/);
    expect(copilotErrorText(new Error('AADSTS65001: consent required'))).toMatch(/동의/);
    expect(copilotErrorText(new Error('No license'))).toMatch(/라이선스가 있는 계정만/);
    expect(copilotErrorText(status(403, 'Forbidden'))).toMatch(/SharePoint/);
    expect(copilotErrorText(status(429))).toMatch(/1~2분/);
    expect(copilotErrorText(status(500, 'Internal'))).toMatch(/오류 500/);
  });
});

describe('W-12 붙여 넣기에서 빠진 그림', () => {
  it('W12-01 거른 뒤 빠진 그림 수를 센다(주석 안 VML은 세지 않음)', () => {
    const raw = '<p>글</p><!--[if gte vml 1]><v:imagedata src="file:///a.png"><![endif]--><img src="file:///a.png"><img src="data:image/png;base64,AAA">';
    expect(lostImages(raw, '<p>글</p><img src="data:image/png;base64,AAA">')).toBe(1);
    expect(lostImages('<p>글</p>', '<p>글</p>')).toBe(0);
  });
});

describe('W-13 크기 상한', () => {
  it('W13-01 칸 하나가 크면, 전체가 크면 저장 전에 까닭을 알려 준다', () => {
    const big = (n: number): string => 'a'.repeat(n);
    const one = { ...entry('gm', ''), days: [{ html: big(WP_MAX_CELL + 1), text: '' }, E, E, E, E] };
    expect(entryTooBig(one)).toMatch(/한 칸/);
    const per = Math.floor(WP_MAX_TOTAL / 5);
    const all = { ...entry('gm', ''), days: [0, 1, 2, 3, 4].map(() => ({ html: big(Math.min(per + 10, WP_MAX_CELL)), text: '' })), note: { html: big(1000), text: '' } };
    expect(entrySize(all)).toBeGreaterThan(WP_MAX_TOTAL);
    expect(entryTooBig(all)).toMatch(/전체/);
    expect(entryTooBig(entry('gm', '보통 글'))).toBeUndefined();
  });
});

describe('R1U-5 충돌 때 내 글을 글자로', () => {
  it('R1U5-01 요일 머리표와 글, 빈 칸은 뺀다', () => {
    const e = { ...entry('gm', '회의'), note: { html: '<p>참고</p>', text: '' } };
    const t = entryAsText(e);
    expect(t).toMatch(/^\[월\(?[^\]]*\]\n회의/);
    expect(t).toMatch(/\[비고\]\n참고$/);
    expect(t).not.toMatch(/\[화/);
    expect(entryAsText(entry('gm', ''))).toBe('');
  });
});

describe('W-15 채널 올리기 단계별 오류', () => {
  it('W15-01 PDF·첨부·글 올리기를 나눠 알리고, 권한이 없으면 무엇이 없는지 말한다', () => {
    expect(wpPostFailText('pdf', status(500))).toMatch(/PDF/);
    expect(wpPostFailText('attach', status(403), undefined, '안내.hwp')).toMatch(/첨부파일 ‘안내\.hwp’/);
    expect(wpPostFailText('post', status(404))).toMatch(/채널을 찾지 못했습니다/);
    expect(wpPostFailText('post', status(403), ['User.Read'])).toMatch(/ChannelMessage\.Send\)이 없습니다.*User\.Read/);
    expect(wpPostFailText('post', status(403), ['ChannelMessage.Send'])).toMatch(/모더레이션/);
    expect(wpPostFailText('post', status(500))).toMatch(/^채널에 올리지 못했습니다/);
  });
});

describe('W-33 빈 선생님 요일·교시 범위', () => {
  const grid: IScheduleGrid = {
    sheet: 's',
    title: 't',
    kind: 'teacher',
    periods: 7,
    rows: [
      { name: '가', slots: [{ day: 0, period: 1 }] },
      { name: '나', slots: [{ day: 1, period: 2 }] }
    ]
  } as unknown as IScheduleGrid;
  it('W33-01 범위 밖은 status 400 오류(모두 비어 있다고 답하지 않음)', () => {
    expect(slotError(grid, 5, 1)).toMatch(/요일/);
    expect(slotError(grid, -1, 1)).toMatch(/요일/);
    expect(slotError(grid, 0, 0)).toMatch(/교시/);
    expect(slotError(grid, 0, 8)).toMatch(/교시/);
    expect(slotError(grid, 0.5, 1)).toMatch(/요일/);
    expect(() => freeTeachers(grid, 9, 1)).toThrow(/요일/);
    let err: unknown;
    try {
      freeTeachers(grid, 0, 99);
    } catch (e) {
      err = e;
    }
    expect((err as { status: number }).status).toBe(400);
  });
  it('W33-02 토요일까지 있는 학교는 5(토)도 된다, 범위 안은 그대로', () => {
    expect(slotError({ ...grid, days: 6 }, 5, 1)).toBeUndefined();
    expect(freeTeachers(grid, 0, 1).map((x) => x.name)).toEqual(['나']);
  });
});

describe('W-47 새 버전(청크) 오류', () => {
  it('W47-01 동적 import 실패를 알아본다', () => {
    expect(isChunkLoadError(new TypeError('Failed to fetch dynamically imported module: https://x/assets/a.js'))).toBe(true);
    expect(isChunkLoadError(Object.assign(new Error('x'), { name: 'ChunkLoadError' }))).toBe(true);
    expect(isChunkLoadError(new Error('Importing a module script failed.'))).toBe(true);
    expect(isChunkLoadError(new Error('Failed to fetch'))).toBe(false);
    expect(isChunkLoadError(undefined)).toBe(false);
  });
});
