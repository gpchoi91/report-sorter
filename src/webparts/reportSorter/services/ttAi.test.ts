import { TextDecoder } from 'util';
import { GraphError, toArrayBuffer } from './graph';
import { IAiRaw, TtAiError, aiDefaults, applyAi, askTt, buildAi, partsOf, readAnswer, readWhen, ttAiError } from './ttAi';
import { demoHourRows, fakeCopilot } from './ttAiDemo';
import { rowsPrompt, ttNow, wishPrompt } from './ttAiGuide';
import { demoDouble, demoDraft } from './ttDemo';
import { ITtDraft, avoidOf, emptyDraft, isJoin, jobsOf, pairsOf, teacherHours, teachersOf } from './ttMake';
import { ITtSheet, maskText, readTtFile, studentNamesIn } from './ttRead';

(globalThis as unknown as { TextDecoder: unknown }).TextDecoder = TextDecoder;

/** 코파일럿으로 채우기·말로 고치기. 이름과 시수는 모두 지어낸 것, 코파일럿은 흉내 */
const sheet = (rows: string[][], file: string = '시수표.xlsx', ocr?: boolean): ITtSheet => ({ file, part: '', ocr, rows: rows.map((r, i) => ({ n: i + 1, cells: r.map((text, c) => ({ c, text })).filter((x) => !!x.text) })) });
const wish = (d: ITtDraft, ...lines: string[]): ReturnType<typeof buildAi> => buildAi(d, { got: [{ sheet: -1, lines: readAnswer(lines.join('\n')).lines }], failed: [] }, []);
const put = (d: ITtDraft, ...lines: string[]): ITtDraft => {
  const r = wish(d, ...lines);
  return applyAi(d, r, aiDefaults(r));
};

describe('답 읽기', () => {
  it('표·목록·굵은 글씨·인용 표시로 꾸며 와도 읽고, 설명과 모양 줄은 뺀다', () => {
    const r = readAnswer(['알겠습니다.', '```', '| 시수 | 가온누리 | 1 | 국어 | 1-4 | 3 | - | - | 12 |', '- **못함**|<Person>가온누리</Person>|화 오후|빼 줘', '1. 이어서|1|음악|-|1|이어서', '시수|선생님|학년|과목|반|시간|이어서|합반|근거', '잡담|아무거나', '```', '끝'].join('\n'));
    expect(r.end).toBe(true);
    expect(r.lines).toEqual([
      { kind: '시수', f: ['가온누리', '1', '국어', '1-4', '3', '-', '-', '12'] },
      { kind: '못함', f: ['가온누리', '화 오후', '빼 줘'] },
      { kind: '이어서', f: ['1', '음악', '-', '1', '이어서'] }
    ]);
    expect(readAnswer('시수|가|1|국어|1|3|-|-|2').end).toBe(false);
  });
  it('여러 가지로 적은 시간을 칸으로 바꾼다', () => {
    const d = emptyDraft();
    const w = (t: string): string => (readWhen(d, t) || ['못 읽음']).join(' ');
    expect(w('화 5-7')).toBe('1-5 1-6 1-7');
    expect(w('화요일 오후')).toBe('1-5 1-6 1-7');
    expect(w('월·수 1')).toBe('0-1 2-1');
    expect(w('월, 수 1교시')).toBe('0-1 2-1');
    expect(w('금 종일')).toBe('4-1 4-2 4-3 4-4 4-5');
    expect(w('금')).toBe(w('금 종일'));
    expect(w('매일 1교시')).toBe('0-1 1-1 2-1 3-1 4-1');
    expect(w('1교시')).toBe(w('매일 1'));
    expect(w('화 5-7, 금 1,2')).toBe('1-5 1-6 1-7 4-1 4-2');
    expect(w('월~수 1')).toBe('0-1 1-1 2-1');
    expect(w('목 6교시 이후')).toBe('3-6 3-7');
    expect(w('토요일 오전')).toBe('못 읽음');
    expect(w('적당한 때')).toBe('못 읽음');
    expect(w('')).toBe('못 읽음');
  });
});

describe('적은 말 → 조건', () => {
  const d = demoDraft();
  it('못 하는 시간·나오는 요일·피할 시간', () => {
    expect(put(d, '못함|황슬기 선생님|화 오후|빼 줘').no['황슬기']).toEqual(['1-5', '1-6', '1-7']);
    // 월·수만 나오면 나머지 요일이 모두 못 하는 시간
    expect(put(d, '나옴|황슬기|월·수 종일|월수만').no['황슬기'].every((s) => ['1', '3', '4'].indexOf(s.charAt(0)) >= 0)).toBe(true);
    const a = put(d, '피하기|1|음악|매일 오후|오전으로');
    expect(avoidOf(a, { g: 1, sub: '음악' }).length).toBe(12);
    expect(a.no['황슬기']).toBeUndefined();
    // 선택과목은 맡은 선생님이 못 하는 시간으로
    const r = wish(d, '피하기|2|세계|매일 1|1교시 말고');
    const c = r.conds.find((x) => x.text.indexOf('임라온') === 0)!;
    expect(c.doubt).toBe('1학년 국사 수업도 그 시간에 못 들어갑니다');
    expect(put(d, '피하기|2|세계|매일 1|1교시 말고').no['임라온']).toBeUndefined();
    expect(applyAi(d, r, { ...aiDefaults(r), [c.id]: true }).no['임라온']).toEqual(['0-1', '1-1', '2-1', '3-1', '4-1']);
  });
  it('이어서·합반·함께 쓰는 곳·지킬 것·정해진 수업·교시', () => {
    const x = put(d, '이어서|-|음악|-|-|이어서', '함께|운동장|체육, 스포, 운동|3|세 반', '규칙|하루최대|4|하루', '규칙|하루한번|끔|두 번', '정해진|창체|수 5|-|창체', '교시|금|4|금요일');
    expect(jobsOf(x, '황슬기').filter((j) => j.sub === '음악').map(pairsOf)).toEqual([1]);
    expect(x.rooms.length).toBe(1);
    expect(x.rooms[0].max).toBe(3);
    expect([x.rules.maxDay, x.rules.once, x.periods[4]]).toEqual([4, false, 4]);
    expect(x.fixed.some((f) => f.name === '창체' && f.day === 2 && f.period === 5 && f.grades.length === 3)).toBe(true);
    const y = put(d, '합반|1|진로|도도담|1,2|합반');
    const js = jobsOf(y, '도도담').filter((j) => j.g === 1);
    expect(js.filter(isJoin).map((j) => j.cls)).toEqual([[1, 2]]);
    expect(js.filter((j) => !isJoin(j)).map((j) => j.cls)).toEqual([[3, 4, 5, 6, 7, 8, 9]]);
    expect(teacherHours(y, '도도담')).toBe(teacherHours(d, '도도담') - 1);
  });
  it('시수를 바꾸고 옮기고 뺀다', () => {
    const x = put(d, '빼기|황슬기|1|음악|1|한 반', '시수|구단비|1|음악|1|2|-|-|옮겨');
    expect(jobsOf(x, '황슬기').find((j) => j.sub === '음악')!.cls).toEqual([2, 3, 4, 5]);
    expect(teacherHours(x, '구단비')).toBe(teacherHours(d, '구단비') + 2);
    expect(jobsOf(put(d, '시수|황슬기|1|음악|-|3|-|-|세 시간'), '황슬기').find((j) => j.sub === '음악')!.h).toBe(3);
  });
  it('모르는 이름·못 하는 부탁은 까닭과 함께 따로 보인다', () => {
    const r = wish(d, '못함|없는분|화 1|빼 줘', '못함|황슬기|아무 때나|빼 줘', '이어서|1|진로|-|1|이어서', '안됨|토요일에 넣기|토요일은 안 됨', '합반|1|음악|-|5,6|다른 분');
    expect(r.conds).toEqual([]);
    expect(r.cant.length).toBe(5);
    expect(r.cant.map((x) => x.why).join(' ')).toContain('‘없는분’ 선생님이 없습니다');
  });
  it('이름이 같은 분은 과목으로 가리고, 모르면 묻는다', () => {
    const two = { ...d, jobs: d.jobs.map((j) => (j.t === '황슬기' ? { ...j, t: '이바다(음악)' } : j.t === '나노을' ? { ...j, t: '이바다(국어)' } : j)) };
    const raw: IAiRaw = { got: [{ sheet: -1, lines: readAnswer('못함|이바다|월 1|월요일\n이어서|1|국어|이바다|1|이어서').lines }], failed: [] };
    const r = buildAi(two, raw, []);
    expect(r.asks.map((a) => a.options)).toEqual([['이바다(국어)', '이바다(음악)']]);
    expect(r.conds.map((c) => c.label)).toEqual(['이어서']);
    const done = buildAi(two, raw, [], { [r.asks[0].id]: 1 });
    expect(done.conds.map((c) => c.text)).toContain('이바다(음악) 선생님, 월 1교시');
  });
});

describe('자료 → 시수', () => {
  const full = demoDouble();
  const s = sheet(demoHourRows(full));
  const read = async (d: ITtDraft, sheets: ITtSheet[], ask: (t: string) => Promise<string> = async (t) => fakeCopilot(t)): Promise<{ raw: IAiRaw; r: ReturnType<typeof buildAi> }> => {
    const raw = await askTt({ ask, draft: d, sheets, wish: '' });
    return { raw, r: buildAi(d, raw, sheets) };
  };
  it('60명 시수표를 나눠 읽어 빠짐없이 채운다', async () => {
    let n = 0;
    const { r } = await read(emptyDraft(), [s], async (t) => (n++, fakeCopilot(t)));
    expect(n).toBeGreaterThan(1);
    expect(n).toBe(partsOf([s]).length);
    expect(r.teachers.length).toBe(60);
    expect(r.teachers.filter((x) => x.doubts.length)).toEqual([]);
    const next = applyAi(emptyDraft(), r, aiDefaults(r));
    const plain = demoDraft();
    expect(teachersOf(next)).toEqual(teachersOf(plain));
    teachersOf(plain).forEach((t) => expect([t, teacherHours(next, t)]).toEqual([t, teacherHours(plain, t)]));
  });
  it('지금 있는 것과 같으면 바꿀 것이 없고, 이어서와 합반은 그대로 잇는다', async () => {
    const d = demoDraft();
    const { r } = await read(d, [s]);
    expect(r.teachers.every((x) => x.state === 'same')).toBe(true);
    const d2 = { ...d, jobs: d.jobs.map((j) => (j.sub === '음악' ? { ...j, pair: 1 } : j)) };
    expect((await read(d2, [s])).r.teachers.every((x) => x.state === 'same')).toBe(true);
  });
  it('1학년 자료만 올리면 2·3학년 수업은 그대로 둔다', async () => {
    const d = demoDraft();
    const one = sheet(demoHourRows({ ...d, jobs: d.jobs.filter((j) => j.g === 1).map((j) => (j.t === '황슬기' ? { ...j, h: 3 } : j)) }));
    const { r } = await read(d, [one]);
    const t = r.teachers.find((x) => x.t === '황슬기')!;
    expect([t.state, t.tags]).toEqual(['changed', ['음악 2시간에서 바뀜']]);
    const next = applyAi(d, r, aiDefaults(r));
    expect(jobsOf(next, '황슬기').some((j) => j.g === 2)).toBe(true);
    expect(teachersOf(next)).toEqual(teachersOf(d));
  });
  it('지어낸 이름, 합계가 다른 것, 사진에서 읽은 것은 체크를 끈 채로 보여 준다', async () => {
    const rows = [['성명', '학년', '과목', '1반', '2반', '계'], ['가온누리', '1', '국어', '3', '3', '6']];
    const bad = async (): Promise<string> => '시수|가온누리|1|국어|1|3|-|-|2\n합계|가온누리|6|2\n시수|홍길동|1|수학|1|3|-|-|2\n끝';
    const { r } = await read(emptyDraft(), [sheet(rows)], bad);
    const by = (t: string): string[] => r.teachers.find((x) => x.t === t)!.doubts;
    expect(by('가온누리')).toEqual(['자료의 합계는 6시간인데 읽은 것은 3시간']);
    expect(by('홍길동')).toEqual(['자료에서 이 이름을 찾지 못함']);
    expect(Object.values(aiDefaults(r))).toEqual([false, false]);
    const photo = await read(emptyDraft(), [sheet(rows, '사진.jpg', true)], async () => '시수|가온누리|1|국어|1,2|3|-|-|2\n끝');
    expect(photo.r.teachers[0].doubts).toEqual(['사진에서 읽은 글자']);
  });
  it('자료마다 시간이 다르면 묻고, 고른 쪽으로 채운다', async () => {
    const a = sheet([['성명', '학년', '과목', '1반'], ['가온누리', '2', '역학', '3']], '시수표.xlsx');
    const b = sheet([['성명', '학년', '과목', '1반'], ['가온누리', '2', '역학', '4']], '강사.xlsx');
    const ask = async (t: string): Promise<string> => `시수|가온누리|2|역학|1|${/강사\]/.test(t) ? 4 : 3}|-|-|2\n끝`;
    const { raw, r } = await read(emptyDraft(), [a, b], ask);
    expect(r.asks[0].options).toEqual(['3시간 (시수표)', '4시간 (강사)']);
    expect(r.teachers[0].doubts).toEqual(['시간이 자료마다 다름']);
    const pick = buildAi(emptyDraft(), raw, [a, b], { [r.asks[0].id]: 1 });
    expect([pick.teachers[0].jobs.map((j) => j.h), pick.teachers[0].doubts]).toEqual([[4], []]);
  });
  it('빠뜨린 줄과 못 읽은 부분을 알려 준다', async () => {
    const rows = [['성명', '학년', '과목', '1반'], ['가온누리', '1', '국어', '3'], ['나래솔', '1', '수학', '4']];
    const { r } = await read(emptyDraft(), [sheet(rows)], async () => '시수|가온누리|1|국어|1|3|-|-|2\n끝');
    expect(r.notes.join(' ')).toContain('쓰지 않은 줄이 있습니다. 빠진 선생님이 없는지 봐 주세요: 3');
  });
  it('답이 끊기면 반으로 나눠 다시 묻는다', async () => {
    const { raw, r } = await read(emptyDraft(), [s], async (t) => {
      const all = fakeCopilot(t).split('\n');
      return all.length > 40 ? all.slice(0, 20).join('\n') : all.join('\n');
    });
    expect(raw.failed).toEqual([]);
    expect(r.teachers.length).toBe(60);
    expect(r.teachers.filter((x) => x.doubts.length)).toEqual([]);
  });
});

describe('안 될 때는 짧은 한 줄만', () => {
  const RAW = '{"error":{"code":"Unauthorized","message":"Required scopes = [Sites.Read.All]","innerError":{"request-id":"0000"}}}';
  const run = async (ask: () => Promise<string>, licensed?: boolean): Promise<TtAiError> =>
    askTt({ ask, licensed: async () => licensed, draft: demoDraft(), sheets: [], wish: '황슬기 선생님 화요일 빼 줘' }).then(
      () => {
        throw new Error('안 막힘');
      },
      (e) => e as TtAiError
    );
  const no = (e: unknown) => async (): Promise<string> => Promise.reject(e);
  it('라이선스가 없으면 관리자에게 요청해 달라는 글만', async () => {
    const want = '코파일럿 라이선스가 없어 쓸 수 없습니다. 관리자에게 라이선스를 요청해 주세요.';
    expect((await run(no(new Error('Copilot license required')))).message).toBe(want);
    expect((await run(no(new GraphError(403, `User does not have a valid license ${RAW}`)))).message).toBe(want);
    // 까닭 없이 거절되면 내 라이선스를 한 번 보고 가린다
    expect((await run(no(new GraphError(403, RAW)), false)).message).toBe(want);
    expect((await run(no(new GraphError(403, RAW)), true)).kind).toBe('denied');
    expect((await run(no(new GraphError(403, RAW)))).kind).toBe('denied');
    expect((await run(async () => `You don't have a valid license. ${RAW}`)).kind).toBe('license');
  });
  it('다른 까닭도 한 줄이고, 원문은 글에 섞이지 않는다', async () => {
    const list: [unknown, string][] = [
      [new GraphError(429, RAW), 'busy'],
      [new GraphError(503, RAW), 'busy'],
      [new GraphError(401, RAW), 'login'],
      [new GraphError(0, '늦음', 'timeout'), 'slow'],
      [new GraphError(504, RAW), 'slow'],
      [new GraphError(0, '끊김', 'network'), 'offline'],
      [new GraphError(400, 'The message is too long'), 'long'],
      [{ errorCode: 'popup_window_error', message: 'x' }, 'popup'],
      [{ errorCode: 'user_cancelled', message: 'x' }, 'consent'],
      [new GraphError(500, RAW), 'other'],
      [undefined, 'other']
    ];
    for (const [e, kind] of list) {
      const x = ttAiError(e);
      expect(x.kind).toBe(kind);
      expect(x.message.length).toBeLessThan(60);
      expect(x.message).not.toMatch(/[{}]|error|Required/);
    }
    expect((await run(async () => '무엇을 도와드릴까요?')).kind).toBe('unread');
  });
  it('막히는 까닭이면 되풀이해 묻지 않는다', async () => {
    let n = 0;
    await run(async () => {
      n++;
      throw new Error('Copilot license required');
    });
    expect(n).toBe(1);
  });
  it('일부만 못 읽으면 읽은 것은 살리고 못 읽은 곳을 알려 준다', async () => {
    const s = sheet(demoHourRows(demoDraft()));
    let n = 0;
    const raw = await askTt({ ask: async (t) => (n++ === 1 ? Promise.reject(new GraphError(429, 'x')) : fakeCopilot(t)), draft: emptyDraft(), sheets: [s], wish: '' });
    expect(raw.failed.length).toBe(1);
    expect(raw.failed[0]).toMatch(/^시수표 \d+~\d+번째 줄$/);
    expect(raw.got.length).toBeGreaterThan(0);
  });
});

describe('보내는 글', () => {
  it('무엇을 하는 화면인지와 지금 채운 내용을 늘 함께 보낸다', () => {
    const d = demoDouble();
    const w = wishPrompt(d, '황슬기 화요일 오후 빼 줘');
    ['시간표 짜기', '이어서', '합반', '선택과목 묶음', '토요일 수업', '황슬기: ', '점심은 4교시 뒤', '황슬기 화요일 오후 빼 줘'].forEach((x) => expect(w).toContain(x));
    expect(w.length).toBeLessThan(9000);
    const r = rowsPrompt(d, '시수표', [], ['[2] A:황슬기']);
    expect(r).toContain('[2] A:황슬기');
    expect(r).not.toContain('황슬기: ');
    expect(ttNow(emptyDraft(), true)).toContain('아직 비어 있다');
  });
  it('학생 이름·학번·전화번호를 가리고 선생님 이름은 남긴다', () => {
    const st = [{ name: '나래솔' }, { name: '가온누리' }, { name: '솔비' }];
    const t = '가온누리 선생님, 나래솔은 10101, 010-1234-5678, 솔비치 1학년 2반 3시간, 나래솔';
    const names = studentNamesIn(t, st, ['가온누리(국어)']);
    expect(names).toEqual(['나래솔']);
    expect(maskText(t, names)).toBe('가온누리 선생님, ○○○은 #####, (가림), 솔비치 1학년 2반 3시간, ○○○');
  });
  it('csv와 엑셀을 줄과 칸으로 읽는다', async () => {
    const text = '성명,학년,과목\n가온누리,1,"국어, 문학"\n';
    const f = { name: '시수.csv', size: 50, arrayBuffer: async () => toArrayBuffer(Buffer.from(text)) } as unknown as File;
    const [s] = await readTtFile(f);
    expect(s.rows[1]).toEqual({ n: 2, cells: [{ c: 0, text: '가온누리' }, { c: 1, text: '1' }, { c: 2, text: '국어, 문학' }] });
    await expect(readTtFile({ name: '시수.xls', size: 1 } as File)).rejects.toThrow('.xlsx로 저장해');
  });
});
