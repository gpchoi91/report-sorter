import { TextDecoder } from 'util';
import { GraphError, toArrayBuffer } from './graph';
import { IAiRaw, TtAiError, aiDefaults, applyAi, askTt, buildAi, nextAsk, partsOf, readAnswer, readWhen, ttAiError } from './ttAi';
import { demoHourRows, fakeCopilot } from './ttAiDemo';
import { rowsPrompt, ttNow, wishPrompt } from './ttAiGuide';
import { demoDouble, demoDraft } from './ttDemo';
import { ITtDraft, avoidOf, emptyDraft, isJoin, jobsOf, pairsOf, teacherHours, teachersOf, withPeriods } from './ttMake';
import { ITtSheet, maskSheets, maskText, readTtFile, sheetText, studentNamesIn } from './ttRead';
import { setCertReaders } from './volunteerCert';

(globalThis as unknown as { TextDecoder: unknown }).TextDecoder = TextDecoder;

/** 코파일럿으로 채우기·말로 고치기. 이름과 시수는 모두 지어낸 것, 코파일럿은 흉내 */
const sheet = (rows: string[][], file: string = '시수표.xlsx', ocr?: boolean): ITtSheet => ({ file, part: '', ocr, rows: rows.map((r, i) => ({ n: i + 1, cells: r.map((text, c) => ({ c, text })).filter((x) => !!x.text) })) });
const uniqOf = (l: string[]): string[] => l.filter((x, i) => l.indexOf(x) === i);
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
    ["'끝'", '| 끝 | | |', '끝입니다.', '끝!', '(끝)', '## 끝', '끝[1]'].forEach((x) => expect([x, readAnswer(x).end]).toEqual([x, true]));
    ['3교시 끝', '끝나는 시간', '시수|끝'].forEach((x) => expect([x, readAnswer(x).end]).toEqual([x, false]));
    const forms = ['[시수]|가온|1|국어|1|3|-|-|[2]', '시수: 가온[1]|1|국어|1|3|-|-|2', '① 시수|가온|1|국어|1|3|-|-|2', '### 시수|가온|1|국어|1|3|-|-|2', '"시수|가온|1|국어|1|3|-|-|2"', '시수\t가온\t1\t국어\t1\t3\t-\t-\t2'];
    forms.forEach((x) => expect([x, readAnswer(x).lines]).toEqual([x, [{ kind: '시수', f: ['가온', '1', '국어', '1', '3', '-', '-', '2'] }]]));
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
    // 요일을 되풀이하지 않은 시간은 앞의 요일을 잇는다(온 주로 번지지 않게)
    expect(w('화 5교시부터 7교시까지')).toBe('1-5 1-6 1-7');
    expect(w('목요일 5교시 이후 종일')).toBe('3-5 3-6 3-7');
    expect(w('화 1,2교시와 5교시')).toBe('1-1 1-2 1-5');
    expect(w('화 1교시, 마지막 교시')).toBe('1-1 1-7');
    expect(w('월 오전 1')).toBe('0-1');
    expect(w('화 오후 5교시')).toBe('1-5');
    expect(w('화 오전, 오후')).toBe(w('화 종일'));
    expect(w('월요일과 수요일 오전')).toBe('0-1 0-2 0-3 0-4 2-1 2-2 2-3 2-4');
    expect(w('오후 전체')).toBe(w('매일 오후'));
    expect(w('화 점심 직후')).toBe('1-5');
    expect(w('화(5-7)')).toBe('1-5 1-6 1-7');
    expect(w('주중 1')).toBe(w('매일 1'));
    ['전 요일 1교시', '모든 요일 1교시', '1교시 매일'].forEach((x) => expect([x, w(x)]).toEqual([x, w('매일 1')]));
    expect(w('화요일마다 오후')).toBe(w('화 오후'));
    expect(w('매주 화 오후')).toBe(w('화 오후'));
    expect(w('5교시 화')).toBe('1-5');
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
    const x = put(d, '이어서|-|음악|-|-|이어서', '함께|운동장|체육, 스포, 운동|3|세 반', '규칙|하루최대|4|하루', '규칙|하루한번|끔|두 번', '정해진|창체|목 5|-|창체', '교시|금|4|금요일');
    expect(jobsOf(x, '황슬기').filter((j) => j.sub === '음악').map(pairsOf)).toEqual([1]);
    expect(x.rooms.length).toBe(1);
    expect(x.rooms[0].max).toBe(3);
    expect([x.rules.maxDay, x.rules.once, x.periods[4]]).toEqual([4, false, 4]);
    expect(x.fixed.some((f) => f.name === '창체' && f.day === 3 && f.period === 5 && f.grades.length === 3)).toBe(true);
    const y = put(d, '합반|1|진로|도도담|1,2|합반');
    const js = jobsOf(y, '도도담').filter((j) => j.g === 1);
    expect(js.filter(isJoin).map((j) => j.cls)).toEqual([[1, 2]]);
    expect(js.filter((j) => !isJoin(j)).map((j) => j.cls)).toEqual([[3, 4, 5, 6, 7, 8, 9]]);
    expect(teacherHours(y, '도도담')).toBe(teacherHours(d, '도도담') - 1);
  });
  it('나오는 날이 여러 줄이면 모으고, 다시 나오게 된 시간은 푼다', () => {
    const x = put(d, '나옴|황슬기|화 종일|화목', '나옴|황슬기|목 종일|화목');
    expect(x.no['황슬기'].filter((s) => s.charAt(0) === '1' || s.charAt(0) === '3')).toEqual([]);
    expect(x.no['황슬기'].length).toBe(7 + 6 + 5);
    const y = put(x, '나옴|황슬기|수 종일|수요일만');
    expect(y.no['황슬기'].filter((s) => s.charAt(0) === '2')).toEqual([]);
    expect(put(x, '풀기|황슬기|월 1-3|이제 돼요').no['황슬기'].length).toBe(18 - 3);
    expect(put(d, '못함|황슬기, 구단비|금 1|두 분').no['구단비']).toEqual(['4-1']);
  });
  it('정해진 수업은 그 학년만 바꾸고 여러 줄은 모은다', () => {
    const a = put(d, '정해진|자율|금 5|1-3|자율', '정해진|동아리|금 3|-|동', '정해진|동아리|금 4|-|동');
    expect(a.fixed.filter((f) => f.name === '동아리').map((f) => f.period)).toEqual([3, 4]);
    const b = put(a, '정해진|자율|수 6|1|1학년만');
    expect(b.fixed.filter((f) => f.name === '자율').map((f) => `${f.day}-${f.period}:${f.grades.join()}`)).toEqual(['4-5:2,3', '2-6:1']);
    // 교시 수를 줄인 뒤에 없는 교시
    const r = wish(d, '교시|수|7|수', '정해진|회의|수 6-7|-|회의');
    expect(r.conds.find((c) => c.label === '정해진 수업')!.text).toContain('수 6~7교시');
  });
  it('한 칸에 과목이 여럿이면 하나도 빠뜨리지 않는다', () => {
    const e = { ...d, rooms: [] };
    expect(put(e, '함께|운동장|체육, 스포, 운동|3|x').rooms).toEqual([{ name: '운동장', subs: ['체육', '스포', '운동'], max: 3 }]);
    expect(put(e, '함께|과학실|통과|2|x', '함께|과학실|실험|2|x').rooms[0].subs).toEqual(['통과', '실험']);
    expect((put(e, '피하기|1|국어·음악|매일 1|x').avoid || []).map((x) => x.sub).sort()).toEqual(['국어', '음악']);
    const r = wish(e, '피하기|1|체육, 미술|매일 1|x');
    expect([r.conds.length, r.cant.length]).toEqual([1, 1]);
    expect(r.cant[0].why).toContain('미술 수업이 없습니다');
  });
  it('옮기는 수업은 받는 쪽이 들어가지 못하면 빼기도 체크를 끈다', () => {
    const r = wish(d, '빼기|황슬기|1|음악|1~3|x', '시수|김새별|1|음악|1~3|2|-|-|x');
    expect(r.conds.map((c) => c.label)).toEqual(['빼기', '시수']);
    expect(r.conds[0].doubt).toContain('김새별 선생님의 시수와 함께');
    // 시간을 적지 않은 옮기기는 빼는 분의 시간을 잇고, 이미 있는 분이면 둘 다 체크
    const m = wish(d, '빼기|황슬기|1|음악|1|x', '시수|구단비|1|음악|1|-|-|-|x');
    expect(m.conds.map((c) => c.doubt)).toEqual([undefined, undefined]);
    expect(teacherHours(applyAi(d, m, aiDefaults(m)), '구단비')).toBe(teacherHours(d, '구단비') + 2);
  });
  it('교시 수를 바꿔 늘어나는 요일이나 빠지는 수업이 있으면 확인을 받는다', () => {
    expect(wish(d, '교시|매일|6|x').conds[0].doubt).toContain('금요일은 5교시에서 늘어납니다');
    expect(wish(d, '교시|수|4|x').conds[0].doubt).toMatch(/지금 있는 수 5교시 .*빠집니다/);
    expect(wish(d, '교시|월|6|x').conds[0].doubt).toBeUndefined();
    const v = put(d, '정해진|비움|목 7|1|x', '정해진|비움|화 7|1|x');
    expect(v.fixed.filter((f) => f.name === '비움').map((f) => f.day)).toEqual([3, 1]);
    expect(put(v, '정해진|비움|월 7|1|x').fixed.filter((f) => f.name === '비움').length).toBe(3);
    const w7 = { ...d, periods: [7, 7, 7, 7, 7] };
    expect(wish(w7, '정해진|비움|매일 7|1|x').conds.length).toBe(1);
  });
  it('두 분이 되거나 교시 수에 매인 것은 확인을 받는다', () => {
    // 빼기가 다른 수업이거나 못 찾은 것이면 그 반에는 두 분이 남는다
    ['빼기|황슬기|2|미비|9|x', '빼기|황슬기|1|음악실기|5|x'].forEach((x) => expect(wish(d, x, '시수|구단비|1|음악|5|2|-|-|x').conds.find((c) => c.label === '시수')!.doubt).toContain('황슬기 선생님도'));
    // 이름이 같은 두 분 가운데 누구인지 답하기 전에는 빼기만 들어가지 않는다
    const two = { ...d, jobs: d.jobs.map((j) => (j.t === '구단비' ? { ...j, t: '이바다(국)' } : j.t === '나노을' ? { ...j, t: '이바다(수)' } : j)) };
    expect(wish(two, '빼기|황슬기|1|음악|5|x', '시수|이바다|1|영어|5|2|-|-|x', '시수|이바다|1|음악실|5|2|-|-|x').asks.length).toBe(1);
    const grow = wish(d, '교시|수·금|6|x', '정해진|동아리|금 6|-|x');
    expect(grow.conds.map((c) => !!c.doubt)).toEqual([false, false]);
    const cutDay = wish(d, '교시|매일|6|x', '정해진|동아리|금 6|-|x');
    expect(cutDay.conds.map((c) => !!c.doubt)).toEqual([true, true]);
    // 하루를 통째로 비우던 분은 교시가 늘어도 통째로
    const off = put(put(d, '못함|황슬기|금 종일|x'), '교시|금|6|x');
    expect(off.no['황슬기'].indexOf('4-6') >= 0).toBe(true);
    expect(wish(d, '합반|1|진로|도도담|1-3, 1-4|x').conds.map((c) => c.text)).toEqual(['1학년 진로 3~4반을 한꺼번에(도도담)']);
    expect(wish(d, '규칙|하루최대|' + d.rules.maxDay + '|x').conds[0].doubt).toBe('지금도 그렇게 되어 있습니다');
    expect(readWhen(d, '오전 화, 오후 목')).toBeUndefined();
  });
  it('체크된 것만 넣어도 두 분이 되거나 맡은 분이 사라지지 않는다', () => {
    const on = (...l: string[]): ITtDraft => put(d, ...l);
    const count = (x: ITtDraft, sub: string, c: number): number => x.jobs.filter((j) => j.g === 1 && j.sub === sub && j.cls.indexOf(c) >= 0).length;
    const a = on('빼기|황슬기|-|-|-|x', '시수|구단비|1|음악|1~5|2|-|-|x', '시수|김새별|2|미비|9,10|2|-|-|x');
    expect([1, 2, 3, 4, 5].map((c) => count(a, '음악', c))).toEqual([1, 1, 1, 1, 1]);
    const b = on('빼기|황슬기|1|음악|1-5|x', '시수|구단비|1|음악|1~5|2|-|-|x');
    expect([1, 5].map((c) => count(b, '음악', c))).toEqual([1, 1]);
    // 원래 여러 분이 나눠 맡는 과목은 묻지 않는다
    const share = d.jobs.filter((j) => j.g === 1 && j.sub === '통과');
    expect(uniqOf(share.map((j) => j.t)).length).toBeGreaterThan(2);
    expect(wish(d, `시수|${share[0].t}|1|통과|${share[0].cls.join(',')}|${share[0].h + 1}|-|-|x`).conds[0].doubt).toBeUndefined();
    // 없는 교시가 섞인 못함, 이름만 다른 같은 곳
    expect(wish(d, '못함|황슬기|수 5-7|x').conds[0].doubt).toBeUndefined();
    expect(wish(d, '함께|운동장|체육, 스포, 운동|4|x').conds[0].doubt).toBeUndefined();
    // 같은 이름을 1학년만 새로 정하면 2·3학년 것이 빠지는 것은 알린다
    expect(wish(d, '교시|수|4|x', '정해진|자율|금 5|1|x').conds.find((c) => c.label === '교시 수')!.doubt).toContain('자율');
    const step = (n: number, x: ITtDraft): ITtDraft => withPeriods(x, 2, n);
    const half = { ...d, no: { 황슬기: ['2-1', '2-2', '2-3', '2-4'] } };
    expect(step(6, step(4, half)).no['황슬기'].length).toBe(4);
  });
  it('표가 여럿이거나 앞에 긴 글이 있어도 덩이마다 제 머리글을 붙인다', () => {
    const cells = (l: string[]): ITtSheet['rows'][0]['cells'] => l.map((text, c) => ({ c, text }));
    const rows: ITtSheet['rows'] = [];
    const add = (...l: string[]): void => { rows.push({ n: rows.length + 1, cells: cells(l) }); };
    for (let i = 0; i < 14; i++) add(`운영 방침 ${i + 1}번 글입니다`);
    [1, 2, 3].forEach((g) => {
      add(`${g}학년`);
      add('성명', '과목', '반', '시수');
      for (let i = 0; i < 60; i++) add(`가나${String.fromCharCode(0xac00 + i * 28)}`, '과목이름이조금긴것', '1,2,3,4,5,6,7,8', '2');
    });
    const parts = partsOf([{ file: 'a.hwpx', part: '', rows }]);
    expect(parts.length).toBeGreaterThan(2);
    parts.filter((x) => x.rows[0].cells.length > 1).forEach((x) => {
      const grade = rows.filter((r) => r.n < x.rows[0].n && /^[123]학년$/.test(r.cells[0].text)).pop()!.cells[0].text;
      const head = x.head.map((r) => r.cells[0].text);
      expect(head).toContain(grade);
      expect(head).toContain('성명');
      expect(head.filter((t) => /^[123]학년$/.test(t))).toEqual([grade]);
    });
  });
  it('성명 칸을 두 줄로 합쳤거나, 직위 열에 교사가 있거나, 담당만 적은 표도 머리글을 바로 붙인다', () => {
    const make = (top: string[][], body: (i: number) => string[], n: number): ITtSheet => sheet(top.concat(Array.from({ length: n }, (_, i) => body(i))));
    const heads = (s: ITtSheet): string[] => partsOf([s]).slice(1).map((x) => x.head.map((r) => r.cells.map((c) => c.text).join(' ')).join('/'));
    const nm = (i: number): string => `가나${String.fromCharCode(0xac00 + i * 28)}`;
    const a = heads(make([['2027 시수표'], ['성명', '1학년', '1학년', '2학년', '계'], ['성명', '국어(4)', '영어(4)', '문학(3)', '계']], (i) => [nm(i), '1,2,3,4,5,6,7,8,9,10', '1,2,3,4,5', '4,5,6,7,8', '18'], 130));
    expect(a.length).toBeGreaterThan(0);
    a.forEach((x) => expect(x).toContain('2027 시수표/성명 1학년 1학년 2학년 계/성명 국어(4)'));
    const b = heads(make([['번호', '직위', '성명', '과목', '학년', '반', '시수']], (i) => [`${i + 1}`, i % 9 ? '교사' : '부장', nm(i), '과목이름이긴것', '1', '1,2,3,4,5,6', '3'], 160));
    expect(b.length).toBeGreaterThan(0);
    b.forEach((x) => expect(x).toContain('번호 직위 성명'));
    const c = [1, 2, 3].reduce((l: string[][], g) => l.concat([[`${g}학년`], ['과목', '담당', '반', '시수']], Array.from({ length: 60 }, (_, i) => ['과목이름이조금긴것', nm(i), '1,2,3,4,5,6,7,8', '2'])), []);
    const last = heads(sheet(c)).pop()!;
    expect(last).toContain('3학년/과목 담당');
    expect(last).not.toContain('1학년');
    // 반별 표(칸마다 선생님 이름), 옆으로 합친 [1학년] 제목
    const top = Array.from({ length: 10 }, (_, i) => `${i + 1}반`);
    ['1학년', '[1학년]'].forEach((t) => {
      const e = [1, 2, 3].reduce((l: string[][], g) => l.concat([Array.from({ length: 12 }, () => t.replace('1', `${g}`)), ['과목', '시수', ...top]], Array.from({ length: 16 }, (_, i) => [`과목${i}`, '3', ...top.map((x, k) => nm(i * 10 + k))])), []);
      const one = sheet(e);
      partsOf([one]).slice(1).forEach((x) => {
        const g = one.rows.filter((r) => r.n < x.rows[0].n && /학년/.test(r.cells[0].text)).pop()!.cells[0].text;
        expect(x.head.map((r) => r.cells[0].text).filter((y) => /학년/.test(y))).toEqual(/학년/.test(x.rows[0].cells[0].text) ? [] : [g]);
      });
    });
    // 학년 칸과 비고에 N학년이 둘 있어도 보통 줄은 머리글이 아니다
    const r = heads(make([['번호', '직위', '성명', '학년', '과목', '반', '시수', '비고']], (i) => [`${i + 1}`, '교사', nm(i), '3학년', '과목이름이긴것', '1,2,3,4,5,6', '3', '1학년 3반 담임'], 160));
    expect(r.length).toBeGreaterThan(0);
    r.forEach((x) => expect(x).toContain('번호 직위 성명'));
  });
  it('여러 쪽 PDF는 칸 수가 같은 쪽을 한 자료로 잇고, 못 읽은 시수표는 알린다', async () => {
    const page = (n: number, l: string[][]): { rows: { c: number; text: string }[][] } => ({ rows: l.map((r) => r.map((text, c) => ({ c, text }))).slice(0, n) });
    const body = [['가나래', '국어', '1', '1,2', '4'], ['고다솜', '수학', '1', '1,2', '4']];
    const tool = (last: string[][]): void => setCertReaders(async () => ({ readPlain: async () => ({ ocr: false, pages: [page(9, [['성명', '과목', '학년', '반', '시수'], ...body]), page(9, last)] }) }) as never);
    const file = { name: '시수표.pdf', size: 9 } as unknown as File;
    tool([['권마루', '영어', '1', '1,2', '4']]);
    const one = await readTtFile(file);
    expect(one).toHaveLength(1);
    expect(one[0].rows.map((r) => r.n)).toEqual([1, 2, 3, 4]);
    tool([['권마루', '영어', '1'], ['김새론', '영어', '2'], ['나노을', '영어', '3']]);
    const two = await readTtFile(file);
    expect(two.map((s) => s.part)).toEqual(['1쪽', '2쪽']);
    setCertReaders(undefined);
    const got = (sheets: ITtSheet[]): string[] => buildAi(emptyDraft(), { got: [{ sheet: 0, lines: readAnswer('시수|가나래|1|국어|1,2|4|-|-|2\n시수|고다솜|1|수학|1,2|4|-|-|3\n끝').lines }, { sheet: 1, lines: [] }], failed: [] }, sheets).notes;
    expect(got(two).join()).toContain('시수표 2쪽에서는 시수를 찾지 못했습니다');
    // 시수표가 아닌 참고 자료는 알리지 않는다
    const other = sheet([['순', '성명', '업무', '비고'], ...['가', '나', '다', '라'].map((x, i) => [`${i + 1}`, `${x}나래`, '업무', '없음'])], '업무분장.xlsx');
    expect(got([two[0], other]).join()).not.toContain('찾지 못했습니다');
  });
  it('순서가 달라도, 시각이나 모르는 줄이 섞여도 말없이 틀리지 않는다', () => {
    const a = put(d, '못함|구단비|수 1|x', '나옴|구단비|월·수 종일|x').no['구단비'];
    expect(a.indexOf('2-1') >= 0).toBe(true);
    expect(a.indexOf('2-2')).toBe(-1);
    expect(wish(d, '못함|황슬기|화 15:00-16:00|x').cant[0].why).toContain('몇 교시인지');
    expect(wish(d, '못함|황슬기|금 6|x').cant[0].why).toContain('없는 교시');
    expect(wish(d, '비움|매일 7|1|x').cant.length).toBe(1);
    const p = put(d, '이어서|1|진로|도도담|1|x', '시수|도도담|1|진로|-|2|-|-|x');
    expect(jobsOf(p, '도도담').filter((j) => j.g === 1).map((j) => [j.h, pairsOf(j)])).toEqual([[2, 1]]);
    const two = { ...d, jobs: d.jobs.map((j) => (j.t === '황슬기' ? { ...j, t: '이바다(음악)' } : j.t === '나노을' ? { ...j, t: '이바다(국어)' } : j)) };
    const r = wish(two, '시수|이바다|1|음악|1|3|-|-|x');
    expect([r.asks.length, r.conds[0].text.indexOf('이바다(음악)')]).toEqual([0, 0]);
  });
  it('반이나 학년을 못 읽으면 모두로 넓히지 않는다', () => {
    expect(wish(d, '빼기|황슬기|1|음악|1–2|x').conds[0].doubt).toContain('1~2반이 맞는지');
    expect(put(d, '빼기|황슬기|1|음악|1∼2|x').jobs.find((j) => j.t === '황슬기' && j.sub === '음악')!.cls).toEqual([3, 4, 5]);
    expect(put(d, '빼기|황슬기|1|음악|1반과 2반|x').jobs.find((j) => j.t === '황슬기' && j.sub === '음악')!.cls).toEqual([3, 4, 5]);
    expect(wish(d, '빼기|황슬기|1|음악|앞 반들|x', '합반|1|진로|도도담|앞쪽|x', '시수|황슬기|1|음악|몇 반|3|-|-|x').conds).toEqual([]);
    expect(wish(d, '합반|1|진로|도도담|1·2, 3·4|x').conds.map((c) => c.text)).toEqual(['1학년 진로 1~2반을 한꺼번에(도도담)', '1학년 진로 3~4반을 한꺼번에(도도담)']);
    const a = put(d, '피하기|1,2|진로|매일 1|x');
    expect((a.avoid || []).map((x) => x.g)).toEqual([1, 2]);
    expect(wish(d, '규칙|하루한번|꺼짐|x').conds[0].text).toContain('두 번 해도 됨');
    expect(wish(d, '규칙|하루한번|글쎄|x').conds).toEqual([]);
  });
  it('새 선생님의 조건, 두 분이 되는 반, 다른 곳에 있는 과목은 확인을 받는다', () => {
    const r = wish(d, '시수|김새별|1|국어|1|2|-|-|새로', '못함|김새별|금 종일|금요일', '시수|구단비|1|음악|1|2|-|-|옮겨');
    expect(r.cant).toEqual([]);
    expect(r.conds.map((c) => !!c.doubt)).toEqual([true, true, true]);
    expect(r.conds[1].doubt).toContain('황슬기 선생님도');
    expect(wish(d, '함께|체육관|체육|4|x').conds[0]).toMatchObject({ doubt: expect.stringContaining('지금 ‘체육’에 3개 반까지') });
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
  it('이름이 같은 분은 괄호 글자가 짧아도 알아보고, 모르겠으면 체크를 끈다', () => {
    const names = ['이바다(국어)', '이바다(음악)'];
    const rows = [['성명', '학년', '과목', '1반'], ['이바다(국)', '1', '국어', '3'], ['이바다(음)', '1', '음악', '2']];
    const raw = { got: [{ sheet: 0, lines: readAnswer('시수|이바다(국)|1|국어|1|3|||2\n시수|이바다(음)|1|음악|1|2|||3\n끝').lines }], failed: [] };
    expect(buildAi({ ...emptyDraft(), names }, raw, [sheet(rows)]).teachers.map((x) => x.t).sort()).toEqual(names);
    // 자료에 따로 적힌 두 분은 합치지 않는다
    const two = { got: [{ sheet: 0, lines: readAnswer('시수|이바다(사회)|1|사회|1|3|||2\n시수|이바다(사회문화)|1|사회문화|1|2|||3\n끝').lines }], failed: [] };
    const both = [['성명', '학년', '과목', '1반'], ['이바다(사회)', '1', '사회', '3'], ['이바다(사회문화)', '1', '사회문화', '2']];
    const r2 = buildAi({ ...emptyDraft(), names: ['이바다(사회)'] }, two, [sheet(both)]).teachers;
    expect(r2.map((x) => [x.t, x.doubts.length > 0])).toEqual([['이바다(사회)', false], ['이바다(사회문화)', true]]);
    const one = buildAi({ ...emptyDraft(), names: ['이바다'] }, raw, [sheet(rows)]).teachers;
    expect(one.length).toBe(2);
    one.forEach((x) => expect(x.doubts.join()).toContain('이미 있는 이바다 선생님과 다른 분인지'));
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
    expect(by('홍길동')).toContain('자료에서 이 이름을 찾지 못함');
    expect(Object.values(aiDefaults(r))).toEqual([false, false]);
    const photo = await read(emptyDraft(), [sheet(rows, '사진.jpg', true)], async () => '시수|가온누리|1|국어|1,2|3|-|-|2\n끝');
    expect(photo.r.teachers[0].doubts).toEqual(['사진에서 읽은 글자']);
  });
  it('못 읽은 줄이 있는 선생님은 체크를 끄고, 그 수업을 지우지 않는다', async () => {
    const d = demoDraft();
    const t = '황슬기';
    const rows = [['성명', '학년', '과목', '반', '시간'], [t, '1', '음악', '1-5', '2'], ['', '2', '음감', '여러', '3']];
    const { r } = await read({ ...d, jobs: d.jobs.concat({ id: 'x', t, g: 2, sub: '음감', cls: [], blk: ['A'], h: 3 }) }, [sheet(rows)], async () => `시수|${t}|1|음악|1~5|2|-|-|2\n시수|${t}|2|음감|여러|3|-|-|3\n끝`);
    expect(r.teachers[0].doubts).toEqual(['못 읽은 줄이 1개 있음']);
    expect(r.teachers[0].jobs.some((j) => j.sub === '음감')).toBe(true);
  });
  it('맞게 읽은 것은 괜히 의심하지 않는다', async () => {
    const one = async (rows: string[][], ...l: string[]): Promise<string[][]> => (await read(emptyDraft(), [sheet(rows)], async () => l.concat('끝').join('\n'))).r.teachers.map((x) => x.doubts);
    const head = ['성명', '학년', '과목', '시수', '반'];
    expect(await one([head, ['가온누리', '1', '음악', '2', '1,2'], ['나래솔', '1', '국어', '4', '1-4']], '시수|가온누리|1|음악|1,2|2|-|-|2', '시수|나래솔|1|국어|1-4|4|-|-|3')).toEqual([[], []]);
    // 합계에 창체가 든 표
    expect(await one([['성명', '학년', '과목', '1반', '2반', '창체', '총시수'], ['가온누리', '1', '음악', '6', '6', '2', '14']], '시수|가온누리|1|음악|1,2|6|-|-|2', '합계|가온누리|14|2')).toEqual([[]]);
    // 학년 칸 없이 '1-5'만 있으면 묻는다
    expect((await one([['성명', '과목', '시수', '학년-반'], ['가온누리', '음악', '2', '1-5']], '시수|가온누리|1|음악|1-5|2|-|-|2'))[0][0]).toContain('1~5반이 맞는지');
    // 과목이 가려진 줄은 넣지 않는다
    expect(await one([head, ['가온누리', '3', '○○○', '3', '1,2']], '시수|가온누리|3|○○○|1,2|3|-|-|2')).toEqual([]);
  });
  it('체크가 꺼진 선생님에게만 걸리는 조건은 함께 체크하라고 알린다', async () => {
    const s1 = sheet([['성명', '학년', '과목', '1반'], ['가온누리', '1', '국어', '3']], '사진.jpg', true);
    const raw: IAiRaw = { got: [{ sheet: 0, lines: readAnswer('시수|가온누리|1|국어|1|3|-|-|2').lines }, { sheet: -1, lines: readAnswer('못함|가온누리|월 1|x\n이어서|1|국어|-|1|x').lines }], failed: [] };
    const r = buildAi(emptyDraft(), raw, [s1]);
    expect(r.conds.map((c) => !!c.doubt)).toEqual([true, true]);
  });
  it('엉뚱한 선생님, 더한 시간, 이름이 같은 두 분, 가린 이름을 가려낸다', async () => {
    const rows = [['교과', '성명', '학년', '과목', '1반', '2반', '계'], ['국어', '가온누리', '1', '국어', '4', '4', '8'], ['', '', '2', '문학', '3', '3', '6'], ['', '나래솔', '1', '국어', '4', '4', '8']];
    const { r } = await read(emptyDraft(), [sheet(rows)], async () => '시수|가온누리|1|국어|1,2|8|-|-|2\n시수|나래솔|2|문학|1,2|3|-|-|3\n시수|○○○|1|국어|1,2|4|-|-|4\n끝');
    expect(r.teachers.map((x) => x.doubts)).toEqual([['8시간은 반마다가 아니라 모두 더한 시간으로 보임'], ['3번째 줄은 가온누리 선생님의 줄로 보임']]);
    expect(r.notes.join(' ')).toContain('가린 이름');
    const one = { ...emptyDraft(), jobs: [{ id: 'a', t: '가온누리', g: 1, sub: '국어', cls: [1], blk: [], h: 3 }] };
    const two = await read(one, [sheet([['성명', '학년', '과목', '1반'], ['가온누리(국)', '1', '국어', '3'], ['가온누리(수)', '1', '수학', '3']])], async () => '시수|가온누리(국)|1|국어|1|3|-|-|2\n시수|가온누리(수)|1|수학|1|3|-|-|3\n끝');
    expect(two.r.teachers.map((x) => x.t)).toEqual(['가온누리(국)', '가온누리(수)']);
  });
  it('나눈 자료에는 바로 위의 교과와 이름 줄을 붙이고, 이름이 적힌 줄에서 끊는다', () => {
    const rows = [['안내'], ['안내 둘'], ['안내 셋'], ['안내 넷'], ['교과', '성명', '학년', '과목', '1반', '계']];
    for (let i = 0; i < 90; i++) rows.push([i % 30 ? '' : `교과${i / 30}`, i % 3 ? '' : `가온${i}`, '1', `아주 긴 과목 이름 ${i} 가나다라마바사`, '3', '3']);
    const parts = partsOf([sheet(rows)]);
    expect(parts.length).toBeGreaterThan(1);
    parts.slice(1).forEach((p) => {
      const at = p.rows[0].n - 6;
      expect(at % 3).toBe(0);
      const heads = p.head.map((r) => r.cells.map((c) => c.text).join(' ')).join('/');
      expect(heads).toContain('교과 성명 학년');
      if (at % 30) expect(heads).toContain(`교과${Math.floor(at / 30)}`);
    });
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
  it('끝이라는 글이 없어도 줄을 다 썼으면 한 번에 끝낸다', async () => {
    let n = 0;
    const { raw } = await read(emptyDraft(), [s], async (t) => (n++, fakeCopilot(t).replace(/\n끝$/, '')));
    expect([n, raw.failed, raw.cut]).toEqual([partsOf([s]).length, [], []]);
  });
  it('적은 말은 자료를 읽은 뒤 그 선생님들을 함께 알려 주며 묻는다', async () => {
    const asked: string[] = [];
    await askTt({ ask: async (t) => (asked.push(t), fakeCopilot(t)), draft: emptyDraft(), sheets: [s], wish: '황슬기 선생님은 화요일 오후 빼 줘' });
    expect(asked[asked.length - 1]).toContain('[적은 말]');
    expect(asked[asked.length - 1]).toContain('황슬기: 1학년 음악');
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
  it('도중에 막히면 나머지도 바로 멈춘다', async () => {
    const s = sheet(demoHourRows(demoDraft()).concat(demoHourRows(demoDraft())));
    let n = 0;
    const seen: number[] = [];
    const go = askTt({ ask: async (t) => (++n === 2 ? Promise.reject(new GraphError(0, 'x', 'network')) : (await new Promise((resolve) => setTimeout(resolve, 20)), fakeCopilot(t))), draft: emptyDraft(), sheets: [s], wish: '가', on: (k) => seen.push(k) });
    await expect(go).rejects.toThrow('인터넷이 끊겼습니다');
    const [asked, told] = [n, seen.length];
    await new Promise((resolve) => setTimeout(resolve, 80));
    expect([n, seen.length]).toEqual([asked, told]);
  });
  it('클로드는 도중에 막혀도 이미 받은 답을 버리지 않고, 못 읽은 곳을 빠짐없이 알려 준다', async () => {
    const s = sheet(demoHourRows(demoDraft()).concat(demoHourRows(demoDraft())));
    const all = partsOf([s]).length;
    let n = 0;
    const raw = await askTt({ by: 'claude', ask: async (t) => (++n === 3 ? Promise.reject(new TtAiError('offline')) : fakeCopilot(t)), draft: emptyDraft(), sheets: [s], wish: '가' });
    expect(raw.got.length).toBeGreaterThan(0);
    expect(raw.got.length + raw.failed.length).toBe(all + 1);
    expect(n).toBeLessThan(all);
    expect(buildAi(emptyDraft(), raw, [s]).notes[0]).toMatch(/^도중에 멈춰 온 데까지만/);
    // 하나도 못 받았으면 까닭만
    await expect(askTt({ by: 'claude', ask: async () => Promise.reject(new TtAiError('credit')), draft: emptyDraft(), sheets: [s], wish: '' })).rejects.toThrow('남은 금액');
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
    ['나 래 솔', '나 래솔', '나래솔에게', '나래솔도', '나래솔이랑', '나래솔이는', '나래솔이한테', '나래솔입니다', '나래솔부', '담임나래솔', '학생나래솔', '3반나래솔', '1학년나래솔'].forEach((x) => {
      expect([x, studentNamesIn(x, st, [])]).toEqual([x, ['나래솔']]);
      expect(maskText(x, ['나래솔'])).toContain('○○○');
    });
    expect(maskText('2-3-12, 02-123-4567', [])).toBe('#-#-#, (가림)');
    expect(maskText('1학년 3반 2번 이어서, 2학년 3반 12번 학생', [])).toBe('1학년 3반 2번 이어서, #학년 #반 #번 학생');
    // 흔한 말과 같은 이름은 학생이라고 적혔거나 학번이 있는 줄에서만, 선생님 이름은 겹쳐도 그대로
    const few = [{ name: '이상' }, { name: '기하' }, { name: '김지' }];
    expect(studentNamesIn('3시간 이상, 기하 4시간, 김지은 선생님', few, ['김지은'])).toEqual([]);
    expect(studentNamesIn('기하 학생\n10203 | 이상 | 3', few, [])).toEqual(['이상', '기하']);
    const near = [{ name: '이솔비' }];
    expect(studentNamesIn('이솔 3시간, 이솔비 학생은', near, ['이솔'])).toEqual(['이솔비']);
    expect(maskText('이솔 3시간, 이솔비 학생은', ['이솔비'], ['이솔'])).toBe('이솔 3시간, ○○○ 학생은');
    expect(maskText('3시간 이상, 김지은 4시간, 김지는', ['이상', '김지'], ['김지은'])).toBe('3시간 이상, 김지은 4시간, ○○○는');
    // 파일 이름과 시트 이름에 든 이름도
    const s1: ITtSheet = { file: '나래솔 시간표.xlsx', part: '나래솔', rows: [] };
    expect(maskSheets([s1], studentNamesIn(sheetText([s1]), st, []))[0]).toMatchObject({ file: '○○○ 시간표.xlsx', part: '○○○' });
  });
  it('csv와 엑셀을 줄과 칸으로 읽는다', async () => {
    const text = '성명,학년,과목\n가온누리,1,"국어, 문학"\n';
    const f = { name: '시수.csv', size: 50, arrayBuffer: async () => toArrayBuffer(Buffer.from(text)) } as unknown as File;
    const [s] = await readTtFile(f);
    expect(s.rows[1]).toEqual({ n: 2, cells: [{ c: 0, text: '가온누리' }, { c: 1, text: '1' }, { c: 2, text: '국어, 문학' }] });
    const csv = async (t: string): Promise<string[]> => (await readTtFile({ name: '시수.csv', size: 50, arrayBuffer: async () => toArrayBuffer(Buffer.from(t)) } as unknown as File))[0].rows.map((r) => r.cells.map((c) => `${c.c}:${c.text}`).join(' '));
    expect(await csv('성명,과목,1반,2반,3반\n"가온누리\n(기간제)",국어,2026-01-04,3,3\n,,3,3,3\n')).toEqual(['0:성명 1:과목 2:1반 3:2반 4:3반', '0:가온누리 (기간제) 1:국어 2:1-4 3:3 4:3', '2:3 3:3 4:3']);
    await expect(readTtFile({ name: '시수.xls', size: 1 } as File)).rejects.toThrow('.xlsx로 저장해');
  });
});

/** 2026-12-28 진짜 클로드(오퍼스·소넷·하이쿠·페이블) 시험에서 나온 답의 모양. 이름은 지어낸 것 */
describe('자료를 읽다가 나온 물음', () => {
  const rows = [
    ['성명', '학년', '과목', '1반', '2반', '계'],
    ['가온누리', '1', '통합과학', '4', '4', '8'],
    ['나래솔', '1', '국어', '4', '4', '8'],
    ['다온빛', '2', '물리학', '3', '3', '6'],
    ['', '※ 과학실은 같은 시간에 2개 반까지']
  ];
  const hours = ['시수|가온누리|1|통합과학|1,2|4|-|-|2', '합계|가온누리|8|2', '시수|나래솔|1|국어|1,2|4|-|-|3', '시수|다온빛|2|물리학|1,2|3|-|-|4'];
  /** from = 자료에서, said = 적은 말에서, over = 자료의 물음에 고른 답에서 */
  const rawOf = (from: string[], said: string[] = [], over: string[] = []): IAiRaw => {
    const part = (sheetNo: number, l: string[], more: object = {}): IAiRaw['got'] => (l.length ? [{ sheet: sheetNo, lines: readAnswer(l.join('\n')).lines, ...more }] : []);
    return { got: part(0, hours.concat(from)).concat(part(-1, said), part(-1, over, { over: true })), failed: [] };
  };
  const build = (raw: IAiRaw, a = {}): ReturnType<typeof buildAi> => buildAi(emptyDraft(), raw, [sheet(rows)], a);
  const NONE = { wish: [], sheet: [] };
  const Q = '과학실을 쓰는 과목은 무엇인가요?';

  it('어느 과목이 쓰는지 안 적힌 과학실에 모든 과목을 넣지 않고, 고르면 다시 묻지 않고 바로 넣는다', () => {
    const raw = rawOf(['함께|과학실|-|2|5', `질문|${Q}|통합과학만; 통합과학, 물리학`]);
    const ID = 'room|과학실|통합과학만;통합과학, 물리학';
    const r = build(raw);
    expect(r.conds).toEqual([]);
    expect(r.asks).toEqual([{ id: ID, text: Q, options: ['통합과학만', '통합과학, 물리학'], says: ['과학실: 통합과학', '과학실: 통합과학, 물리학'] }]);
    const rooms = (i: number): ITtDraft['rooms'] => {
      const x = build(raw, { [ID]: i });
      return applyAi(emptyDraft(), x, aiDefaults(x)).rooms;
    };
    expect(rooms(0)).toEqual([{ name: '과학실', subs: ['통합과학'], max: 2 }]);
    expect(rooms(1)).toEqual([{ name: '과학실', subs: ['통합과학', '물리학'], max: 2 }]);
  });
  it('고를 과목이 없으면 넣지 못한 말로 알리고, 과목만 다시 오면 자료의 반 수를 잇는다', () => {
    const r = build(rawOf(['함께|과학실|-|2|5']));
    expect([r.conds, r.asks]).toEqual([[], []]);
    expect(r.cant).toEqual([{ text: '과학실은 같은 시간에 2개 반까지', why: expect.stringContaining('어느 과목이 쓰는지') }]);
    const again = build(rawOf(['함께|과학실|-|2|5', `질문|${Q}|통합과학; 물리학`], [], ['함께|과학실|통합과학|-|통합과학']));
    expect(again.conds.map((c) => c.text)).toEqual(['과학실(통합과학), 같은 시간에 2개 반까지']);
    expect([again.asks, again.cant]).toEqual([[], []]);
  });
  it('이어서 하는 횟수를 물음에 답해 다시 정하면 자료에서 읽은 것은 겹쳐 나오지 않는다', () => {
    const r = build(rawOf(['이어서|1|통합과학|-|-|5'], [], ['이어서|1|통합과학|-|1|1번']));
    expect(r.conds.map((c) => c.text)).toEqual(['1학년 통합과학, 일주일에 1번 두 시간 이어서']);
    // 다른 과목이면 둘 다 남는다
    expect(build(rawOf(['이어서|1|통합과학|-|-|5'], [], ['이어서|1|국어|-|1|국어'])).conds.length).toBe(2);
  });
  it('자료의 물음에 답하면 적은 말은 두고 그 답만, 자료에서 읽은 조건과 함께 묻는다', () => {
    const raw = rawOf(['함께|과학실|-|2|5', '못함|나래솔|화 오후|3', '질문|몇 번 하나요?|1번; 2번'], ['못함|가온누리|금 오후|금요일']);
    const n = nextAsk(raw, '가온누리 선생님 금요일 오후 빼 줘', NONE, '몇 번 하나요?', '1번');
    expect([n.over, n.said]).toEqual([true, { wish: [], sheet: ['(몇 번 하나요? 1번)'] }]);
    expect(n.text).toContain('(몇 번 하나요? 1번)');
    expect(n.text).toContain('함께|과학실|-|2 / 못함|나래솔|화 오후.');
    expect(n.text).not.toMatch(/시수\||합계\||가온누리/);
    // 적은 말에서 받은 답은 남고, 답한 물음만 빠진다
    const after = build({ ...n.keep, got: n.keep.got.concat({ sheet: -1, over: true, lines: readAnswer('이어서|1|통합과학|-|1|1번').lines }) });
    expect(after.conds.map((c) => c.text).join()).toContain('가온누리 선생님, 금 5교시');
    expect(after.asks).toEqual([]);
  });
  it('적은 말의 물음에 답하면 적은 말에 답을 붙여 그 부분을 새로 받고, 자료의 물음에 고른 답은 남긴다', () => {
    const raw = { ...rawOf([], ['질문|몇 시간으로 할까요?|4시간; 5시간'], ['이어서|1|통합과학|-|1|1번']), failed: [] };
    const n = nextAsk(raw, '적당히', { wish: ['(앞의 물음 답)'], sheet: ['(자료 답)'] }, '몇 시간으로 할까요?', '4시간');
    expect(n.text).toBe('적당히\n(앞의 물음 답)\n(몇 시간으로 할까요? 4시간)');
    expect([n.over, n.said, n.keep.got.map((x) => [x.sheet, !!x.over])]).toEqual([false, { wish: ['(앞의 물음 답)', '(몇 시간으로 할까요? 4시간)'], sheet: ['(자료 답)'] }, [[0, false], [-1, true]]]);
  });
  it('합계가 맞는 분의 합계를 다시 묻는 것은 빼고, 안 맞는 분을 묻는 것은 남긴다', () => {
    expect(build(rawOf(['질문|가온누리 선생님은 4시간인데 계는 8입니다. 2반도 맞나요?|맞음; 1반만'])).asks).toEqual([]);
    const off = { got: [{ sheet: 0, lines: readAnswer('시수|가온누리|1|통합과학|1|4|-|-|2\n합계|가온누리|8|2\n질문|가온누리 선생님은 4시간인데 계는 8입니다. 2반도 맞나요?|맞음; 1반만').lines }], failed: [] };
    expect(build(off).asks.length).toBe(1);
  });
  it('없는 이름인데 고를 것이 없으면 비슷한 이름을 붙여 묻는다', () => {
    const r = build(rawOf([], ['질문|‘다온빗’ 선생님은 목록에 없습니다. 어느 선생님인가요?|-']));
    expect(r.asks.map((x) => x.options)).toEqual([['다온빛', '이 부탁은 빼기']]);
    expect(build(rawOf([], ['질문|어느 선생님인가요?|-'])).cant.length).toBe(1);
    // 누구인지 묻는 것이 아니면 이름을 붙이지 않는다
    expect(build(rawOf([], ['질문|다온빗 선생님은 무슨 요일에 나오나요?|-'])).asks).toEqual([]);
  });
  it('고를 것을 글로 적어도 과목을 모두 찾고, 알 수 없는 말이 섞이면 짐작하지 않고 다시 묻는다', () => {
    const pick = (opts: string, i: number): string[] => {
      const raw = rawOf(['함께|과학실|-|2|5', `질문|${Q}|${opts}`]);
      const x = build(raw, { [build(raw).asks[0].id]: i });
      return x.conds.map((c) => c.text);
    };
    expect(pick('통합과학만; 통합과학과 물리학 모두', 1)).toEqual(['과학실(통합과학, 물리학), 같은 시간에 2개 반까지']);
    expect(pick('통합과학만; 물리학만; 둘 다', 2)).toEqual(['과학실(통합과학, 물리학), 같은 시간에 2개 반까지']);
    // 하나씩만 적어 오면 모두 고르는 것을 붙인다
    const one = build(rawOf(['함께|과학실|-|2|5', `질문|${Q}|통합과학; 물리학`]));
    expect(one.asks[0].options).toEqual(['통합과학', '물리학', '모두']);
    expect(pick('통합과학; 물리학', 2)).toEqual(['과학실(통합과학, 물리학), 같은 시간에 2개 반까지']);
    const odd = build(rawOf(['함께|과학실|-|2|5', `질문|${Q}|통합과학; 실험이 있는 과목`]));
    expect([odd.conds, odd.cant, odd.asks]).toEqual([[], [], [{ id: `q|${Q}`, text: Q, options: ['통합과학', '실험이 있는 과목'], again: true }]]);
  });
  it('물음에 답해 다시 정한 것이 자료에서 읽은 것을 이긴다', () => {
    const texts = (from: string, said: string): string[] => build(rawOf([from], [], [said])).conds.map((c) => c.text);
    expect(texts('함께|과학실|통합과학|2|5', '함께|과학실|통합과학|3|x')).toEqual(['과학실(통합과학), 같은 시간에 3개 반까지']);
    expect(texts('정해진|동아리|금 5|-|5', '정해진|동아리|목 7|-|x')).toEqual(['동아리, 목 7교시(모든 반)']);
    expect(texts('나옴|나래솔|월·수|3', '나옴|나래솔|월·화|x')).toEqual(['나래솔 선생님, 월·화 하루 종일에만 나옴']);
    expect(texts('규칙|하루최대|5|5', '규칙|하루최대|4|x')).toEqual(['모든 선생님, 하루에 많아도 4시간']);
    // 못 읽은 답이 자료의 것을 지우지는 않는다
    expect(texts('규칙|하루최대|5|5', '규칙|하루최대|-|x')).toEqual(['모든 선생님, 하루에 많아도 5시간']);
    // 비우는 시간은 여러 군데일 수 있어 더한다
    expect(texts('정해진|비움|금 5|-|5', '정해진|비움|목 7|-|x').join()).toMatch(/목 7교시.*금 5교시/);
  });
  it('적은 말은 자료에서 읽은 것에 더한다(말없이 줄이지 않는다)', () => {
    const texts = (from: string, said: string): string[] => build(rawOf([from], [said])).conds.map((c) => c.text);
    expect(texts('함께|과학실|통합과학|2|5', '함께|과학실|물리학|2|물리학도')).toEqual(['과학실(통합과학, 물리학), 같은 시간에 2개 반까지']);
    expect(texts('정해진|동아리|금 5|-|5', '정해진|동아리|목 7|-|목요일에도').join()).toMatch(/목 7교시.*금 5교시/);
    expect(texts('나옴|나래솔|월·수|3', '나옴|나래솔|금|금요일에도')).toEqual(['나래솔 선생님, 월·수·금 하루 종일에만 나옴']);
  });
  it('적은 말로 반 수를 바꾸면 자료의 과목에 그 반 수를 쓰고, 자료의 물음에 답해도 적은 말로 더한 것은 남는다', () => {
    const three = build(rawOf(['함께|과학실|통합과학, 물리학|2|5'], ['함께|과학실|-|3|3개 반까지', `질문|${Q}|통합과학; 물리학`]));
    expect([three.conds.map((c) => c.text), three.asks, three.cant]).toEqual([['과학실(통합과학, 물리학), 같은 시간에 3개 반까지'], [], []]);
    const both = (from: string, said: string, over: string): string => build(rawOf([from], [said], [over])).conds.map((c) => c.text).join();
    expect(both('나옴|나래솔|월, 수|3', '나옴|나래솔|금|금요일에도', '나옴|나래솔|월 종일, 수 오전|x')).toMatch(/금/);
    expect(both('정해진|동아리|금 5|-|5', '정해진|동아리|목 6|-|x', '정해진|동아리|금 4|-|x')).toBe('동아리, 목 6교시, 금 4교시(모든 반)');
    // 적은 말이 한 과목만 더해도 자료의 물음은 남는다
    const raw = rawOf(['함께|과학실|-|2|5', `질문|${Q}|통합과학; 국어`], ['함께|과학실|물리학|-|물리학도']);
    const r = build(raw);
    expect([r.conds.map((c) => c.text), r.asks.length]).toEqual([['과학실(물리학), 같은 시간에 2개 반까지'], 1]);
    expect(build(raw, { [r.asks[0].id]: 0 }).conds.map((c) => c.text)).toEqual(['과학실(통합과학, 물리학), 같은 시간에 2개 반까지']);
  });
  it('고를 과목이 많아도 모두를 고르면 빠지지 않는다', () => {
    const many = '가나다라마바사아자차카'.split('').map((x) => `${x}과학`);
    const l = [['성명', '학년', '과목', '1반'], ...many.map((x) => ['가온누리', '1', x, '1'])];
    const raw = { got: [{ sheet: 0, lines: readAnswer(many.map((x, i) => `시수|가온누리|1|${x}|1|1|-|-|${i + 2}`).concat('함께|과학실|-|2|1', `질문|${Q}|${many.join('; ')}`).join('\n')).lines }], failed: [] };
    const a = buildAi(emptyDraft(), raw, [sheet(l)]).asks[0];
    expect(a.options).toEqual(many.concat('모두'));
    many.forEach((x) => expect(buildAi(emptyDraft(), raw, [sheet(l)], { [a.id]: 11 }).conds[0].text).toContain(x));
  });
  it('이미 있는 함께 쓰는 곳은 과목을 안 적어도 반 수만 바꾼다', () => {
    const d = { ...emptyDraft(), rooms: [{ name: '과학실', subs: ['통합과학', '물리학'], max: 2 }] };
    const x = buildAi(d, rawOf([], ['함께|과학실|-|3|3개 반']), [sheet(rows)]);
    expect([x.conds.map((c) => c.text), x.cant]).toEqual([['과학실(통합과학, 물리학), 같은 시간에 3개 반까지'], []]);
  });
  it('과목을 안 적은 곳이 둘이면 물음에 곳 이름을 붙이고, 다른 것을 묻는 말은 과목 고르기로 바꾸지 않는다', () => {
    const two = build(rawOf(['함께|과학실|-|2|5', '함께|실험실|-|1|5', '질문|과학실과 실험실은 어느 과목이 쓰나요?|통합과학; 물리학']));
    expect(two.asks.map((a) => a.text.split(':')[0])).toEqual(['과학실', '실험실']);
    expect(build(rawOf(['함께|과학실|-|2|5', '질문|과학실에서 두 시간 이어서 할 과목은 무엇인가요?|통합과학; 물리학'])).asks[0].again).toBe(true);
    expect(build(rawOf(['함께|과학실|-|2|5', `질문|${Q}|통합과학만; 모두`])).asks[0].again).toBe(true);
    // 반 수를 못 읽었으면 물음을 숨기지 않는다
    expect(build(rawOf(['함께|과학실|-|-|5', `질문|${Q}|통합과학; 물리학`])).asks.length).toBe(1);
  });
  it('과목을 안 적은 이어서·피하기는 체크를 끄고, 통계 같은 과목은 합계로 보지 않는다', () => {
    expect(build(rawOf(['이어서|-|-|-|-|5', '피하기|-|-|매일 1|5'])).conds.every((c) => !!c.doubt)).toBe(true);
    expect(build(rawOf(['질문|가온누리 선생님의 확률과 통계는 이동 수업인가요?|이동 수업; 반 수업'])).asks.length).toBe(1);
  });
  it('이름 칸을 합쳐 줄마다 같은 이름이 되풀이되는 표도 한 선생님을 두 덩이로 가르지 않는다', () => {
    const l = [['성명', '학년', '과목', '1반', '계']];
    for (let i = 0; i < 90; i++) l.push([`가온${Math.floor(i / 3)}`, '1', `아주 긴 과목 이름 ${i} 가나다라마바사`, '3', '9']);
    const parts = partsOf([sheet(l)]);
    expect(parts.length).toBeGreaterThan(1);
    parts.slice(1).forEach((p) => expect((p.rows[0].n - 2) % 3).toBe(0));
  });
  it('자료의 물음에 잇달아 답하면 앞의 답도 보내고, 나중 답이 앞의 답을 이긴다', () => {
    const raw = rawOf(['정해진|동아리|-|-|4', '질문|무슨 요일에 하나요?|목; 금', '질문|몇 교시에 하나요?|5교시; 6교시']);
    const one = nextAsk(raw, '', NONE, '무슨 요일에 하나요?', '목');
    const two = nextAsk(one.keep, '', one.said, '몇 교시에 하나요?', '6교시');
    expect(two.text).toContain('(무슨 요일에 하나요? 목)\n(몇 교시에 하나요? 6교시)');
    const twice = (from: string, a: string, b: string): { got: IAiRaw; texts: string[] } => {
      const got = { ...rawOf([from]), got: rawOf([from]).got.concat([a, b].map((x) => ({ sheet: -1, over: true, lines: readAnswer(x).lines }))) };
      const r = build(got);
      expect([r.cant, r.asks]).toEqual([[], []]);
      return { got, texts: r.conds.map((c) => c.text) };
    };
    const came = twice('나옴|나래솔|월·수|4', '나옴|나래솔|월 오전, 수 종일|x', '나옴|나래솔|월 오전, 수 오전|x');
    expect(came.texts).toEqual([expect.stringMatching(/월·수 1~4교시에만 나옴/)]);
    expect(twice('정해진|동아리|금 5|-|4', '정해진|동아리|목 5|-|x', '정해진|동아리|목 6|-|x').texts).toEqual(['동아리, 목 6교시(모든 반)']);
    expect(twice('함께|과학실|통합과학|2|4', '함께|과학실|통합과학, 물리학|2|x', '함께|과학실|통합과학|3|x').texts).toEqual(['과학실(통합과학), 같은 시간에 3개 반까지']);
    // 다시 보낼 때도 나중 것만 알린다
    const t = nextAsk({ ...came.got, got: came.got.got.concat({ sheet: 0, lines: readAnswer('질문|가?|나; 다').lines }) }, '', NONE, '가?', '나').text;
    expect(t.match(/나옴\|나래솔/g)).toHaveLength(1);
  });
  it('곳 이름이 다른 곳 이름에 들어 있어도 제 물음이 붙고, 이름이 같은 분의 이어서는 과목으로 가린다', () => {
    const r = build(rawOf(['함께|지구과학실|-|1|4', '함께|과학실|-|2|4', '질문|지구과학실을 쓰는 과목은?|물리학; 물리학, 국어', '질문|과학실을 쓰는 과목은?|통합과학만; 통합과학, 물리학']));
    expect(r.asks.map((a) => [a.text, a.options[0]])).toEqual([['지구과학실을 쓰는 과목은?', '물리학'], ['과학실을 쓰는 과목은?', '통합과학만']]);
    const l = [['성명', '학년', '과목', '1반'], ['이바다(국어)', '1', '국어', '4'], ['이바다(수학)', '1', '수학', '4']];
    const raw = { got: [{ sheet: 0, lines: readAnswer('시수|이바다(국어)|1|국어|1|4|-|-|2\n시수|이바다(수학)|1|수학|1|4|-|-|3\n이어서|1|국어|이바다|1|2').lines }], failed: [] };
    expect(buildAi(emptyDraft(), raw, [sheet(l)]).asks).toEqual([]);
  });
  it('답으로 학년을 좁히면 자료의 것을 빼고, 답해서 정한 것을 못 읽었다고 알리지 않으며, 되풀이한 빼기는 한 번만', () => {
    const a = build(rawOf(['정해진|동아리|목 5|-|5'], [], ['정해진|동아리|목 5|1,2|x']));
    expect(a.conds.map((c) => [c.text, !!c.doubt])).toEqual([['동아리, 목 5교시(1~2학년)', false]]);
    // 다른 학년의 것은 그대로
    expect(build(rawOf(['정해진|동아리|목 5|3|5'], [], ['정해진|동아리|목 6|1|x'])).conds.length).toBe(2);
    const b = build(rawOf(['정해진|동아리|-|-|5'], [], ['정해진|동아리|목 5|-|x']));
    expect([b.conds.length, b.cant]).toEqual([1, []]);
    const move = ['빼기|나래솔|1|국어|1|x', '시수|가온누리|1|국어|1|4|-|-|x'];
    const once = build(rawOf([], [], move));
    const again = build({ ...rawOf([], [], move), got: rawOf([], [], move).got.concat(rawOf([], [], move).got.slice(1)) });
    expect([again.cant, again.conds.map((c) => c.text)]).toEqual([once.cant, once.conds.map((c) => c.text)]);
  });
  it('이름 머리글이 없는 표는 맨 앞 칸이 되풀이돼도 덩이가 커지지 않는다', () => {
    const l = [['학년', '과목', '1반', '2반', '시수']];
    for (let i = 0; i < 150; i++) l.push(['1', `아주 긴 과목 이름 ${i} 가나다라마바사`, '가온누리', '나래솔', '3']);
    partsOf([sheet(l)]).forEach((p) => expect(p.rows.map((r) => r.cells.map((c) => `A:${c.text}`).join(' | ')).join('\n').length).toBeLessThan(3600));
  });
  it('적은 말의 다른 물음에 답할 때 앱이 바로 넣은 과목도 함께 보내고, 같은 곳을 두 번 묻지 않는다', () => {
    const lines = ['함께|과학실|-|2|x', `질문|${Q}|통합과학; 물리학`, '질문|3시는 몇 교시부터인가요?|6교시부터; 7교시부터'];
    const n = nextAsk(rawOf([], lines), '과학실은 2개 반까지', NONE, '3시는 몇 교시부터인가요?', '6교시부터', [{ text: Q, option: '과학실: 통합과학, 물리학' }, { text: '자료의 물음', option: '가' }]);
    expect(n.said.wish).toEqual([`(${Q} 과학실: 통합과학, 물리학)`, '(3시는 몇 교시부터인가요? 6교시부터)']);
    // 자료의 물음이면 고른 과목을 이미 읽은 조건에 채워 보낸다
    expect(nextAsk(rawOf(['함께|과학실|-|2|5', '질문|가?|나; 다']), '', NONE, '가?', '나', [{ text: Q, option: '과학실: 통합과학' }]).text).toContain('함께|과학실|통합과학|2');
    const twice = build(rawOf(['함께|과학실|-|2|5', `질문|${Q}|통합과학; 물리학`], ['함께|과학실|-|3|x', '질문|과학실은 어느 과목이 쓰나요?|통합과학; 물리학']));
    expect(twice.asks.length).toBe(1);
    expect(nextAsk(rawOf(['함께|과학실|-|2|5', '질문|가?|나; 다'], ['함께|과학실|-|3|x']), '', NONE, '가?', '나').text).toContain('함께|과학실|-|3');
  });
  it('AI가 줄을 빠뜨리고 끝내면 다시 묻지 않고 쓰지 않은 줄로 알린다', async () => {
    const l = [['성명', '학년', '과목', '1반', '2반'], ['가온누리', '1', '국어', '3', '3'], ['', '2', '문학', '3', '3'], ['나래솔', '1', '수학', '3', '3'], ['', '2', '기하', '3', '3'], ['다온빛', '1', '영어', '3', '3'], ['', '2', '독해', '3', '3']];
    let n = 0;
    const raw = await askTt({ by: 'claude', ask: async () => (n++, [2, 4, 6].map((k) => `시수|${l[k - 1][0]}|1|${l[k - 1][2]}|1,2|3|-|-|${k}`).concat('끝').join('\n')), draft: emptyDraft(), sheets: [sheet(l)], wish: '' });
    expect(n).toBe(1);
    expect(buildAi(emptyDraft(), raw, [sheet(l)]).notes.join()).toContain('3, 5, 7번째 줄');
  });
});
