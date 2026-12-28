import { applyFill, comparePrompt, fillPrompt, fixPrompt, maskForAi, oddNow, plainAnswer, readFill, readFix, sentText } from './caAi';
import { ICaDraft, ICaReport, byKey, emptyDraft, putStudents, report, setFrom } from './classAssign';
import { demoDraft } from './caDemo';
import { solveAll } from './caSolve';

const NAMES = ['류미르', '류푸름', '권솔길', '황가람', '강바람', '권별님', '박한결', '정나래', '남궁하람', '이솔', '한별', '정나래'];
const draft = (): ICaDraft => setFrom(putStudents(emptyDraft(2027, 2), NAMES.map((name, i) => ({ name, id: `1${`0${i + 1}`.slice(-2)}01`, sc: { 평균: 61.5 + i } })), ['평균']), 'g', { from: 1, to: 12 });
const sent = (t: string, d = draft()): string => sentText(maskForAi(t, d));

describe('AI에 보내기 전에 가리기', () => {
  it('이름은 번호로, 까닭은 빼고, 시킨 말만 남긴다', () => {
    expect(sent('류미르이랑 류푸름, 크게 다툰 적이 있어서 꼭 떼어 주세요.\n권솔길, 황가람, 강바람은 같이 있으면 너무 떠들어서 떼면 좋겠어요.\n권별님는 박한결랑 같은 반이면 좋겠어요.')).toBe(
      '학생1이랑 학생2, (뺌) 꼭 떼어 주세요.\n학생3, 학생4, 학생5은 (뺌) 떼면 좋겠어요.\n학생6는 학생7랑 같은 반이면 좋겠어요.'
    );
    // 화면에 있는 이름(반드시 분리, 되도록 분리, 같은 반)으로 적어도 그대로 간다
    expect(sent('류미르, 류푸름 반드시 분리\n권솔길, 황가람은 되도록 분리해 주세요.\n권별님, 박한결은 같은 반에 두기')).toBe('학생1, 학생2 반드시 분리\n학생3, 학생4은 되도록 분리해 주세요.\n학생5, 학생6은 같은 반에 두기');
    ['분리하기', '되도록 분리하기', '분리했으면 좋겠어요', '분리해주시면 좋겠어요', '분리하는 게 좋겠어요', '분리할 학생입니다', '분리시켜 줘', '분리되었으면 합니다', '분리하지 말고 같은 반에', '분리하지 마세요', '반드시 분리해야 합니다'].forEach((x) => expect(sent(`류미르, 류푸름 ${x}`)).toBe(`학생1, 학생2 ${x}`));
    expect(sent('류미르와 류푸름은 절대 같은 반이면 안 됩니다')).toBe('학생1와 학생2은 절대 같은 반이면 안 됩니다');
    expect(sent('류미르 학생과 류푸름 학생은 같이 있으면 안 돼요')).toBe('학생1 학생과 학생2 학생은 같이 있으면 안 돼요');
  });
  it('학번, 점수, 붙여 쓴 이름, 띄어 쓴 이름, 성 없이 부른 이름도 나가지 않는다', () => {
    expect(sent('10101 류미르(10101), 류 푸 름 떼어 주세요')).toBe('학생1, 학생2 떼어 주세요');
    expect(sent('10301은 85.5점이고 황가람은 41점이라 10301이랑 황가람 분리')).toBe('학생1은 (뺌) 학생2은 (뺌) 학생1이랑 학생2 분리');
    const m = maskForAi('솔길이랑 가람이 떼어 주세요', draft());
    expect(sentText(m)).toBe('학생1이랑 학생2이 떼어 주세요');
    expect(m.who.every((w) => w.unsure)).toBe(true);
    // 남의 학번이나 긴 숫자는 통째로 뺀다
    expect(sent('20315, 010-1234-5678, 류미르 떼어 주세요')).not.toMatch(/\d{3}/);
  });
  it('이름이 이어진 다른 이름(강바람빛)이나 명단에 없는 이름은 학생으로 잘못 바꾸지 않고 뺀다', () => {
    expect(sent('강바람빛과 류미르 떼어 주세요')).toBe('(뺌) 학생1 떼어 주세요');
    expect(sent('홍길동이랑 류미르는 같은 반')).toBe('(뺌) 학생1는 같은 반');
  });
  it('이름이 같은 학생은 학번을 함께 적으면 가려지고, 아니면 확인할 것으로 표시한다', () => {
    const d = draft();
    const same = d.list.filter((s) => s.name === '정나래').map((s) => s.k);
    expect(maskForAi('정나래, 류미르 떼기', d).who[0]).toEqual({ n: 1, ks: same, unsure: true });
    expect(maskForAi(`정나래(${byKey(d)[same[1]].id}), 류미르 떼기`, d).who[0]).toEqual({ n: 1, ks: [same[1]] });
  });
  it('민감한 말은 어떻게 적어도 나가지 않는다', () => {
    const lines = [
      '류미르는 학교폭력 피해라 가해 학생 류푸름과 반드시 분리',
      '류미르 우울증 치료 중. 류푸름이 도와주니 같은 반',
      '류미르(특수교육 대상)와 류푸름 함께',
      '류미르가 류푸름을 때렸음. 꼭 떼어 주세요',
      '류미르, 류푸름: 부모끼리 소송 중이라 떼기',
      '이혼 가정인 류미르는 류푸름과 같은 반으로',
      '류미르 기초생활수급자고 류푸름은 친한 친구, 붙여 주세요'
    ];
    lines.forEach((t) => {
      const s = sent(t);
      expect(s).not.toMatch(/폭력|피해|가해|우울|치료|특수|때렸|소송|부모|이혼|가정|기초|수급|친한|도와|류|미르|푸름/);
      expect(s).toMatch(/학생1.*학생2|학생2.*학생1/);
      expect(s).toMatch(/분리|같은 반|함께|떼|붙/);
    });
  });
  it('흔한 이름 글자로 만든 말은 하나도 그대로 통과하지 않는다(명단에 없는 이름이 새지 않게)', () => {
    const syl = '가강건경규근기나남다도동라람래려령로리린마명모미민바범별병보빈빛산상새서석선설섬성세소솔송수슬승시신아안애양언여연영예오온완요용우욱운웅원월유윤율은을이인일자재정제조종주준중지진찬창채천철초춘충태하한해향현형혜호홍화환효훈휘희'.split('');
    const pass: string[] = [];
    syl.forEach((a) => syl.forEach((b) => maskForAi(`${a}${b}`, emptyDraft(2027)).lines[0].some((t) => t.kind === 'ok') && pass.push(a + b)));
    // 남은 것은 이름으로 쓰지 않는 말뿐
    expect(pass.filter((x) => ['서로', '예요', '하기', '하지', '해서', '해요'].indexOf(x) < 0)).toEqual([]);
  });
  it('담당자가 더 지운 말도 뺀다', () => {
    const m = maskForAi('류미르 류푸름 꼭 떼기', draft());
    const at = m.lines[0].findIndex((t) => t.t === '꼭');
    expect(sentText(m, { [`0-${at}`]: true })).toBe('학생1 학생2 (뺌) 떼기');
  });
  it('떼라는 말을 빼서 뜻이 뒤집히지 않는다', () => {
    const at = (t: string): string => sent(`류미르이랑 류푸름${t}`).replace('학생1이랑 학생2', '');
    expect(at('은 같은 반 금지')).toBe('은 같은 반 금지');
    expect(at('은 같은 반 불가')).toBe('은 같은 반 불가');
    expect(at('은 같은 반 X')).toBe('은 같은 반 X');
    expect(at('은 같은 반 피해 주세요')).toBe('은 같은 반 피해 주세요');
    expect(at('은 따로 두세요')).toBe('은 따로 두세요');
    expect(at('은 떨어지지 않게 해 주세요')).toBe('은 떨어지지 않게 해 주세요');
    expect(at(' 같은반 안되게 해주세요')).toBe(' 같은반 안되게 해주세요');
    expect(at('은 같은 반 곤란')).toBe('은 같은 반 (뺌)');
    expect(sent('류미르은 3반만 아니면 됩니다')).toBe('학생1은 3반만 아니면 됩니다');
    expect(sent('류미르이랑 류푸름은 부모님이 꼭 떼 달라는데, 권솔길이랑은 같은 반이면 좋겠어요')).toBe('학생1이랑 학생2은 (뺌), 학생3이랑은 같은 반이면 좋겠어요');
  });
  it('까닭이 아닌 말을 뺐으면 그 문장의 학생은 담당자가 다시 보게 한다', () => {
    expect(maskForAi('류미르이랑 류푸름은 자꾸 싸워서 떼어 주세요', draft()).odd).toEqual({});
    expect(maskForAi('류미르이랑 류푸름은 같은 반 곤란. 권솔길이랑 황가람 떼기', draft()).odd).toEqual({ 1: true, 2: true });
    expect(maskForAi('류미르이랑 류푸름은 꼭 떼 달라는데, 권솔길이랑은 같은 반', draft()).odd).toEqual({ 1: true, 2: true, 3: true });
  });
  it('까닭 절에 떼기나 반을 가리키는 말이 있었거나 담당자가 더 지웠으면 다시 보게 하고, 반 번호 뒤의 성 없는 이름을 찾는다', () => {
    expect(sent('류미르이랑 류푸름은 서로 다른 반이어야 하니까 권솔길이랑 같은 반으로 해 주세요')).toContain('서로 다른 반이어야 하니까');
    expect(maskForAi('류미르이랑 류푸름은 같은 반이면 큰일 나니까 권솔길이랑 같은 반으로 해 주세요', draft()).odd).toEqual({ 1: true, 2: true, 3: true });
    const m = maskForAi('류미르이랑 류푸름은 같은 반 금지', draft());
    expect(m.odd).toEqual({});
    const at = m.lines[0].findIndex((t) => t.t === '금지');
    expect(oddNow(m, { [`0-${at}`]: true })).toEqual({ 1: true, 2: true });
    expect(sent('1반 솔길이랑 3반 가람이 떼어 주세요')).toBe('1반 학생1이랑 3반 학생2이 떼어 주세요');
  });
  it('떼라는 뜻이 까닭 절이나 제목, 뒷말에 있어도 다시 보게 한다', () => {
    const odd = (t: string): string => Object.keys(maskForAi(t, draft()).odd).join();
    for (const t of ['같이 있으면 안 되는 사이라서', '반을 나눠야 하는 사이라서', '서로 안 만나야 해서', '옆반도 안 되는 사이라서', '꼭 피해야 하는 상황이라서']) expect([t, odd(`류미르랑 류푸름은 ${t} 권솔길이랑 같은 반으로 해 주세요`)]).toEqual([t, '1,2,3']);
    expect(odd('류미르랑 류푸름은 사이가 안 좋아서 떼어 주세요')).toBe('');
    expect(odd('같은 반이 되면 곤란한 학생들\n류미르, 류푸름')).toBe('1,2');
    expect(odd('류미르, 류푸름\n같은 반은 곤란합니다')).toBe('1,2');
    expect(sent('류미르랑 류푸름 같은 반\n반대합니다')).toBe('학생1랑 학생2 같은 반\n(뺌)');
  });
  it('학교폭력 피해라는 말과 안 좋다는 까닭은 나가지 않는다', () => {
    for (const t of ['피해 학생 류미르, 가해 학생 류푸름은 꼭 떼어 주세요.', '류미르(피해), 류푸름(가해) 꼭 분리', '학교폭력 피해 관련으로 류미르 류푸름 떼어 주세요']) expect(sent(t)).not.toMatch(/피해|가해|학교폭력/);
    expect(sent('류미르랑 류푸름 같은 반 피해 주세요')).toContain('피해 주세요');
    expect(sent('류미르는 몸이 안 좋아요')).not.toMatch(/안 좋|몸/);
  });
  it('까닭에만 나온 학생이 뒤의 부탁에 붙거나, 까닭이 빠져 뜻이 바뀔 수 있으면 다시 보게 한다', () => {
    const odd = (t: string): string => Object.keys(maskForAi(t, draft()).odd).join();
    for (const t of ['류미르는 류푸름 때문에 힘들어하니까 권솔길이랑 같은 반으로 해 주세요.', '류미르는 류푸름과 자주 싸워서 권솔길이랑 같은 반으로 해 주세요.', '류미르는 류푸름을 싫어하니까 권솔길이랑 붙여 주세요.']) expect([t, odd(t)]).toEqual([t, '1,2,3']);
    for (const t of ['류미르랑 류푸름은 같은 반이 되니까 계속 싸우거든요.', '류미르랑 류푸름은 같은 반으로 해서 힘들었거든요.', '류미르랑 류푸름은 같은 반으로 하면 되는데 어려워서', '류미르랑 류푸름은 같은 반? 힘들거든요.']) expect([t, odd(t)]).toEqual([t, '1,2']);
    expect(odd('같은 반 피할 학생: 류미르, 류푸름\n권솔길')).toBe('1,2,3');
    // 흔한 글은 그대로 체크해 둔다
    for (const t of ['류미르랑 류푸름은 자주 싸워서 떼어 주세요', '류미르랑 류푸름은 사이가 안 좋아서 떼어 주세요']) expect([t, odd(t)]).toEqual([t, '']);
  });
  it('학생마다 까닭이 따로 붙으면 다시 보게 하고, 목록 번호와 인사말은 그대로 둔다', () => {
    const odd = (t: string): string => Object.keys(maskForAi(t, draft()).odd).join();
    for (const t of [
      '류미르는 류푸름이랑 사이가 나쁘고 권솔길이랑도 친해서 같은 반으로 해 주세요',
      '류미르는 류푸름이랑 사이가 안 좋고 권솔길이랑 친해서 같은 반으로 해 주세요',
      '류미르랑 류푸름은 친한데 권솔길이랑은 싸워서 떼어 주세요',
      '류미르는 류푸름이랑 같이 있으면 힘들어해요. 권솔길이랑 같은 반으로 해 주세요.',
      '류미르는 류푸름이랑 같이 있으면 불안해해서\n권솔길이랑 같은 반으로 해 주세요'
    ])
      expect([t, odd(t)]).toEqual([t, '1,2,3']);
    for (const t of ['1. 류미르, 류푸름 꼭 떼어 주세요\n2) 권솔길, 황가람 같은 반으로 해 주세요', '안녕하세요. 3반 담임입니다.\n류미르, 류푸름 꼭 떼어 주세요\n감사합니다.', '류미르랑 류푸름은 친해서 같은 반으로 해 주세요. 권솔길, 황가람은 떼어 주세요.']) expect([t, odd(t)]).toEqual([t, '']);
    expect(sent('1. 류미르, 류푸름 떼어 주세요')).toBe('학생1, 학생2 떼어 주세요');
    for (const t of ['친구들에게 피해 주는 학생 류미르는 류푸름이랑 떼어 주세요', '류미르가 류푸름에게 피해 주고 있어요. 떼어 주세요.', '류미르는 피해 주장 학생', '류푸름에게 피해 주시면']) expect([t, sent(t)]).toEqual([t, expect.not.stringContaining('피해')]);
  });
  it('인사말에 이어 적은 제목, 까닭만 이어진 문장, 임자말이 여럿인 까닭도 다시 보게 한다', () => {
    const odd = (t: string): string => Object.keys(maskForAi(t, draft()).odd).join();
    for (const t of ['안녕하세요 3반 담임입니다 함께 두기 어려운 학생들 명단입니다', '안녕하세요 3반 담임입니다 함께 두지 않았으면 하는 학생들입니다', '안녕하세요, 3반 담임입니다, 한반에 두기 어려운 학생들입니다']) expect([t, odd(`${t}\n류미르, 류푸름`)]).toEqual([t, '1,2']);
    for (const t of ['류미르는 류푸름이랑 같이 있으면 편안해해요. 권솔길이랑 같이 있으면 힘들어해요. 떼어 주세요.', '류미르, 류푸름이 권솔길을 괴롭혀서 떼어 주세요', '류미르랑 류푸름은 권솔길이 괴롭혀서 같은 반으로 해 주세요']) expect([t, odd(t)]).toEqual([t, '1,2,3']);
    for (const t of ['류미르, 류푸름, 권솔길은 친해서 같은 반으로 해 주세요', '류미르는 류푸름, 권솔길이랑 자주 싸워서 떼어 주세요']) expect([t, odd(t)]).toEqual([t, '']);
  });
  it('떼라거나 붙이라는 말이 까닭과 함께 빠진 줄과, 까닭 뒤에 같이 해 달라는 문장도 다시 보게 한다', () => {
    const odd = (t: string): string => Object.keys(maskForAi(t, draft()).odd).join();
    for (const t of ['떼기\n류미르, 류푸름\n권솔길, 황가람은 같이 있게 신경 써 주세요', '류미르, 류푸름 같은 반\n권솔길, 황가람 같이 있지 못하게', '류미르랑 류푸름은 같은 반 해 주세요. 권솔길이랑 황가람은 자주 싸우거든요.']) expect([t, odd(t)]).toEqual([t, expect.stringContaining('3,4')]);
    for (const t of ['류미르는 류푸름이 자꾸 괴롭히거든요. 권솔길이랑 같이 해 주세요.', '류미르는 류푸름이랑 사이가 안 좋거든요. 권솔길이랑 같이 있으면 좋겠어요.']) expect([t, odd(t)]).toEqual([t, '1,2,3']);
    for (const t of ['류미르랑 류푸름은 자꾸 싸우거든요. 떼 주세요.', '류미르, 류푸름은 친하거든요. 같이 해 주세요.', '류미르랑 류푸름은 싸우니까 같이 두지 마세요']) expect([t, odd(t)]).toEqual([t, '']);
  });
  it('까닭만 적은 줄 뒤에 다른 제목이 와도 다시 보게 한다', () => {
    const odd = (t: string): string => Object.keys(maskForAi(t, draft()).odd).join();
    expect(odd('류미르랑 류푸름은 싸우거든요.\n같은 반\n권솔길, 황가람')).toContain('1,2');
    expect(odd('류미르랑 류푸름은 같이 있으면 안정돼요\n떼기\n권솔길, 황가람')).toContain('1,2');
    for (const t of ['류미르랑 류푸름은 싸우거든요.\n떼 주세요\n\n권솔길이랑 황가람은 같은 반으로 해 주세요', '류미르랑 류푸름은 싸우거든요\n떼 주세요\n권솔길이랑 황가람은 친하거든요\n같은 반으로 해 주세요']) expect([t, odd(t)]).toEqual([t, '']);
  });
  it('이름 앞에 반을 적고 까닭을 함께 적은 흔한 글은 그대로 체크해 둔다', () => {
    for (const t of ['1반 류미르랑 3반 류푸름은 작년부터 자주 싸워서 꼭 떼어 주세요.', '1반 류미르, 2반 류푸름, 3반 권솔길은 친해서 같은 반으로 해 주세요']) expect([t, maskForAi(t, draft()).odd]).toEqual([t, {}]);
    expect(Object.keys(maskForAi('1반 류미르는 2반 류푸름 때문에 힘들어하니까 3반 권솔길이랑 같은 반으로 해 주세요', draft()).odd).length).toBe(3);
  });
  it('명단에 있는 이름이 보통 낱말과 같아도 나가지 않는다', () => {
    const d = putStudents(draft(), [{ name: '유모두', id: '10888', sc: {} }], [], undefined, true);
    expect(sent('모두 솔길이 떼어 주세요', d)).not.toContain('모두');
    expect(sent('하니 솔길이 떼어 주세요')).not.toContain('하니');
  });
  it('띄어 쓴 성, 두 글자 이름, 이름 뒤의 숫자', () => {
    expect(sent('류미르은 안 지훈이랑 같은 반')).toBe('학생1은 (뺌) 같은 반');
    // '박 솔길'은 권솔길이 아닐 수 있어 번호로 바꾸지 않는다
    expect(sent('박 솔길이랑 류미르 떼기')).toBe('(뺌) 학생1 떼기');
    expect(sent('류미르2반으로')).toBe('학생1 2반으로');
    const two = maskForAi('김도은, 류미르 떼 주세요', putStudents(draft(), [{ name: '김도', id: '10777', sc: {} }], [], undefined, true));
    expect(two.who.filter((w) => w.unsure).length).toBe(1);
  });
  it('결과를 물을 때: 점수 있는 학생이 몇 명뿐인 반의 평균은 곧 그 학생의 점수라 보내지 않는다', () => {
    const row = (n: number, k: number): ICaReport => ({ rows: [{ side: 'g', c: 1, n, mean: 87.4, best: 87.4, worst: 87.4, bands: [k, 0, 0, 0, 0] }], gap: { g: 3.21 }, kept: { 1: { n: 0, of: 0 }, 2: { n: 0, of: 0 }, 3: { n: 0, of: 0 } }, miss: [] });
    const all = (r: ICaReport): string => comparePrompt(draft(), { zig: r, band: r, auto: r });
    expect(all(row(20, 1))).not.toContain('87.4');
    expect(all(row(20, 5))).toContain('87.4');
    // 화면에 나온 차이를 그대로 적어 준다(점수 있는 학생이 적으면 차이도 보내지 않는다)
    expect(all(row(20, 5))).toContain('일반반 반 평균 차이 3.2\n');
    expect(all(row(20, 1))).not.toContain('3.2');
  });
});

describe('AI 답 읽기', () => {
  const d = draft();
  const m = maskForAi('류미르 류푸름 권솔길 황가람 강바람', d);
  it('정리한 줄만 읽고, 보낸 적 없는 번호와 한 명뿐인 줄은 버린다', () => {
    const r = readFill('알겠습니다.\n꼭떼기|1,2\n- 되도록떼기|3, 4\n함께|학생4, 학생99\n꼭떼기|2,1\n모름|1,3\n끝', m);
    expect(r.items.map((x) => [x.rank, x.who.map((w) => w.n), !!x.ask])).toEqual([
      [1, [1, 2], false],
      [2, [3, 4], false],
      [2, [1, 3], true]
    ]);
    expect(r.lost.map((w) => w.n)).toEqual([5]);
    expect(() => readFill('죄송합니다. 도와드릴 수 없습니다.', m)).toThrow();
    expect(readFill('끝', m).items).toEqual([]);
  });
  it('확인한 것만 넣고, 다른 순위에 있던 같은 묶음은 옮긴다. 누구인지 안 고른 것은 넣지 않는다', () => {
    const r = readFill('꼭떼기|1,2\n함께|3,4\n끝', m);
    const one = applyFill(d, r.items, {}, {});
    expect(one.n).toBe(2);
    const k = d.list.map((s) => s.k);
    expect(one.draft.groups).toEqual({ 1: [[k[0], k[1]]], 2: [], 3: [[k[2], k[3]]] });
    const two = applyFill(one.draft, [r.items[0]], {}, { [r.items[0].id]: 2 });
    expect(two.draft.groups[1]).toEqual([]);
    expect(two.draft.groups[2]).toEqual([[k[0], k[1]]]);
    const same = maskForAi('정나래 류미르', d);
    const q = readFill('꼭떼기|1,2\n끝', same);
    expect(applyFill(d, q.items, {}, {}).n).toBe(0);
    expect(applyFill(d, q.items, { 1: same.who[0].ks[1] }, {}).draft.groups[1]).toEqual([[same.who[0].ks[1], k[0]]]);
  });
  it('말로 고치기', () => {
    const r = readFix('옮기기|1|3\n빼기|2|5\n빼기|3|-\n맞바꾸기|4|5\n떼기|1,2\n옮기기|9|2\n안됨|담임 선생님은 정할 수 없습니다.\n끝', m);
    expect(r.asks.map((x) => [x.kind, x.who.map((w) => w.n), x.c])).toEqual([
      ['옮기기', [1], 3],
      ['빼기', [2], 5],
      ['빼기', [3], undefined],
      ['맞바꾸기', [4, 5], undefined],
      ['떼기', [1, 2], undefined]
    ]);
    expect(r.cant.length).toBe(1);
  });
  it('보내는 글 전체에 이름, 학번, 학생 점수가 없다', async () => {
    const full = demoDraft();
    const at = (await solveAll(full, 9))!.at;
    const r = { zig: report(full, at.zig), band: report(full, at.band), auto: report(full, at.auto) };
    const wish = full.list.slice(0, 30).map((s) => `${s.id} ${s.name} ${s.sc['평균']}점 떼어 주세요`).join('\n');
    const masked = sentText(maskForAi(wish, full));
    const all = [fillPrompt(masked), fixPrompt(masked, full), comparePrompt(full, r)].join('\n');
    full.list.forEach((s) => {
      expect(all).not.toContain(s.name);
      expect(all).not.toContain(s.id!);
    });
    full.list.slice(0, 30).forEach((s) => expect(masked).not.toContain(String(s.sc['평균'])));
    // 최고·최저 점수도 보내지 않는다
    expect(comparePrompt(full, r)).not.toMatch(/최고|최저/);
    expect(all).not.toMatch(/챙길/);
  });
  it('답의 꾸밈을 떼고 보인다', () => {
    expect(plainAnswer('**자동 맞춤**이 가장 고릅니다.[^1^]\n\n- 이유')).toBe('자동 맞춤이 가장 고릅니다.\n이유');
  });
});
