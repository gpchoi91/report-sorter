import { ICaDraft, ICaReport, ICaStudent, METHODS, METHOD_NAME, Method, Rank, SIDES, SIDE_NAME, addGroup, byKey, dropGroup, jobAlone, sideOf, uniq } from './classAssign';
import { ICaMasked, ICaWho } from './caMask';
import { TtAiError } from './ttAi';

export { hasAsk, hiddenAt, maskForAi, oddNow, peopleOf, sentText } from './caMask';
export type { CaOff, ICaMasked, ICaToken, ICaWho } from './caMask';

/**
 * 반 배정에서 코파일럿과 클로드에 보내는 글은 모두 이 파일에서 만든다.
 * 보내는 것: 담당자가 적은 말(학생은 번호로, 가릴 것은 caMask가 뺌), 결과를 물을 때만 반 평균과 학생 수.
 * 보내지 않는 것: 이름, 학번, 수험 번호, 학생 점수, 민감한 말, 따로 챙길 학생 표시.
 */

// ---------------------------------------------------------------- 묻기

const ABOUT = `너는 한국 고등학교에서 새 학년 반을 나누는 화면을 돕는 도우미다.
학생은 이름 대신 학생1, 학생2처럼 번호로만 나온다. 누구인지 묻거나 짐작하지 않는다. 까닭이 적혀 있어도 누구를 어떻게 해 달라는지 알아보는 데만 쓰고, 답에 옮겨 적거나 학생을 평가하지 않는다.
반을 실제로 나누는 것은 앱의 자동 계산이 한다. 너는 적힌 말을 아래 모양으로 정리만 한다.`;
const SHAPE = `인사말, 설명, 표, 굵은 글씨 없이 한 줄에 하나씩, 칸은 | 로 나눈다. 다 적으면 맨 끝줄에 끝 한 글자만 적는다.`;

/** 1. 적은 글을 순위별로 정리 */
export const fillPrompt = (text: string): string => `${ABOUT}
[할 일] 아래 글을 읽고 학생을 떼어 놓을지 함께 둘지 정리한다.
[답하는 모양] ${SHAPE}
꼭떼기|학생 번호들        ('반드시 분리', '꼭 떼어 주세요', '절대 안 됨'처럼 강하게 분리하라고 한 것. 세기 없이 '분리'라고만 한 것도 여기)
되도록떼기|학생 번호들    ('되도록 분리', '가능하면', '떼면 좋겠다', '분리하면 좋겠다'처럼 부드럽게 분리하라고 한 것. 세기 없이 떼라고만 한 것도 여기)
함께|학생 번호들          (같은 반, 함께, 붙여 달라고 한 것)
모름|학생 번호들          (떼라는 것인지 함께 두라는 것인지 알 수 없는 것)
- 번호는 숫자만 쉼표로 적는다. 예: 꼭떼기|1,2
- 서로 모두 떼어야 하는 학생이 셋 이상이면 한 줄에 함께 적는다. 짝이 다르면 줄을 나눈다.
- 글에 없는 번호를 쓰지 않는다. 글에 나온 학생을 빠뜨리지 않는다.
- '같은 반이면 안 된다', '같은 반 금지'는 떼기이고 '떨어지지 않게', '떼지 말고', '분리하지 말고'는 함께이다.
- (뺌)은 앱이 말을 뺀 자리이다. 무슨 말인지 묻거나 짐작하지 않는다. 뺀 말 때문에 떼라는 것인지 함께 두라는 것인지 분명하지 않으면 모름으로 적는다.
[글]
${text}`;

export interface ICaAiItem {
  id: string;
  rank: Rank;
  /** 학생마다 될 수 있는 열쇠들(이름이 같은 학생이 있으면 여럿) */
  who: ICaWho[];
  /** 알 수 없어 담당자가 정해야 함 */
  ask?: boolean;
}
export interface ICaAiFill {
  items: ICaAiItem[];
  /** 글에는 있는데 AI가 정리하지 않은 학생 */
  lost: ICaWho[];
}
const cells = (line: string): string[] => line.replace(/^[\s*\-•>`]+|[\s*`]+$/g, '').split('|').map((x) => x.replace(/\*\*/g, '').trim());
const nums = (t: string): number[] => (t.match(/\d+/g) || []).map(Number).filter((x, i, l) => l.indexOf(x) === i);
const ended = (answer: string): boolean => /(^|\n)[\s*`]*끝[.\s*`]*$/.test(answer.trim());
export function readFill(answer: string, m: ICaMasked, by?: 'copilot' | 'claude'): ICaAiFill {
  const map: { [n: number]: ICaWho } = {};
  m.who.forEach((w) => (map[w.n] = w));
  const items: ICaAiItem[] = [];
  const seen: { [n: number]: boolean } = {};
  let any = false;
  answer.split('\n').forEach((line) => {
    const [kind, list] = cells(line);
    const rank: Rank | 0 | undefined = ({ 꼭떼기: 1, 되도록떼기: 2, 함께: 3, 모름: 0 } as { [k: string]: Rank | 0 })[(kind || '').replace(/\s/g, '')];
    if (rank === undefined || list === undefined) return;
    any = true;
    // 보낸 적 없는 번호는 버린다
    const who = nums(list).filter((n) => !!map[n]).map((n) => map[n]);
    if (who.length < 2) return;
    who.forEach((w) => (seen[w.n] = true));
    const key = who.map((w) => w.n).sort((a, b) => a - b).join();
    if (items.some((x) => x.id === `${rank}|${key}`)) return;
    items.push({ id: `${rank}|${key}`, rank: rank || 2, who, ...(rank === 0 ? { ask: true } : {}) });
  });
  if (!any && !ended(answer)) throw new TtAiError('unread', answer, by);
  return { items, lost: m.who.filter((w) => !seen[w.n]) };
}
/** 확인한 것을 넣는다. pick = 같은 이름 가운데 고른 학생(번호 → 열쇠), rank = 담당자가 바꾼 순위 */
export function applyFill(d: ICaDraft, items: ICaAiItem[], pick: { [n: number]: string }, rank: { [id: string]: Rank }): { draft: ICaDraft; n: number } {
  let next = d;
  let n = 0;
  items.forEach((x) => {
    const ks = uniq(x.who.map((w) => pick[w.n] || (w.ks.length === 1 ? w.ks[0] : '')).filter((k) => !!k));
    if (ks.length < 2 || ks.length !== x.who.length) return;
    const to = rank[x.id] || x.rank;
    // 같은 학생들이 다른 순위에 있으면 옮긴다
    ([1, 2, 3] as Rank[]).forEach((r) => {
      if (r === to) return;
      for (let i = next.groups[r].length - 1; i >= 0; i--) {
        const g = next.groups[r][i];
        if (g.length === ks.length && g.every((k) => ks.indexOf(k) >= 0)) next = dropGroup(next, r, i);
      }
    });
    const was = next;
    next = addGroup(next, to, ks);
    if (next !== was) n++;
  });
  return { draft: next, n };
}

/** 2. 말로 고치기 */
export const fixPrompt = (text: string, d: ICaDraft): string => `${ABOUT}
[할 일] 이미 나눈 반을 아래 말대로 고치려고 한다. 무엇을 하라는 말인지 정리한다.
새 반은 ${SIDES.filter((s) => sideOf(d, s).length > 0 && d.range[s]).map((s) => `${SIDE_NAME[s]} ${d.range[s]!.from}반부터 ${d.range[s]!.to}반까지`).join(', ')}이다.
[답하는 모양] ${SHAPE}
옮기기|학생 번호|반 번호      (그 학생을 그 반으로)
빼기|학생 번호|반 번호        (그 반만 아니면 됨. 어느 반으로 갈지는 앱이 고른다. 반을 말하지 않고 다른 반으로만 옮기라면 반 번호는 -)
맞바꾸기|학생 번호|학생 번호  (두 학생의 반을 서로 바꿈)
떼기|학생 번호들              (같은 반이 아니게)
함께|학생 번호들              (같은 반이 되게)
안됨|할 수 없는 까닭          (위의 것으로 적을 수 없는 부탁. 짧게)
- 번호는 숫자만 적는다. 글에 없는 학생 번호를 쓰지 않는다.
- (뺌)은 앱이 말을 뺀 자리이다. 무슨 말인지 묻거나 짐작하지 않는다. 뺀 말 때문에 뜻이 분명하지 않으면 안됨으로 적는다.
[말]
${text}`;

export type CaFixKind = '옮기기' | '빼기' | '맞바꾸기' | '떼기' | '함께';
export interface ICaFixAsk {
  kind: CaFixKind;
  who: ICaWho[];
  /** 반 번호 */
  c?: number;
}
export interface ICaAiFix {
  asks: ICaFixAsk[];
  cant: string[];
}
export function readFix(answer: string, m: ICaMasked, by?: 'copilot' | 'claude'): ICaAiFix {
  const map: { [n: number]: ICaWho } = {};
  m.who.forEach((w) => (map[w.n] = w));
  const out: ICaAiFix = { asks: [], cant: [] };
  let any = false;
  answer.split('\n').forEach((line) => {
    const f = cells(line);
    const kind = (f[0] || '').replace(/\s/g, '');
    if (kind === '안됨' && f[1]) {
      any = true;
      // AI가 되돌려 준 글은 번호만 있으므로 그대로 보여도 된다. 길면 자른다
      out.cant.push(f[1].slice(0, 120));
      return;
    }
    if (['옮기기', '빼기', '맞바꾸기', '떼기', '함께'].indexOf(kind) < 0 || f[1] === undefined) return;
    any = true;
    const pair = kind !== '옮기기' && kind !== '빼기';
    const who = nums(pair ? f.slice(1).join(',') : f[1]).filter((n) => !!map[n]).map((n) => map[n]);
    const c = pair ? undefined : nums(f[2] || '')[0];
    if (pair ? who.length < 2 : !who.length || (kind === '옮기기' && !c)) return;
    if (pair) out.asks.push({ kind: kind as CaFixKind, who: kind === '맞바꾸기' ? who.slice(0, 2) : who });
    else who.forEach((w) => out.asks.push({ kind: kind as CaFixKind, who: [w], ...(c ? { c } : {}) }));
  });
  if (!any && !ended(answer)) throw new TtAiError('unread', answer, by);
  return out;
}

const FEW = 5;
/** 3. 어느 결과가 나을지: 반 평균과 학생 수(상위·하위 20% 포함), 지킨 쌍의 수만 보낸다(학생과 최고·최저 점수는 없음) */
export function comparePrompt(d: ICaDraft, r: { [m in Method]: ICaReport }): string {
  const one = (m: Method): string => {
    const x = r[m];
    // 한 반뿐인 직업반은 견줄 것이 없다
    const rows = x.rows.filter((q) => !jobAlone(d, q.side)).map((q) => {
      // 점수 있는 학생이 몇 명뿐이면 평균이 곧 한 학생의 점수라 보내지 않는다
      const many = q.bands.reduce((a, n) => a + n, 0) >= FEW;
      return `${q.c}반(${SIDE_NAME[q.side]}) 학생 ${q.n}명, ${many && q.mean !== undefined ? `평균 ${q.mean.toFixed(d.low ? 2 : 1)}, 상위 20% ${q.bands[0]}명, 하위 20% ${q.bands[4]}명` : '점수 있는 학생이 적어 평균은 알 수 없음'}`;
    });
    // 반올림한 평균끼리 빼면 화면의 차이와 달라지므로 차이도 적어 준다
    const gaps = SIDES.filter((s) => x.gap[s] !== undefined && x.rows.filter((q) => q.side === s).every((q) => q.bands.reduce((a, n) => a + n, 0) >= FEW)).map((s) => `${SIDE_NAME[s]} 반 평균 차이 ${x.gap[s]!.toFixed(d.low ? 2 : 1)}`);
    return `[${METHOD_NAME[m]}]\n${rows.concat(gaps).join('\n')}\n2순위(되도록 분리) ${x.kept[2].of}쌍 가운데 ${x.kept[2].n}쌍 지킴, 3순위(같은 반) ${x.kept[3].of}쌍 가운데 ${x.kept[3].n}쌍 지킴${x.names ? `, 이름이 같은 학생 ${x.names.of}쌍 가운데 ${x.names.n}쌍이 서로 다른 반` : ''}`;
  };
  return `너는 한국 고등학교에서 새 학년 반을 나누는 담당 선생님을 돕는 도우미다. 세 가지 방법으로 나눈 결과를 견주어 어느 것이 더 고른지 말해 준다.
- 일반반과 과중반은 따로 나눈 것이므로 일반반끼리, 과중반끼리만 견준다. ${r.auto.skips ? '1순위(반드시 분리)는 담당자가 예외로 고른 쌍 말고는 셋 다 지켰다.' : '1순위(반드시 분리)는 셋 다 모두 지켰다.'}
- ${d.low ? '점수는 등급처럼 낮을수록 잘하는 것이다.' : '점수는 높을수록 잘하는 것이다.'}
- 평균 차이는 적어 준 값을 그대로 쓰고 다시 계산하지 않는다.
- 세 문장 안으로, 쉬운 우리말 존댓말로 적는다. 표나 굵은 글씨, 인사말은 쓰지 않는다. 마지막에 고르는 것은 선생님이 한다.
${METHODS.map(one).join('\n\n')}`;
}
/** AI 답을 화면에 보일 글로(꾸밈을 떼고 짧게) */
export const plainAnswer = (t: string): string =>
  t
    .replace(/\*\*|__|`/g, '')
    .replace(/^\s*[-*•#]+\s*/gm, '')
    .replace(/\[\^?\d+\^?\]/g, '')
    .replace(/\n{2,}/g, '\n')
    .trim()
    .slice(0, 600);

/** 확인할 때 보일 이름들(번호 → 이름) */
export const whoNames = (d: ICaDraft, w: ICaWho, name: (d: ICaDraft, s: ICaStudent) => string): string => {
  const m = byKey(d);
  return w.ks.map((k) => (m[k] ? name(d, m[k]) : '')).join(' 또는 ');
};
