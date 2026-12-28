import { ICaDraft, ICaReport, ICaStudent, METHODS, METHOD_NAME, Method, Rank, SIDES, SIDE_NAME, addGroup, byKey, dropGroup, jobAlone, sideOf, uniq } from './classAssign';
import { TtAiError } from './ttAi';

/**
 * 반 배정에서 코파일럿과 클로드에 보내는 글은 모두 이 파일에서 만든다.
 * 보내는 것: 번호로 바꾼 학생(학생1, 학생2 …)과 분리·같은 반을 뜻하는 낱말, 결과를 물을 때만 반 평균과 학생 수.
 * 보내지 않는 것: 이름, 학번, 수험 번호, 학생 점수, 까닭, 따로 챙길 학생 표시.
 * 가리는 방법은 '빼야 할 말'을 찾는 것이 아니라 '보내도 되는 말'만 남기는 것이다. 모르는 말은 모두 빼므로
 * 명단에 없는 이름이나 처음 보는 까닭도 저절로 빠진다. 뺀 자리에는 (뺌)이라고만 적어, 뺀 말 때문에 뜻이 뒤집힌 것을 AI가 짐작해 채우지 않게 한다.
 */

// ---------------------------------------------------------------- 가리기

export interface ICaToken {
  /** 화면에 보일 글(원래 글) */
  t: string;
  /** stu = 학생 번호로 바뀜, ok = 그대로 보냄, cut = 빼고 보냄, gap = 빈칸과 문장 부호 */
  kind: 'stu' | 'ok' | 'cut' | 'gap';
  /** 학생 번호 */
  n?: number;
  /** 까닭 절이라 뺀 것(뜻을 바꾸지 않음) */
  why?: boolean;
}
export interface ICaWho {
  n: number;
  /** 이 번호가 뜻하는 학생(이름이 같으면 여럿) */
  ks: string[];
  /** 성 없이 적었거나 같은 이름이 여럿이라 확인이 필요함 */
  unsure?: boolean;
}
export interface ICaMasked {
  lines: ICaToken[][];
  who: ICaWho[];
  /** 까닭 말고 다른 말을 뺀 문장에 나온 학생: 떼기인지 함께인지 담당자가 꼭 봐야 한다 */
  odd: { [n: number]: boolean };
}

/** 뺀 말이 있던 자리 */
const GONE = '(뺌)';
const W = (s: string): string[] => s.split(/\s+/).filter((x) => !!x);
/** 그대로 보내도 되는 낱말(끝에 붙는 말까지 모두 적어 둔다. 어간만 보고 넓게 통과시키면 '하은' 같은 이름이 새어 나간다) */
const WORDS = W(`
학생 학생은 학생이 학생을 학생입니다 학생이에요 학생과 학생이랑 학생들 학생들은 학생들이 학생들을 친구 친구는 친구랑 친구와 친구들 친구들은 둘 둘은 둘이 둘을 둘도 셋 셋은 셋이 셋을 넷 넷은 넷이 넷을 다섯 두 세 네 명
서로 서로는 모두 전부 각각 각자 이들은 다 같은 다른 다르게 한 반 반은 반이 반을 반에 반에서 반으로 반도 반만 반이면 반이어야 반이었으면 반끼리 학급 학급에 학급으로 한반 한반에 한반으로 옆반 일반반 과중반 일반반은 과중반은 직업반 직업반은 직업반이 직업반을 직업반에 직업반으로
순위 순위로 순위는 꼭 절대 절대로 반드시 무조건 되도록 되도록이면 가능하면 가능한 가급적 웬만하면 좀 제발 그리고 또 또는 및 대신 말고 아닌 빼고 안 못 더 수 있으면 있게 있도록 있어야 있어도 없게 없도록
떼 떼고 떼는 떼면 떼어 떼어서 떼서 떼기 떼야 떼어야 떼줘 떼어줘 떼주세요 떼어주세요 떼놓고 떼어놓고 떼놓아 떼어놓아 떼어놔 떼놔 떼놓기 떼어놓기 떼놓으면 떼어놓으면 떼어놔야 뗍니다 뗄 떼어놓아야 떼어놔줘 떼어놔주세요 떼어놓아주세요 떼어주시면 떼주시면 떼어주면 떼어주셨으면
떨어져 떨어져야 떨어지게 떨어지면 떨어지도록 떨어진 떨어뜨려 떨어뜨려서 떨어트려 떨어트려서 떨어뜨리고 떨어뜨리면 떨어트리면 떨어뜨려야 떨어뜨리기 떨어뜨려주세요 떨어트려주세요 떨어뜨려줘
분리 분리하고 분리해 분리해야 분리하면 분리해서 분리되게 분리되도록 분리시켜 분리시켜야 분리시키고 분리시키면 분리해줘 분리해주세요 분리시켜주세요 분리를 분리하기 분리할 분리하는 분리한 분리했으면 분리하도록 분리하게 분리하세요 분리하여 분리합니다 분리해요 분리해주시면 분리해주면 분리해주셨으면 분리해줬으면 분리해주시기 분리해놓고 분리해두면 분리해놔 분리해둬 분리시켜줘 분리시켜서 분리시키기 분리시킬 분리시켰으면 분리시켜주시면 분리시켜주셨으면 분리되면 분리되어야 분리돼야 분리됐으면 분리되었으면 분리되고 분리된 분리로 분리가 분리는 분리도 분리요 분리하지 분리하지말고 분리하지마 분리하지마세요 분리되지 분반 분반해 분반하면 갈라 갈라서 갈라놓고 갈라놓아 갈라주세요 갈라줘 나눠 나눠서 나누고 나누면 나누어 나눠야 나눠주세요 나눠줘
붙어 붙여 붙여서 붙이고 붙이면 붙이기 붙여야 붙여주세요 붙여줘 붙여주시면 붙여두면 붙여놓으면 함께 같이 함께하게 함께하면
두 두고 두면 두지 두기 두어 두어야 둬 둬야 둬줘 두세요 두지마 두지마세요 두어주세요 놓고 놓아 놓아야 놓으면 놓지 놔 놔야 놔줘 놔주세요 놓아주세요 놓아줘 넣고 넣어 넣어서 넣으면 넣지 넣어야 넣어주세요 넣어줘 넣어주시면 넣지마세요 넣기
있어선 있으면안 있지 있지않게 묶어 묶어서 묶고 묶으면 묶어주세요 묶어줘
옮겨 옮겨서 옮기고 옮기면 옮기기 옮겨야 옮겨주세요 옮겨줘 바꿔 바꿔서 바꾸고 바꾸면 바꾸기 바꿔주세요 바꿔줘 바꾸어 맞바꿔 맞바꿔주세요 배정 배정해 배정하고 배정하면 배정해주세요 배정해줘 배치 배치해 배치하고 배치하면 배치해주세요 배치해줘 보내 보내주세요 보내줘 가게 가야
하고 하면 하지 하게 하기 하는 하도록 해 해서 해야 해요 해줘 해주세요 해주시면 해주면 합니다 했으면 하지말고 하지마 하지마세요 할
되면 되게 되고 되지 되도록이면 되어야 돼 돼야 돼요 됩니다 되는 되는데 안되고 안되게 안되면 안돼 안돼요 안됩니다 않게 않도록 않으면 않아야 않았으면 말아 말아야 말아주세요 말아줘 마세요
주세요 주시면 주면 줘 줘요 주시기 주십시오 주셨으면 줬으면 좋겠습니다 좋겠어요 좋겠어 좋겠다 좋겠네요 좋아요 좋습니다 좋을 것 거 게 같아요 같습니다 같아 싶어요 싶습니다 바랍니다 바라요 부탁 부탁해요 부탁드려요 부탁드립니다 부탁합니다 부탁해 원해요 원합니다 예요 이에요 입니다 요 네 외
금지 금지해 금지해주세요 금지로 불가 불가능 안됨 안됨요 됨 제외 제외해 제외하고 제외해주세요 피해 피해서 피하고 피하게 피하기 피하면 피하도록 피해야 피해주세요 피해줘 따로 따로따로 따로요
떨어지지 떼지 떼지말고 떼지마세요 붙이지 붙이지말고 붙지 섞이지 만나지 아니면 아니라 아니고 아니게 아니어도 아니어야 아니도록 아닌데 않아도 않고 안되게 안되도록 안되니 안되면 하니까 되니까 안되니까
같은반 같은반이 같은반에 같은반은 같은반으로 같은반이면 같은반이어야 다른반 다른반이 다른반에 다른반으로 다른반이면 다른반이어야 합반 옆반 X x
`);
const OK: { [w: string]: boolean } = Object.create(null);
WORDS.forEach((w) => (OK[w] = true));
const COUNT = /^(?:\d{1,2}(?:반|명)|[1-3]순위)(?:은|는|이|가|을|를|에|으로|로|과|와|이랑|도|만|에서|까지|부터|이나|보다)?$|^[1-3]학년$/;
/** 학생 번호 바로 뒤에 붙는 말 */
const PART = /^(?:학생|군|님)?(?:이)?(?:들)?(?:이랑|랑|하고|과|와|은|는|이|가|을|를|도|의|에게|한테|만|끼리|이는|이가|이를|이도|이와|이하고|네)?(?:는|도|만|은)?$/;
/** 까닭을 잇는 끝말. 이런 절에 모르는 말이 있으면 그 절은 통째로 뺀다 */
const CAUSE = /(?:서|니까|니|때문에|때문|므로|더니|는데|은데|인데|한데|던데|거든요|거든|관계로|이유로)$/;
const NOT_CAUSE = /(?:에서|떼어서|떼서|나눠서|갈라서|붙여서|떨어뜨려서|떨어트려서|넣어서|옮겨서|바꿔서|묶어서|분리해서)$/;
const ID = /(?<!\d)[1-3]\d{4}(?!\d)/g;
const esc = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const bare = (n: string): string => n.replace(/\s/g, '');
const HANGUL = /[가-힣]/;

interface IHit {
  a: number;
  b: number;
  ks: string[];
  unsure?: boolean;
}
/** 글에서 이 배정의 학생을 찾는다(학번, 이름, 성을 뺀 이름) */
interface IIndex {
  byId: { [id: string]: string[] };
  full: { [n: string]: string[] };
  given: { [n: string]: string[] };
  fullRe: [string, RegExp][];
  givenRe: [string, RegExp][];
}
/** 학생 명단에서 한 번만 만든다(글자를 적을 때마다 다시 만들지 않게) */
const indexes = new WeakMap<ICaStudent[], IIndex>();
/** 따로 띄어 쓴 성인지(박 하늘) */
const SURNAME = /(?:^|[^가-힣\d])(?:[김이박최정강조윤장임한오서신권황안송류유홍전고문양손배백허남심노하곽성차주우구민진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예경봉사부가복태목형피두감음빈동온호범좌팽승간상시갈단견당]|남궁|황보|제갈|사공|선우|서문|독고)\s{1,2}$/;
function indexOf(d: ICaDraft): IIndex {
  const was = indexes.get(d.list);
  if (was) return was;
  const byId: IIndex['byId'] = Object.create(null);
  const full: IIndex['full'] = Object.create(null);
  const given: IIndex['given'] = Object.create(null);
  d.list.forEach((s) => {
    if (s.id) byId[s.id] = (byId[s.id] || []).concat(s.k);
    const n = bare(s.name.normalize('NFC'));
    if (n.length > 1) full[n] = (full[n] || []).concat(s.k);
    // 두 글자 넘는 한글 이름에서 성을 뺀 것(이름만 부르는 경우)
    if (/^[가-힣]{3,4}$/.test(n)) {
      const g = n.slice(n.length === 4 ? 2 : 1);
      given[g] = (given[g] || []).concat(s.k);
    }
  });
  const list = (l: string[], spaced: boolean): [string, RegExp][] =>
    l.sort((x, y) => y.length - x.length).map((n) => [n, new RegExp(spaced && n.length > 2 && /^[가-힣A-Za-z]+$/.test(n) ? Array.from(n).map(esc).join('\\s{0,2}') : esc(n), 'g')]);
  const out: IIndex = { byId, full, given, fullRe: list(Object.keys(full), true), givenRe: list(Object.keys(given).filter((n) => !OK[n] && !full[n]), false) };
  indexes.set(d.list, out);
  return out;
}
function findStudents(text: string, d: ICaDraft): IHit[] {
  if (!text.trim()) return [];
  const hits: IHit[] = [];
  const free = (a: number, b: number): boolean => !hits.some((h) => a < h.b && b > h.a);
  const { byId, full, given, fullRe, givenRe } = indexOf(d);
  let m: RegExpExecArray | null;
  ID.lastIndex = 0;
  while ((m = ID.exec(text))) if (byId[m[0]]) hits.push({ a: m.index, b: m.index + 5, ks: byId[m[0]] });
  /** 이름 뒤에 다른 글자가 이어지면(김민수 → 김민수정) 다른 사람일 수 있어 그 낱말을 통째로 뺀다 */
  const after = (b: number): string => (/^[가-힣A-Za-z]*/.exec(text.slice(b)) || [''])[0];
  const LETTER = /[가-힣A-Za-z]/;
  const scan = (names: [string, RegExp][], of: { [n: string]: string[] }, short: boolean): void =>
    names.forEach(([n, re]) => {
      if (text.indexOf(n.charAt(0)) < 0) return;
      re.lastIndex = 0;
      let q: RegExpExecArray | null;
      while ((q = re.exec(text))) {
        const a = q.index;
        const b = a + q[0].length;
        const head = text.slice(0, a);
        const part = after(b);
        if (LETTER.test(text.charAt(a - 1)) && !(!short && /(?:\d\s*반|학생|\d\s*번)$/.test(head))) continue;
        // '박 하늘'처럼 성을 띄어 쓴 다른 학생이면 넘긴다
        if (short && SURNAME.test(head)) continue;
        if (!PART.test(part) || !free(a, b)) continue;
        // 두 글자 이름에 한 글자가 붙으면(김도은) 세 글자 이름일 수도 있다
        const unsure = short || of[n].length > 1 || (n.length === 2 && part.length === 1);
        hits.push({ a, b, ks: of[n], ...(unsure ? { unsure: true } : {}) });
      }
    });
  scan(fullRe, full, false);
  scan(givenRe, given, true);
  hits.sort((x, y) => x.a - y.a);
  // '10102 류솔길', '류솔길(10102)'은 한 학생
  const out: IHit[] = [];
  hits.forEach((h) => {
    const p = out[out.length - 1];
    const gap = p ? text.slice(p.b, h.a) : '';
    const both = p ? p.ks.filter((k) => h.ks.indexOf(k) >= 0) : [];
    if (p && /^[\s(,/]{0,2}$/.test(gap) && both.length && gap.indexOf('\n') < 0) {
      p.b = /^\s*\(/.test(gap) && text.charAt(h.b) === ')' ? h.b + 1 : h.b;
      p.ks = both;
      if (both.length === 1) delete p.unsure;
    } else out.push({ ...h });
  });
  return out;
}

/** 담당자가 적은 글을 AI에 보낼 수 있는 글로 바꾼다 */
export function maskForAi(input: string, d: ICaDraft): ICaMasked {
  const who: ICaWho[] = [];
  const { given } = indexOf(d);
  const numberOf = (h: IHit): number => {
    const key = h.ks.slice().sort().join();
    const old = who.filter((w) => w.ks.slice().sort().join() === key)[0];
    if (old) {
      if (h.unsure) old.unsure = true;
      return old.n;
    }
    who.push({ n: who.length + 1, ks: h.ks, ...(h.unsure ? { unsure: true } : {}) });
    return who.length;
  };
  const lines = input
    .normalize('NFC')
    .replace(/\r/g, '')
    .split('\n')
    .map((line) => {
      // 줄 앞의 목록 번호는 뺀다('1. 가, 나 떼기')
      const text = line.replace(/^\s*(?:\(?\d{1,2}[.)](?!\d)|[①-⑳•▶○●■□*-])\s*/, '').replace(/될\s*수\s*있으면/g, '되도록').replace(/될\s*수\s*있는\s*(?:대로|한)/g, '되도록');
      const out: ICaToken[] = [];
      let pos = 0;
      const plain = (t: string, after: boolean): void => {
        // 학생 번호 바로 뒤에 붙은 말은 그대로
        let rest = t;
        if (after) {
          const p = (/^[가-힣]+/.exec(rest) || [''])[0];
          if (p && PART.test(p)) {
            out.push({ t: p, kind: 'ok' });
            rest = rest.slice(p.length);
          }
        }
        (rest.match(/\d+(?:[.,:]\d+)*[^\s.,!?~:;()[\]{}·/&+\-↔→'"‘’“”…]*|[\s.,!?~:;()[\]{}·/&+\-↔→'"‘’“”…]+|[^\s.,!?~:;()[\]{}·/&+\-↔→'"‘’“”…]+/g) || []).forEach((x) => {
          if (/^[\s.,!?~:;()[\]{}·/&+\-↔→'"‘’“”…]+$/.test(x)) out.push({ t: x, kind: 'gap' });
          else out.push({ t: x, kind: (OK[x] && !given[x]) || COUNT.test(x) ? 'ok' : 'cut' });
        });
      };
      findStudents(text, d).forEach((h, i, l) => {
        plain(text.slice(pos, h.a), i > 0);
        out.push({ t: text.slice(h.a, h.b), kind: 'stu', n: numberOf(h) });
        pos = h.b;
        if (i === l.length - 1) {
          plain(text.slice(pos), true);
          pos = text.length;
        }
      });
      if (pos < text.length) plain(text.slice(pos), false);
      const done = cutCauses(out);
      return done;
    });
  return { lines, who, odd: oddNow({ lines, who, odd: {} }, {}) };
}
/** 떼라는지 붙이라는지를 정하는 말 */
const WAY = /떼|떨어|분리|분반|갈라|붙|합반|따로|같은|다른|함께|한\s?반|묶|반이|반에|반으로|옆\s?반|나누|나눠|피해|피하|피했|만나|섞|금지|불가|제외|빼|옮|바꿔|바꾸|말고|말아|마세|못\s|안(?!\s*좋)(?:\s|돼|되|됩)/;
/** 인사와 자기소개는 빼도 뜻이 바뀌지 않는다 */
const HELLO = /^\s*(?:안녕|감사|수고|고맙|고생|잘\s*부탁)|담임(?:교사)?(?:\s*[가-힣]{2,4})?\s*(?:입니다|이에요|예요|임)/;
const AGAINST = /학생|명단|아래|다음|반대|곤란|싫|힘들|어려|두기|두지|묶|나누/;
interface ISentence {
  l: ICaToken[];
  /** 몇째 줄 */
  at: number;
  /** 담당자가 더 지운 말이 있다 */
  gone: boolean;
  /** 떼라거나 붙이라는 말이 남아 있다 */
  way: boolean;
}
function sentencesOf(m: ICaMasked, off: { [at: string]: boolean }): ISentence[] {
  const out: ISentence[] = [];
  m.lines.forEach((line, i) => {
    let now: ISentence = { l: [], at: i, gone: false, way: false };
    const close = (): void => {
      if (now.l.some((t) => t.kind !== 'gap')) out.push(now);
      now = { l: [], at: i, gone: false, way: false };
    };
    line.forEach((t, j) => {
      now.l.push(t);
      if (t.kind === 'ok' && off[`${i}-${j}`]) now.gone = true;
      else if (t.kind === 'ok' && (t.t === '같이' || WAY.test(` ${t.t} `))) now.way = true;
      if (t.kind === 'gap' && /[.!?]/.test(t.t)) close();
    });
    close();
  });
  return out;
}
/** 뺀 까닭을 사이에 두고 떼라거나 붙이라는 말 없이 다른 학생이 이어지면, 까닭이 누구의 일인지 AI는 알 수 없다('갑은 을 때문에 … 병이랑 같은 반') */
function splitByCause(l: ICaToken[]): boolean {
  const seen: { [n: number]: boolean } = {};
  let cause = false;
  /** '갑, 을이 병을 …해서': 임자말 앞의 학생이 둘 넘고 그 뒤에 다른 학생이 있으면 까닭이 누구의 일인지 모른다 */
  let subject = 0;
  return l.some((t, i) => {
    const count = Object.keys(seen).length;
    // 이름 앞의 '3반'은 까닭과 함께 빠져도 까닭이 아니다
    if (t.why && !COUNT.test(t.t)) {
      if (subject > 1 && count > subject) return true;
      cause = count > 0;
    } else if (t.kind === 'ok' && i > 0 && !!l[i - 1].n && /(?:은|는|이|가)$/.test(t.t)) subject = subject || count;
    else if (t.kind === 'ok' && WAY.test(` ${t.t} `)) cause = false;
    if (!t.n) return false;
    const other = cause && !seen[t.n];
    seen[t.n] = true;
    return other;
  });
}
/** 뺀 말 때문에 뜻이 바뀌었을 수 있어 다시 확인할 학생(담당자가 더 지운 말까지 본다) */
export function oddNow(m: ICaMasked, off: { [at: string]: boolean }): ICaMasked['odd'] {
  const odd = { ...m.odd };
  const all = sentencesOf(m, off);
  const mark = (x: ISentence): void => x.l.forEach((t) => t.n && (odd[t.n] = true));
  const some = (x: ISentence): boolean => x.l.some((t) => !!t.n);
  let alone = false;
  /** 까닭만 적은 문장들. 뒤에 붙이거나 떼라는 문장이 오면 누구의 까닭인지 알 수 없을 수 있다 */
  let causes: ISentence[] = [];
  const names = (x: ISentence): string => x.l.reduce((l: number[], t) => (t.n && l.indexOf(t.n) < 0 ? l.concat(t.n) : l), []).sort().join();
  all.forEach((x, i) => {
    if (x.way) {
      // 혼자 한 줄인 '분리', '같은 반'은 뒤의 이름들에 걸린 제목일 수 있어, 앞의 까닭만 적은 줄은 다시 보게 한다
      const next = all[i + 1];
      if (!some(x) && next && some(next) && !next.way && !next.l.some((t) => t.why) && next.at > x.at && causes.every((y) => y.at < x.at)) causes.forEach(mark);
      const run = some(x) ? causes.concat(x) : causes;
      if (causes.length && run.some((y) => names(y) !== names(run[0]))) run.forEach(mark);
      causes = [];
    }
    if (!some(x)) {
      // 제목이나 뒷말('… 학생들은 곤란합니다')에서 뺀 말은 모든 학생에게 걸릴 수 있다
      const t = x.l.map((y) => y.t).join('');
      if (x.gone || (x.l.some((y) => y.kind === 'cut') && !(HELLO.test(t) && !AGAINST.test(t) && !WAY.test(` ${t} `)))) alone = true;
      return;
    }
    if (x.gone || splitByCause(x.l) || x.l.some((t) => t.kind === 'cut' && !t.why)) mark(x);
    if (!x.way && x.l.some((t) => t.why)) causes.push(x);
  });
  // 뒤에 떼라거나 붙이라는 말이 없으면 그 말이 까닭과 함께 빠졌거나 제목을 따르는 것일 수 있다
  causes.forEach(mark);
  if (alone) m.who.forEach((w) => (odd[w.n] = true));
  // 이름만 적은 문장은 다른 문장의 말을 따르므로, 어디든 다시 볼 것이 있으면 함께 본다
  else if (Object.keys(odd).length) all.filter((x) => !x.way).forEach(mark);
  return odd;
}
/** 모르는 말이 든 까닭 절은 아는 말까지 함께 뺀다('같이 있으면 너무 떠들어서' 전체) */
function cutCauses(l: ICaToken[]): ICaToken[] {
  const out = l.map((t) => ({ ...t }));
  // '안 지훈이'처럼 띄어 쓴 성이 아는 말과 같으면 뒤의 모르는 말과 함께 뺀다
  out.forEach((t, i) => {
    if (t.kind === 'ok' && /^[안한명두네외소]$/.test(t.t) && out[i + 1] && !out[i + 1].t.trim() && out[i + 2] && out[i + 2].kind === 'cut' && HANGUL.test(out[i + 2].t)) t.kind = 'cut';
  });
  // '피해'는 '피해 주세요'일 때만 피하라는 말이다(학교폭력 피해일 수 있다). '안 좋다'는 까닭이다
  const word = (i: number): ICaToken | undefined => out.slice(i + 1).filter((t) => t.t.trim())[0];
  out.forEach((t, i) => {
    const n = word(i);
    const was = out.slice(0, i).filter((x) => x.t.trim()).pop();
    if (t.kind === 'ok' && t.t === '피해' && (!(n && /^(?:주세요|주시면|주시고|주시기|주십시오|주셨으면|줘|줘요|줬으면)$/.test(n.t)) || (was && /(?:에게|한테|께)$/.test(was.t)))) t.kind = 'cut';
    if (t.kind === 'ok' && t.t === '안' && n && n.kind === 'ok' && /^좋/.test(n.t)) t.kind = n.kind = 'cut';
  });
  let from = 0;
  const close = (to: number, cause: boolean): void => {
    const part = out.slice(from, to);
    const odd = part.some((t) => t.kind === 'cut');
    const loose = part.some((t) => t.kind === 'ok' && /^있(?:으면|어|게|지)/.test(t.t));
    // 뺀 절에 떼기나 반, '안'을 뜻하는 말이 있었으면 까닭으로만 보지 않는다
    const way = WAY.test(part.map((t) => t.t).join(''));
    if (odd && (cause || loose))
      part.forEach((t, i) => {
        // 학생에 바로 붙은 토씨는 남긴다
        if (t.kind === 'ok' && !(i > 0 && part[i - 1].kind === 'stu' && PART.test(t.t))) t.kind = 'cut';
        if (t.kind === 'cut' && (cause || loose) && !way) t.why = true;
      });
    from = to;
  };
  out.forEach((t, i) => {
    if (t.kind === 'gap' && /[.!?]/.test(t.t)) close(i + 1, false);
    else if (t.kind === 'cut' && CAUSE.test(t.t) && !NOT_CAUSE.test(t.t)) close(i + 1, true);
  });
  close(out.length, false);
  return out;
}
/** 실제로 보내는 글. off = 담당자가 더 지운 낱말('줄-차례') */
export function sentText(m: ICaMasked, off: { [at: string]: boolean } = {}): string {
  return m.lines
    .map((l, i) => {
      let out = '';
      l.forEach((t, j) => {
        const cut = t.kind === 'cut' || (off[`${i}-${j}`] && t.kind !== 'gap');
        const add = cut ? GONE : t.kind === 'stu' ? `학생${t.n}` : t.t;
        // 번호 바로 뒤에 숫자나 다른 번호가 붙지 않게(학생1 2반이 학생12반이 되지 않게)
        out += `${/학생\d+$/.test(out) && /^(?:\d|학생)/.test(add) ? ' ' : ''}${cut ? ` ${add} ` : add}`;
      });
      return out
        .replace(/\s+/g, ' ')
        .replace(/\(뺌\)(?:[\s,·/]*\(뺌\))+/g, GONE)
        .replace(/\s+([.,!?])/g, '$1')
        .replace(/([,.!?])(?:\s*[,.])+/g, '$1')
        .replace(/\(\s*\)/g, '')
        .trim();
    })
    .filter((l) => /학생\d|[가-힣]/.test(l))
    .join('\n');
}
// ---------------------------------------------------------------- 묻기

const ABOUT = `너는 한국 고등학교에서 새 학년 반을 나누는 화면을 돕는 도우미다.
학생은 이름 대신 학생1, 학생2처럼 번호로만 나온다. 누구인지 묻거나 짐작하지 않는다. 글에서 까닭은 미리 뺐으므로 까닭을 묻거나 지어내지 않는다.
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
