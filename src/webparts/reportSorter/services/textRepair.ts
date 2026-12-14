/**
 * 깨진 한글 되살리기(실행기 기록).
 * 실행기(PowerShell 5.1)가 예전에 UTF-8로 저장된 기록을 ISO-8859-1로 읽고 다시 UTF-8로 저장해
 * '가'(EA B0 80)가 'ê°\u0080'처럼, 두 번 겪으면 'Ãª°...'처럼 보였다. v14 실행기부터는 새로 깨지지 않고,
 * 이미 깨져 저장된 글자는 화면에 보일 때 이 함수로 되돌린다.
 *
 * 방법: 0x80~0xFF 바이트로 읽힐 수 있는 글자가 이어진 덩어리만 바이트로 되돌려 UTF-8로 엄격하게 읽어 본다.
 * 올바른 UTF-8이 될 때만 바꾸고(여러 번 깨진 글자는 바뀌지 않을 때까지 되풀이, 최대 20번), 아니면 그대로 둔다.
 * 한글(가~힣)·영문·숫자는 덩어리에 들지 않아 그대로이고, 'café'의 é처럼 홀로 있는 라틴 글자도 UTF-8이 아니어서 그대로다.
 */

/** Windows-1252가 0x80~0x9F 자리에 둔 글자 → 바이트(ISO-8859-1 말고 1252로 읽힌 경우) */
const CP1252: { [ch: string]: number } = {
  '€': 0x80, '‚': 0x82, 'ƒ': 0x83, '„': 0x84, '…': 0x85, '†': 0x86, '‡': 0x87, 'ˆ': 0x88,
  '‰': 0x89, 'Š': 0x8a, '‹': 0x8b, 'Œ': 0x8c, 'Ž': 0x8e, '‘': 0x91, '’': 0x92, '“': 0x93,
  '”': 0x94, '•': 0x95, '–': 0x96, '—': 0x97, '˜': 0x98, '™': 0x99, 'š': 0x9a, '›': 0x9b,
  'œ': 0x9c, 'ž': 0x9e, 'Ÿ': 0x9f
};

const byteOf = (ch: string): number => {
  const c = ch.charCodeAt(0);
  if (c >= 0x80 && c <= 0xff) return c;
  const b = CP1252[ch];
  return b === undefined ? -1 : b;
};

/** 바이트 → 글자(UTF-8로 엄격하게, 틀리면 undefined) */
export function strictUtf8(bytes: number[]): string | undefined {
  let out = '';
  for (let i = 0; i < bytes.length; ) {
    const b = bytes[i];
    let n = 0;
    let cp = 0;
    if (b < 0x80) {
      cp = b;
      n = 0;
    } else if (b >= 0xc2 && b <= 0xdf) {
      cp = b & 0x1f;
      n = 1;
    } else if (b >= 0xe0 && b <= 0xef) {
      cp = b & 0x0f;
      n = 2;
    } else if (b >= 0xf0 && b <= 0xf4) {
      cp = b & 0x07;
      n = 3;
    } else return undefined;
    if (i + n >= bytes.length + (n ? 0 : 1)) return undefined;
    for (let k = 1; k <= n; k++) {
      const c = bytes[i + k];
      if (c === undefined || (c & 0xc0) !== 0x80) return undefined;
      cp = (cp << 6) | (c & 0x3f);
    }
    // 너무 길게 적은 글자·대리 영역·범위 밖은 틀림으로 본다
    if ((n === 2 && cp < 0x800) || (n === 3 && (cp < 0x10000 || cp > 0x10ffff)) || (cp >= 0xd800 && cp <= 0xdfff)) return undefined;
    out += String.fromCodePoint ? String.fromCodePoint(cp) : String.fromCharCode(cp);
    i += n + 1;
  }
  return out;
}

/** 깨진 덩어리: Latin-1 글자와 CP1252로 바뀐 글자(CP1252 표의 글자와 같음) */
const RUN = /[\u0080-\u00FF\u20ac\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\u017d\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\u017e\u0178]+/g;

/** 한 번 깨진 덩어리를 되돌린다(바뀐 것이 없으면 그대로) */
function repairOnce(s: string): string {
  return s.replace(RUN, (run) => {
    const bytes = run.split('').map(byteOf);
    if (bytes.some((b) => b < 0)) return run;
    const t = strictUtf8(bytes);
    return t === undefined ? run : t;
  });
}

/** 되풀이 한도(실행할 때마다 한 번 더 깨졌던 기록은 여러 겹일 수 있다) */
export const REPAIR_MAX_ROUNDS = 20;

/** 깨진 한글을 되돌린다(바뀌지 않을 때까지, 최대 20번: 여러 번 깨진 글자도). 정상 글자는 그대로 */
export function repairMojibake(s: string): string {
  if (typeof s !== 'string' || !/[\u0080-ÿ]/.test(s)) return s;
  let cur = s;
  for (let i = 0; i < REPAIR_MAX_ROUNDS; i++) {
    const next = repairOnce(cur);
    if (next === cur) break;
    cur = next;
  }
  return cur;
}

/** 객체 안 모든 글자에 repairMojibake(실행기 결과 파일을 읽은 뒤) */
export function repairDeep<T>(v: T): T {
  if (typeof v === 'string') return repairMojibake(v) as unknown as T;
  if (Array.isArray(v)) return v.map((x) => repairDeep(x)) as unknown as T;
  if (v && typeof v === 'object') {
    const out: { [k: string]: unknown } = {};
    Object.keys(v as object).forEach((k) => (out[k] = repairDeep((v as { [k: string]: unknown })[k])));
    return out as T;
  }
  return v;
}
