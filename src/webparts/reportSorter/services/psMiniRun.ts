/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 시험 전용(14회차 g3, R14C-5·R14C-6): 실행기 runbook(PowerShell) 글의 일부를 그대로 돌려 보는 작은 해석기.
 * 이 저장소를 돌리는 곳에는 pwsh가 없어, 실행기 함수(Settings-NoStudent·No-Student-Rule 등)를 글자 검사가 아니라
 * 실제 흐름으로 확인하려고 둔다. 앱 코드는 이 파일을 불러오지 않는다(시험만).
 *
 * 다루는 문법만(그 밖은 바로 오류를 던져 잘못 해석한 채 통과하지 않게): function(형식 붙은 매개변수), if/elseif/else, try/catch,
 * foreach, return(,$배열 포함), = / +=, ;·줄바꿈, @(…), @{ 이름 = 값; … }, '글'(''), 숫자, $null/$true/$false, $script:이름, $_(catch 안),
 * .속성·.'글 속성'·.$변수 속성, [색인], 속성·색인에 넣기, 속성에 더하기(+=), .Trim()/.ToLower()/.ToUpper(), .ContainsKey()/.Contains()(표),
 * [regex]::Match/IsMatch(.Success·.Groups[n].Value), [DateTime]::UtcNow/Parse(…).ToUniversalTime()와 두 시각 빼기(.TotalDays),
 * [string] 바꾸기, -is [string], -not -and -or -eq -ne -ge -gt -lt -le -match -notmatch -contains -notcontains, + -, 명령 모양 부르기(이름 인자 인자).
 * PowerShell처럼: 함수 결과는 내보낸 것들(0개 = $null, 1개 = 그 값, 여럿 = 배열), @()는 늘 배열, 글 비교·-match·-contains는 대소문자를 가리지 않음,
 * 배열 -eq/-ne/-match/-notmatch는 맞는 것만 거른 배열([regex]::Match는 대소문자를 가림).
 * 15회차 g3(R15C-9): try/catch는 PowerShell 예외(PsError: throw, 시험 가짜가 던진 PsError, 잘못된 정규식·날짜)만 잡는다. 해석기 자체 오류
 * (없는 함수·다루지 않는 메서드·문법)는 catch가 삼키지 않고 시험을 실패시킨다(스텁이 빠졌는데 PS 예외처럼 보여 엉뚱하게 통과하지 않게).
 * .NET 정규식은 JS와 다른 곳을 바꾸거나(\A → ^, \z → 끝, \Z·$ → 끝 또는 마지막 줄바꿈 앞) 다루지 않는다고 오류를 낸다((?i) 같은 안쪽 선택,
 * \G, \p{…}, (?'이름'…), (?#…), 그리고 ASCII가 아닌 글에 \d·\w·\b — .NET은 유니코드 숫자·글자로 본다).
 */

type Tok = { t: string; v: string; sp: boolean };

const WORD_OPS = ['-not', '-and', '-or', '-eq', '-ne', '-ge', '-gt', '-lt', '-le', '-match', '-notmatch', '-contains', '-notcontains', '-is'];

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  let sp = true;
  const ends = (): boolean => {
    const p = out[out.length - 1];
    return !!p && (p.t === 'var' || p.t === ')' || p.t === ']' || p.t === 'member' || p.t === 'str');
  };
  while (i < src.length) {
    const c = src[i];
    if (c === ' ' || c === '\t' || c === '\r') {
      i++;
      sp = true;
      continue;
    }
    if (c === '#') {
      while (i < src.length && src[i] !== '\n') i++;
      continue;
    }
    const push = (t: string, v: string, n: number): void => {
      out.push({ t, v, sp });
      i += n;
      sp = false;
    };
    if (c === '\n') {
      push('nl', '\n', 1);
      sp = true;
      continue;
    }
    if (c === "'") {
      let j = i + 1;
      let s = '';
      for (;;) {
        if (j >= src.length) throw new Error('끝나지 않은 글');
        if (src[j] === "'") {
          if (src[j + 1] === "'") {
            s += "'";
            j += 2;
            continue;
          }
          break;
        }
        s += src[j++];
      }
      push('str', s, j + 1 - i);
      continue;
    }
    if (c === '"') throw new Error('큰따옴표 글은 다루지 않음');
    if (c === '$') {
      const m = /^\$(script:)?([A-Za-z_][A-Za-z0-9_]*)/.exec(src.slice(i));
      if (!m) throw new Error(`알 수 없는 변수: ${src.slice(i, i + 10)}`);
      push('var', (m[1] ? 'script:' : '') + m[2], m[0].length);
      continue;
    }
    if (c === '@' && src[i + 1] === '(') {
      push('@(', '@(', 2);
      continue;
    }
    if (c === '@' && src[i + 1] === '{') {
      push('@{', '@{', 2);
      continue;
    }
    if (c === ':' && src[i + 1] === ':') {
      push('::', '::', 2);
      continue;
    }
    if (c === '+' && src[i + 1] === '=') {
      push('+=', '+=', 2);
      continue;
    }
    if (c === '-') {
      const m = /^-[a-z]+/i.exec(src.slice(i));
      if (m && WORD_OPS.indexOf(m[0].toLowerCase()) >= 0) {
        push('op', m[0].toLowerCase(), m[0].length);
        continue;
      }
      if (!m && (src[i + 1] === ' ' || src[i + 1] === '\t')) {
        // 빼기(띄어 쓴 것만: -1 같은 음수·모르는 -연산자는 다루지 않음)
        push('-', '-', 1);
        continue;
      }
      throw new Error(`알 수 없는 연산자: ${src.slice(i, i + 12)}`);
    }
    if (c === '.' && !sp && ends() && src[i + 1] === "'") {
      // .'@odata.id' 처럼 글로 쓴 속성 이름
      const e = src.indexOf("'", i + 2);
      if (e < 0) throw new Error('끝나지 않은 속성 이름');
      push('member', src.slice(i + 2, e), e + 1 - i);
      continue;
    }
    if (c === '.' && !sp && ends() && src[i + 1] === '$') {
      // .$k 처럼 변수로 고르는 속성(뒤의 변수는 따로 읽음)
      push('dyn', '.', 1);
      continue;
    }
    if (c === '.' && !sp && ends()) {
      const m = /^\.([A-Za-z_][A-Za-z0-9_]*)/.exec(src.slice(i));
      if (!m) throw new Error('잘못된 속성');
      push('member', m[1], m[0].length);
      continue;
    }
    if (c === '[') {
      if (!sp && ends()) {
        push('[', '[', 1);
        continue;
      }
      const m = /^\[([A-Za-z.]+)\]/.exec(src.slice(i));
      if (!m) throw new Error('잘못된 형식');
      push('type', m[1].toLowerCase(), m[0].length);
      continue;
    }
    if ('(){}],;=+'.indexOf(c) >= 0) {
      push(c, c, 1);
      continue;
    }
    if (/[0-9]/.test(c)) {
      const m = /^[0-9]+/.exec(src.slice(i))!;
      push('num', m[0], m[0].length);
      continue;
    }
    const w = /^[A-Za-z][A-Za-z0-9]*(?:-[A-Za-z0-9]+)*/.exec(src.slice(i));
    if (w) {
      push('word', w[0], w[0].length);
      continue;
    }
    throw new Error(`알 수 없는 글자: ${src.slice(i, i + 10)}`);
  }
  out.push({ t: 'eof', v: '', sp: true });
  return out;
}

type Node = any;

class Parser {
  private p = 0;
  public constructor(private toks: Tok[]) {}
  private peek(k = 0): Tok {
    return this.toks[this.p + k];
  }
  private next(): Tok {
    return this.toks[this.p++];
  }
  private eat(t: string, v?: string): Tok {
    const x = this.next();
    if (x.t !== t || (v !== undefined && x.v !== v)) throw new Error(`'${v || t}'이(가) 와야 함, 받은 것: '${x.v}' (${x.t})`);
    return x;
  }
  private skipNl(): void {
    while (this.peek().t === 'nl' || this.peek().t === ';') this.p++;
  }
  private isWord(v: string, k = 0): boolean {
    const x = this.peek(k);
    return x.t === 'word' && x.v.toLowerCase() === v;
  }
  public program(): Node[] {
    const out: Node[] = [];
    this.skipNl();
    while (this.peek().t !== 'eof') {
      out.push(this.statement());
      this.skipNl();
    }
    return out;
  }
  private block(): Node[] {
    this.eat('{');
    const out: Node[] = [];
    this.skipNl();
    while (this.peek().t !== '}') {
      out.push(this.statement());
      this.skipNl();
    }
    this.eat('}');
    return out;
  }
  /** 줄바꿈을 건너뛰고 elseif/else/catch가 오면 true(아니면 제자리) */
  private lookWord(v: string): boolean {
    let k = 0;
    while (this.peek(k).t === 'nl') k++;
    if (this.isWord(v, k)) {
      this.p += k;
      return true;
    }
    return false;
  }
  private statement(): Node {
    if (this.isWord('function')) {
      this.next();
      const name = this.eat('word').v;
      const params: { name: string; type?: string }[] = [];
      this.eat('(');
      while (this.peek().t !== ')') {
        let type: string | undefined;
        if (this.peek().t === 'type') type = this.next().v;
        params.push({ name: this.eat('var').v, type });
        if (this.peek().t === ',') this.next();
      }
      this.eat(')');
      return { k: 'func', name: name.toLowerCase(), params, body: this.block() };
    }
    if (this.isWord('if')) {
      this.next();
      const arms: { cond: Node; body: Node[] }[] = [];
      this.eat('(');
      const c = this.pipeline();
      this.eat(')');
      arms.push({ cond: c, body: this.block() });
      let other: Node[] | undefined;
      for (;;) {
        if (this.lookWord('elseif')) {
          this.next();
          this.eat('(');
          const c2 = this.pipeline();
          this.eat(')');
          arms.push({ cond: c2, body: this.block() });
          continue;
        }
        if (this.lookWord('else')) {
          this.next();
          other = this.block();
        }
        break;
      }
      return { k: 'if', arms, other };
    }
    if (this.isWord('try')) {
      this.next();
      const body = this.block();
      if (!this.lookWord('catch')) throw new Error('try 뒤 catch 없음');
      this.next();
      return { k: 'try', body, handler: this.block() };
    }
    if (this.isWord('foreach')) {
      this.next();
      this.eat('(');
      const v = this.eat('var').v;
      if (!this.isWord('in')) throw new Error('foreach in 없음');
      this.next();
      const list = this.pipeline();
      this.eat(')');
      return { k: 'foreach', v, list, body: this.block() };
    }
    if (this.isWord('return')) {
      this.next();
      const t = this.peek().t;
      if (t === 'nl' || t === ';' || t === '}' || t === 'eof') return { k: 'return' };
      return { k: 'return', e: this.pipeline() };
    }
    if (this.isWord('throw')) {
      this.next();
      return { k: 'throw', e: this.pipeline() };
    }
    if (this.peek().t === 'var' && (this.peek(1).t === '=' || this.peek(1).t === '+=')) {
      const v = this.next().v;
      const op = this.next().t;
      return { k: 'assign', v, op, e: this.pipeline() };
    }
    if (this.peek().t === 'var' && (this.peek(1).t === '[' || this.peek(1).t === 'member')) {
      // $script:x[$k] = … / $t.source = …
      const save = this.p;
      const target = this.postfix();
      if (this.peek().t === '=' && (target.k === 'index' || target.k === 'member')) {
        this.next();
        return { k: target.k === 'index' ? 'setIndex' : 'setMember', target, e: this.pipeline() };
      }
      // $res.failed += … (속성에 더하기)
      if (this.peek().t === '+=' && target.k === 'member') {
        this.next();
        return { k: 'setMember', target, add: true, e: this.pipeline() };
      }
      this.p = save;
    }
    return { k: 'emit', e: this.pipeline() };
  }
  /** 명령(이름 인자…) 또는 식 */
  private pipeline(): Node {
    const x = this.peek();
    if (x.t === 'word' && ['if', 'try', 'foreach', 'return', 'function', 'throw'].indexOf(x.v.toLowerCase()) < 0) {
      this.next();
      const args: Node[] = [];
      for (;;) {
        const t = this.peek().t;
        if (t === 'nl' || t === ';' || t === '}' || t === ')' || t === 'eof' || t === 'op' || t === ',') break;
        args.push(this.postfix());
      }
      return { k: 'call', name: x.v.toLowerCase(), args };
    }
    return this.expr();
  }
  private expr(): Node {
    let l = this.cmp();
    while (this.peek().t === 'op' && (this.peek().v === '-and' || this.peek().v === '-or')) {
      const op = this.next().v;
      const r = this.cmp();
      l = { k: 'logic', op, l, r };
    }
    return l;
  }
  private cmp(): Node {
    let l = this.add();
    while (this.peek().t === 'op' && this.peek().v !== '-and' && this.peek().v !== '-or' && this.peek().v !== '-not') {
      const op = this.next().v;
      if (op === '-is') {
        l = { k: 'is', l, type: this.eat('type').v };
        continue;
      }
      l = { k: 'bin', op, l, r: this.add() };
    }
    return l;
  }
  private add(): Node {
    let l = this.unary();
    while (this.peek().t === '+' || this.peek().t === '-') {
      const op = this.next().t;
      l = { k: 'bin', op, l, r: this.unary() };
    }
    return l;
  }
  private unary(): Node {
    const x = this.peek();
    if (x.t === 'op' && x.v === '-not') {
      this.next();
      return { k: 'not', e: this.unary() };
    }
    if (x.t === 'type' && this.peek(1).t !== '::') {
      this.next();
      return { k: 'cast', type: x.v, e: this.unary() };
    }
    return this.postfix();
  }
  private postfix(): Node {
    let e = this.primary();
    for (;;) {
      const x = this.peek();
      if (x.t === 'member') {
        this.next();
        if (this.peek().t === '(' && !this.peek().sp) {
          this.next();
          const args: Node[] = [];
          while (this.peek().t !== ')') {
            args.push(this.expr());
            if (this.peek().t === ',') this.next();
          }
          this.eat(')');
          e = { k: 'method', o: e, name: x.v.toLowerCase(), args };
        } else e = { k: 'member', o: e, name: x.v };
        continue;
      }
      if (x.t === 'dyn') {
        this.next();
        e = { k: 'member', o: e, name: '', dyn: { k: 'var', v: this.eat('var').v } };
        continue;
      }
      if (x.t === '[') {
        this.next();
        const i = this.expr();
        this.eat(']');
        e = { k: 'index', o: e, i };
        continue;
      }
      return e;
    }
  }
  private primary(): Node {
    const x = this.next();
    if (x.t === 'str') return { k: 'lit', v: x.v };
    if (x.t === 'num') return { k: 'lit', v: Number(x.v) };
    if (x.t === 'var') {
      const n = x.v.toLowerCase();
      if (n === 'null') return { k: 'lit', v: null };
      if (n === 'true') return { k: 'lit', v: true };
      if (n === 'false') return { k: 'lit', v: false };
      return { k: 'var', v: x.v };
    }
    if (x.t === '(') {
      const e = this.pipeline();
      this.eat(')');
      return { k: 'paren', e };
    }
    if (x.t === 'type' && this.peek().t === '::') {
      // [regex]::Match(…) · [DateTime]::UtcNow
      this.next();
      const name = this.eat('word').v.toLowerCase();
      if (this.peek().t === '(' && !this.peek().sp) {
        this.next();
        const args: Node[] = [];
        while (this.peek().t !== ')') {
          args.push(this.expr());
          if (this.peek().t === ',') this.next();
        }
        this.eat(')');
        return { k: 'static', type: x.v, name, args };
      }
      return { k: 'static', type: x.v, name };
    }
    if (x.t === ',') {
      // 한 개짜리 배열(return ,$list: 배열을 풀지 않고 하나로 내보냄)
      return { k: 'wrap', e: this.unary() };
    }
    if (x.t === '@{') {
      const pairs: { key: string; e: Node }[] = [];
      this.skipNl();
      while (this.peek().t !== '}') {
        const kt = this.next();
        if (kt.t !== 'word' && kt.t !== 'str') throw new Error(`표 이름이 와야 함, 받은 것: '${kt.v}'`);
        this.eat('=');
        pairs.push({ key: kt.v, e: this.pipeline() });
        this.skipNl();
      }
      this.eat('}');
      return { k: 'hash', pairs };
    }
    if (x.t === '@(') {
      const items: Node[] = [];
      this.skipNl();
      while (this.peek().t !== ')') {
        items.push(this.pipeline());
        this.skipNl();
        if (this.peek().t === ',') {
          this.next();
          this.skipNl();
        }
      }
      this.eat(')');
      return { k: 'array', items };
    }
    throw new Error(`식이 와야 함, 받은 것: '${x.v}' (${x.t})`);
  }
}

/** 함수가 내보낸 것들 */
class Out {
  public constructor(public items: unknown[]) {}
}
class ReturnSignal {
  public constructor(public items: unknown[]) {}
}
/** PowerShell throw(시험 가짜 함수도 이것을 던지면 실행기 오류처럼 catch로 감) */
/** PowerShell이 던지는 오류(throw·잘못된 값). 시험 해석기 자체의 오류(Error)와 나눈다 */
export class PsError extends Error {
  public readonly isPsError: boolean = true;
  public constructor(message?: string) {
    super(message);
    // ES5로 빌드하면 Error를 이어받은 클래스의 instanceof가 깨지므로 프로토타입을 다시 잇는다(heft 빌드·jest, R15C-8)
    Object.setPrototypeOf(this, PsError.prototype);
  }
}

const collapse = (v: unknown): unknown => {
  if (v instanceof Out) return v.items.length === 0 ? null : v.items.length === 1 ? v.items[0] : v.items.slice();
  return v;
};
const toItems = (v: unknown): unknown[] => {
  if (v instanceof Out) return v.items.slice();
  if (Array.isArray(v)) return v.slice();
  return [v];
};
export function truthy(v0: unknown): boolean {
  const v = collapse(v0);
  if (v === null || v === undefined) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'string') return v.length > 0;
  if (Array.isArray(v)) return v.length === 0 ? false : v.length === 1 ? truthy(v[0]) : true;
  return true;
}
const asString = (v0: unknown): string => {
  const v = collapse(v0);
  if (v === null || v === undefined) return '';
  if (Array.isArray(v)) return v.map(asString).join(' ');
  return String(v);
};
const eqPs = (a: unknown, b: unknown): boolean => {
  if (a === null || a === undefined || b === null || b === undefined) return (a === null || a === undefined) && (b === null || b === undefined);
  if (typeof a === 'string') return a.toLowerCase() === asString(b).toLowerCase();
  if (typeof a === 'number') return a === Number(b);
  if (typeof a === 'boolean') return a === truthy(b);
  return a === b;
};
const keyOf = (o: Record<string, unknown>, name: string): string | undefined => {
  const n = name.toLowerCase();
  return Object.keys(o).filter((k) => k.toLowerCase() === n)[0];
};
const memberOf = (o: unknown, name: string): unknown => {
  if (o === null || o === undefined) return null;
  if (Array.isArray(o)) {
    if (name.toLowerCase() === 'count' || name.toLowerCase() === 'length') return o.length;
    const r: unknown[] = [];
    o.forEach((x) => {
      const v = memberOf(x, name);
      if (v !== null && v !== undefined) (Array.isArray(v) ? v : [v]).forEach((y) => r.push(y));
    });
    return r.length === 0 ? null : r.length === 1 ? r[0] : r;
  }
  if (typeof o === 'string') return name.toLowerCase() === 'length' ? o.length : null;
  if (typeof o === 'object') {
    const k = keyOf(o as Record<string, unknown>, name);
    const v = k === undefined ? null : (o as Record<string, unknown>)[k];
    return v === undefined ? null : v;
  }
  return null;
};

/** [DateTime] 값(밀리초) */
class PsDate {
  public constructor(public readonly ms: number) {}
}

/**
 * .NET 정규식 글을 JS 정규식 글로(R15C-9). 뜻이 같은 것만 바꾸고, 다르게 도는 것은 다루지 않는다고 오류를 낸다(PsError 아님: catch가 삼키지 않음).
 * unicodeClass: \d·\w·\b(와 대문자)를 썼는지 — ASCII가 아닌 글에 쓰면 .NET(유니코드)과 JS(ASCII)가 달라 그때 오류
 */
export function netRegexSource(src: string): { source: string; unicodeClass: boolean } {
  let out = '';
  let unicodeClass = false;
  let inClass = false;
  for (let i = 0; i < src.length; i++) {
    const c = src[i];
    if (c === '\\') {
      const n = src[i + 1];
      if (n === undefined) return { source: src, unicodeClass }; // 끝의 \ 는 JS도 오류(잘못된 정규식)
      if ('dDwWbB'.indexOf(n) >= 0) unicodeClass = true;
      if (!inClass && n === 'A') out += '^';
      else if (!inClass && n === 'z') out += '$';
      else if (!inClass && n === 'Z') out += '(?=\\n?$)';
      else if (n === 'G' || n === 'p' || n === 'P' || n === 'k') throw new Error(`다루지 않는 .NET 정규식: \\${n}`);
      else out += c + n;
      i++;
      continue;
    }
    if (inClass) {
      // 문자 묶음 빼기 [a-z-[aeiou]]: JS는 오류 없이 다른 뜻으로 맞추므로 다루지 않음(16회차 R16C-7)
      if (c === '-' && src[i + 1] === '[') throw new Error(`다루지 않는 .NET 정규식: 문자 묶음 빼기 ${src.slice(i, i + 6)}`);
      if (c === ']') inClass = false;
      out += c;
      continue;
    }
    if (c === '[') {
      inClass = true;
      out += c;
      if (src[i + 1] === '^') out += src[++i];
      if (src[i + 1] === ']') out += src[++i]; // .NET도 맨 앞 ]는 글자
      continue;
    }
    if (c === '(' && src[i + 1] === '?') {
      const rest = src.slice(i + 2);
      // 안쪽 선택 (?i) (?i:…), 주석 (?#…), 따옴표 이름 (?'이름'…)은 JS에 없거나 뜻이 다름.
      // 원자 그룹 (?>…), 조건 그룹 (?(…)…), 짝 맞추기 그룹 (?<이름-이름>…)·(?<-이름>…)도 JS에 없음:
      // JS가 '잘못된 정규식'(PsError)으로 던지면 .NET에서 맞는 무늬를 시험이 무효로 보므로 다루지 않는다고 오류(16회차 R16C-7)
      if (/^[imnsx-]+[):]/.test(rest) || /^[#'>(]/.test(rest) || /^<[A-Za-z0-9_]*-/.test(rest)) {
        throw new Error(`다루지 않는 .NET 정규식: ${src.slice(i, i + 6)}`);
      }
    }
    // .NET의 $(여러 줄 아님)는 끝 또는 마지막 줄바꿈 바로 앞
    out += c === '$' ? '(?=\\n?$)' : c;
  }
  return { source: out, unicodeClass };
}

/** .NET 정규식으로 맞춰 보기(ignoreCase: -match는 true, [regex]::Match는 false) */
function netExec(pattern: string, subject: string, ignoreCase: boolean): RegExpExecArray | undefined {
  const t = netRegexSource(pattern);
  // eslint-disable-next-line no-control-regex
  if (t.unicodeClass && /[^\x00-\x7f]/.test(subject)) throw new Error('다루지 않음: ASCII가 아닌 글에 \\d·\\w·\\b(.NET은 유니코드로 봄)');
  let re: RegExp;
  try {
    // eslint-disable-next-line @rushstack/security/no-unsafe-regexp -- 시험이 runbook 글의 모양을 그대로 돌린다
    re = new RegExp(t.source, ignoreCase ? 'i' : '');
  } catch {
    throw new PsError(`잘못된 정규식: ${pattern}`);
  }
  return re.exec(subject) || undefined;
}

export type PsStub = (...args: unknown[]) => unknown;

/** 해석기 하나(전역 변수·함수). 함수 본문은 runbook 글에서, 바깥 함수(G·Read-JsonFile 등)는 시험이 가짜로 넣는다 */
export class PsMini {
  public readonly globals: Record<string, unknown> = {};
  private funcs: Record<string, Node> = {};
  private stubs: Record<string, PsStub> = {};
  /** 가짜 함수가 불린 기록(이름 소문자) */
  public readonly calls: { name: string; args: unknown[] }[] = [];

  public load(src: string): this {
    this.exec(new Parser(tokenize(src)).program(), undefined);
    return this;
  }
  public stub(name: string, f: PsStub): this {
    this.stubs[name.toLowerCase()] = f;
    return this;
  }
  public set(name: string, v: unknown): this {
    this.globals[name.replace(/^script:/i, '').toLowerCase()] = v;
    return this;
  }
  public get(name: string): unknown {
    return this.globals[name.replace(/^script:/i, '').toLowerCase()];
  }
  /** 함수를 불러 결과(변수에 받은 것처럼)를 돌려준다 */
  public call(name: string, ...args: unknown[]): unknown {
    return collapse(this.invoke(name.toLowerCase(), args));
  }

  private invoke(name: string, args: unknown[]): Out {
    const stub = this.stubs[name];
    if (stub) {
      this.calls.push({ name, args });
      const v = stub(...args);
      return new Out(v === undefined ? [] : [v]);
    }
    const f = this.funcs[name];
    if (!f) throw new Error(`없는 함수: ${name}`);
    const local: Record<string, unknown> = {};
    f.params.forEach((p: { name: string; type?: string }, i: number) => {
      const a = collapse(args[i] === undefined ? null : args[i]);
      local[p.name.toLowerCase()] = p.type === 'string' ? asString(a) : a;
    });
    const out: unknown[] = [];
    try {
      this.exec(f.body, local, out);
    } catch (e) {
      if (e instanceof ReturnSignal) return new Out(out.concat(e.items));
      throw e;
    }
    return new Out(out);
  }

  private exec(body: Node[], local: Record<string, unknown> | undefined, out: unknown[] = []): void {
    for (const s of body) this.stmt(s, local, out);
  }

  private setVar(name: string, v: unknown, local: Record<string, unknown> | undefined): void {
    if (/^script:/i.test(name) || !local) this.globals[name.replace(/^script:/i, '').toLowerCase()] = v;
    else local[name.toLowerCase()] = v;
  }
  private getVar(name: string, local: Record<string, unknown> | undefined): unknown {
    const n = name.replace(/^script:/i, '').toLowerCase();
    if (!/^script:/i.test(name) && local && Object.prototype.hasOwnProperty.call(local, n)) return local[n];
    return Object.prototype.hasOwnProperty.call(this.globals, n) ? this.globals[n] : null;
  }

  private stmt(s: Node, local: Record<string, unknown> | undefined, out: unknown[]): void {
    switch (s.k) {
      case 'func':
        this.funcs[s.name] = s;
        return;
      case 'if':
        for (const a of s.arms)
          if (truthy(this.ev(a.cond, local))) {
            this.exec(a.body, local, out);
            return;
          }
        if (s.other) this.exec(s.other, local, out);
        return;
      case 'try':
        try {
          this.exec(s.body, local, out);
        } catch (e) {
          // PowerShell 예외만 잡는다. 해석기 자체 오류(없는 함수·다루지 않는 문법)와 시험의 expect 실패는 그대로 올려 시험을 실패시킨다(R15C-9)
          if (!(e instanceof PsError)) throw e;
          this.setVar('_', { Exception: { Message: e.message } }, local);
          this.exec(s.handler, local, out);
        }
        return;
      case 'foreach': {
        const v = collapse(this.ev(s.list, local));
        const items = v === null || v === undefined ? [] : Array.isArray(v) ? v : [v];
        for (const x of items) {
          this.setVar(s.v, x, local);
          this.exec(s.body, local, out);
        }
        return;
      }
      case 'return':
        throw new ReturnSignal(s.e ? this.emitItems(this.ev(s.e, local)) : []);
      case 'throw':
        throw new PsError(asString(this.ev(s.e, local)));
      case 'assign': {
        const r = collapse(this.ev(s.e, local));
        if (s.op === '=') this.setVar(s.v, Array.isArray(r) ? r.slice() : r, local);
        else this.setVar(s.v, this.plus(this.getVar(s.v, local), r), local);
        return;
      }
      case 'setMember': {
        const o = collapse(this.ev(s.target.o, local)) as Record<string, unknown>;
        if (!o || typeof o !== 'object' || Array.isArray(o) || o instanceof PsDate) throw new Error('속성에 쓸 수 없음');
        const name = this.memberName(s.target, local);
        const at = keyOf(o, name) || name;
        const val = collapse(this.ev(s.e, local));
        o[at] = s.add ? this.plus(o[at], val) : val;
        return;
      }
      case 'setIndex': {
        const o = collapse(this.ev(s.target.o, local)) as Record<string, unknown>;
        if (!o || typeof o !== 'object') throw new Error('색인에 쓸 수 없음');
        o[asString(this.ev(s.target.i, local))] = collapse(this.ev(s.e, local));
        return;
      }
      case 'emit':
        this.emitItems(this.ev(s.e, local)).forEach((x) => out.push(x));
        return;
      default:
        throw new Error(`모르는 문장: ${s.k}`);
    }
  }

  /** 파이프라인으로 내보낼 때 배열은 풀린다 */
  private emitItems(v: unknown): unknown[] {
    if (v instanceof Out) return v.items;
    if (Array.isArray(v)) return v.slice();
    return [v];
  }

  private plus(a0: unknown, b0: unknown): unknown {
    const a = collapse(a0);
    const b = collapse(b0);
    if (Array.isArray(a)) return a.concat(Array.isArray(b) ? b : [b]);
    if (a === null || a === undefined) return Array.isArray(b) ? b.slice() : b;
    if (typeof a === 'string') return a + asString(b);
    if (typeof a === 'number') return a + Number(b);
    throw new Error('더할 수 없는 값');
  }

  /** .이름 · .'글' · .$변수 */
  private memberName(e: Node, local: Record<string, unknown> | undefined): string {
    return e.dyn ? asString(this.ev(e.dyn, local)) : e.name;
  }

  /** [regex]::Match/IsMatch(대소문자를 가림), [DateTime]::UtcNow/Parse */
  private staticCall(e: Node, local: Record<string, unknown> | undefined): unknown {
    const args: unknown[] = (e.args || []).map((a: Node) => collapse(this.ev(a, local)));
    const kind = `${e.type}::${e.name}${e.args ? '()' : ''}`;
    if (kind === 'regex::match()' && args.length === 2) {
      const m = netExec(asString(args[1]), asString(args[0]), false);
      const groups = m ? Array.from(m, (g) => ({ Success: g !== undefined, Value: g === undefined ? '' : g })) : [{ Success: false, Value: '' }];
      return { Success: !!m, Value: m ? m[0] : '', Groups: groups };
    }
    if (kind === 'regex::ismatch()' && args.length === 2) return !!netExec(asString(args[1]), asString(args[0]), false);
    if (kind === 'datetime::utcnow') return new PsDate(Date.now());
    if (kind === 'datetime::parse()' && args.length === 1) {
      const t = asString(args[0]).trim();
      const ms = t ? Date.parse(t) : NaN;
      if (isNaN(ms)) throw new PsError(`String was not recognized as a valid DateTime: ${t}`);
      return new PsDate(ms);
    }
    throw new Error(`다루지 않는 정적 부르기: [${e.type}]::${e.name}`);
  }

  private ev(e: Node, local: Record<string, unknown> | undefined): unknown {
    switch (e.k) {
      case 'lit':
        return e.v;
      case 'var':
        return this.getVar(e.v, local);
      case 'paren':
        return collapse(this.ev(e.e, local));
      case 'wrap':
        return new Out([collapse(this.ev(e.e, local))]);
      case 'array': {
        if (e.items.length === 1) {
          // @(f) 에서 f가 배열 하나를 내보냈으면(return ,$list) 그 배열 그대로(PowerShell처럼 감싸지 않음)
          const v = this.ev(e.items[0], local);
          if (v instanceof Out && v.items.length === 1 && Array.isArray(v.items[0])) return (v.items[0] as unknown[]).slice();
          return toItems(v);
        }
        const r: unknown[] = [];
        e.items.forEach((x: Node) => toItems(this.ev(x, local)).forEach((y) => r.push(y)));
        return r;
      }
      case 'call':
        return this.invoke(
          e.name,
          e.args.map((a: Node) => collapse(this.ev(a, local)))
        );
      case 'member':
        return memberOf(collapse(this.ev(e.o, local)), this.memberName(e, local));
      case 'hash': {
        const o: Record<string, unknown> = {};
        e.pairs.forEach((p: { key: string; e: Node }) => (o[p.key] = collapse(this.ev(p.e, local))));
        return o;
      }
      case 'static':
        return this.staticCall(e, local);
      case 'index': {
        const o = collapse(this.ev(e.o, local));
        const i = collapse(this.ev(e.i, local));
        if (o === null || o === undefined) return null;
        if (Array.isArray(o)) return typeof i === 'number' ? (o[i] === undefined ? null : o[i]) : null;
        if (typeof o === 'object') {
          const k = keyOf(o as Record<string, unknown>, asString(i));
          const v = k === undefined ? null : (o as Record<string, unknown>)[k];
          return v === undefined ? null : v;
        }
        return null;
      }
      case 'method': {
        const o = collapse(this.ev(e.o, local));
        const args = e.args.map((a: Node) => collapse(this.ev(a, local)));
        if (typeof o === 'string' && e.name === 'trim' && !args.length) return o.trim();
        if (typeof o === 'string' && e.name === 'tolower' && !args.length) return o.toLowerCase();
        if (typeof o === 'string' && e.name === 'toupper' && !args.length) return o.toUpperCase();
        if (o instanceof PsDate && e.name === 'touniversaltime' && !args.length) return o;
        if (o && typeof o === 'object' && !Array.isArray(o) && !(o instanceof PsDate) && (e.name === 'containskey' || e.name === 'contains') && args.length === 1)
          return keyOf(o as Record<string, unknown>, asString(args[0])) !== undefined;
        throw new Error(`다루지 않는 메서드: ${e.name}`);
      }
      case 'cast':
        if (e.type !== 'string') throw new Error(`다루지 않는 형식: ${e.type}`);
        return asString(this.ev(e.e, local));
      case 'is':
        if (e.type !== 'string') throw new Error(`다루지 않는 형식: ${e.type}`);
        return typeof collapse(this.ev(e.l, local)) === 'string';
      case 'not':
        return !truthy(this.ev(e.e, local));
      case 'logic': {
        const l = truthy(this.ev(e.l, local));
        if (e.op === '-and') return l ? truthy(this.ev(e.r, local)) : false;
        return l ? true : truthy(this.ev(e.r, local));
      }
      case 'bin': {
        const l = collapse(this.ev(e.l, local));
        const r = collapse(this.ev(e.r, local));
        switch (e.op) {
          case '+':
            return this.plus(l, r);
          case '-':
            if (l instanceof PsDate && r instanceof PsDate) return { TotalDays: (l.ms - r.ms) / 86400000 };
            if (typeof l === 'number' && typeof r === 'number') return l - r;
            throw new Error('뺄 수 없는 값');
          case '-eq':
          case '-ne':
            // 배열 왼쪽은 맞는(-ne는 다른) 것만 거른 배열(PowerShell처럼, R15C-9)
            if (Array.isArray(l)) return l.filter((x) => eqPs(x, r) === (e.op === '-eq'));
            return eqPs(l, r) === (e.op === '-eq');
          case '-ge':
          case '-gt':
          case '-lt':
          case '-le': {
            if (Array.isArray(l)) throw new Error('배열 비교는 다루지 않음');
            const a = l === null ? 0 : Number(l);
            const b = r === null ? 0 : Number(r);
            return e.op === '-ge' ? a >= b : e.op === '-gt' ? a > b : e.op === '-lt' ? a < b : a <= b;
          }
          case '-match':
          case '-notmatch': {
            const want = e.op === '-match';
            if (Array.isArray(l)) return l.filter((x) => !!netExec(asString(r), asString(x), true) === want);
            return !!netExec(asString(r), asString(l), true) === want;
          }
          case '-contains':
          case '-notcontains': {
            const items = l === null || l === undefined ? [] : Array.isArray(l) ? l : [l];
            const hit = items.some((x) => eqPs(x, r));
            return e.op === '-contains' ? hit : !hit;
          }
          default:
            throw new Error(`모르는 연산자: ${e.op}`);
        }
      }
      default:
        throw new Error(`모르는 식: ${e.k}`);
    }
  }
}

/** runbook 글에서 한 함수(또는 한 줄)부터 다음 표시 줄 앞까지를 잘라 낸다 */
export function psSlice(script: string, from: string, to: string): string {
  const i = script.indexOf(from);
  const j = script.indexOf(to, i + from.length);
  if (i < 0 || j < 0) throw new Error(`runbook에서 찾지 못함: ${i < 0 ? from : to}`);
  return script.slice(i, j);
}
