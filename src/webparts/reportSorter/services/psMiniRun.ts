/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 시험 전용(14회차 g3, R14C-5·R14C-6): 실행기 runbook(PowerShell) 글을 그대로 돌려 보는 작은 해석기.
 * 이 저장소를 돌리는 곳에는 pwsh가 없어, 실행기를 글자 검사가 아니라 실제 흐름으로 확인하려고 둔다. 앱 코드는 이 파일을 불러오지 않는다(시험만).
 *
 * 실행기 글이 쓰는 문법만 다룬다(그 밖은 바로 오류를 던져 잘못 해석한 채 통과하지 않게).
 *
 * 6회차 R6D-2·3·4: '목록 하나를 한 개의 물건으로' 내보내는 것을 Windows PowerShell 5.1과 같게 바로잡았다(전에는 @(함수)를 풀어 주어 겹싸임을 못 잡음).
 *  - 명령(함수·cmdlet)은 물건들을 '내보낸다'(Out). return $목록 은 풀어서, return ,$목록 은 목록 하나를 한 개의 물건으로 내보낸다.
 *    ConvertFrom-Json(5.1)도 JSON 배열을 한 개의 물건으로 내보낸다.
 *  - $x = 명령, (명령), 인수로 넘기기: 0개 = 빈 것, 1개 = 그 물건 그대로, 여럿 = 배열.
 *  - @(명령): 나온 물건을 배열에 담기만 한다. 그래서 return ,$목록 하는 함수를 받으면 [목록] 한 개짜리가 된다.
 *  - @((명령))·@($변수): 식의 값이므로 배열·ArrayList를 한 겹 푼다(풀린 목록 그대로).
 *  - 파이프도 나온 물건을 하나씩 넘긴다(return ,$목록 이면 목록이 통째로 $_ 하나).
 *  - @($null)은 1개($null), 아무것도 안 내보낸 명령을 담은 변수의 @()는 0개.
 * 정적 검사 psWrapped()는 글 전체에서 겹싸이는 자리(@(return ,하는 함수) · 그런 함수 | …)를 모두 찾는다.
 *
 * 그 밖에 PowerShell처럼: 글 비교·-match·-contains는 대소문자를 가리지 않음, 배열 -eq/-ne/-match/-notmatch는 맞는 것만 거른 배열
 * ([regex]::Match는 대소문자를 가림), 함수는 부른 쪽의 변수도 읽음(동적 범위).
 * 15회차 g3(R15C-9): try/catch는 PowerShell 예외(PsError: throw, 시험 가짜가 던진 PsError, 잘못된 정규식·날짜)만 잡는다. 해석기 자체 오류
 * (없는 함수·다루지 않는 메서드·문법)는 catch가 삼키지 않고 시험을 실패시킨다(스텁이 빠졌는데 PS 예외처럼 보여 엉뚱하게 통과하지 않게).
 * .NET 정규식은 JS와 다른 곳을 바꾸거나(\A → ^, \z → 끝, \Z·$ → 끝 또는 마지막 줄바꿈 앞) 다루지 않는다고 오류를 낸다((?i) 같은 안쪽 선택,
 * \G, \p{…}, (?'이름'…), (?#…), 그리고 ASCII가 아닌 숫자가 든 글에 \d, ASCII가 아닌 글에 \w·\b — .NET은 유니코드 숫자·글자로 본다).
 */

type Tok = { t: string; v: string; sp: boolean };

const WORD_OPS = ['-not', '-and', '-or', '-eq', '-ne', '-ge', '-gt', '-lt', '-le', '-match', '-notmatch', '-contains', '-notcontains', '-is', '-replace', '-ceq', '-cne'];

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  let sp = true;
  const ends = (): boolean => {
    const p = out[out.length - 1];
    if (!p) return false;
    if (p.t === 'word') return out.length > 1 && out[out.length - 2].t === '::';
    return p.t === 'var' || p.t === ')' || p.t === ']' || p.t === 'member' || p.t === 'str';
  };
  while (i < src.length) {
    const c = src[i];
    if (c === ' ' || c === '\t' || c === '\r') {
      i++;
      sp = true;
      continue;
    }
    if (c === '<' && src[i + 1] === '#') {
      const e = src.indexOf('#>', i);
      if (e < 0) throw new Error('끝나지 않은 설명');
      i = e + 2;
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
    const last = out[out.length - 1];
    if (last && last.t === 'word' && last.v.toLowerCase() === 'new-object') {
      // New-Object 형식 이름(System.Collections.ArrayList · byte[])
      const m = /^[A-Za-z0-9_.]+(?:\[\])?/.exec(src.slice(i));
      if (!m) throw new Error('New-Object 뒤에 형식 이름이 없음');
      push('bare', m[0], m[0].length);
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
    if (c === '"') {
      const e = src.indexOf('"', i + 1);
      const s = src.slice(i + 1, e);
      // 안에 변수·역따옴표·겹따옴표가 든 글은 다루지 않음
      if (e < 0 || /[$`]/.test(s) || src[e + 1] === '"') throw new Error('변수가 든 큰따옴표 글은 다루지 않음');
      push('str', s, e + 1 - i);
      continue;
    }
    if (c === '$') {
      const m = /^\$(script:|env:)?([A-Za-z_][A-Za-z0-9_]*)/.exec(src.slice(i));
      if (!m) throw new Error(`알 수 없는 변수: ${src.slice(i, i + 10)}`);
      push('var', (m[1] || '') + m[2], m[0].length);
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
    if (c === '@') {
      const m = /^@([A-Za-z]\w*)/.exec(src.slice(i));
      if (!m) throw new Error('알 수 없는 @');
      push('splat', m[1], m[0].length);
      continue;
    }
    if (c === ':' && src[i + 1] === ':') {
      push('::', '::', 2);
      continue;
    }
    if ((c === '+' || c === '-') && src[i + 1] === c) {
      push(c + c, c + c, 2);
      continue;
    }
    if (c === '+' && src[i + 1] === '=') {
      push('+=', '+=', 2);
      continue;
    }
    if (c === '-') {
      const m = /^-[A-Za-z][A-Za-z0-9]*/.exec(src.slice(i));
      if (m && WORD_OPS.indexOf(m[0].toLowerCase()) >= 0) {
        push('op', m[0].toLowerCase(), m[0].length);
        continue;
      }
      if (m) {
        // cmdlet의 이름 붙은 인수(-First 1, -Confirm:$false). 모르는 연산자면 식 자리에서 오류가 난다
        const colon = src[i + m[0].length] === ':' ? 1 : 0;
        push('param', m[0].slice(1).toLowerCase(), m[0].length + colon);
        continue;
      }
      push('-', '-', 1);
      continue;
    }
    if (c === '.' && !sp && ends() && src[i + 1] === "'") {
      // .'@odata.id' 처럼 글로 쓴 속성 이름
      const e = src.indexOf("'", i + 2);
      if (e < 0) throw new Error('끝나지 않은 속성 이름');
      push('member', src.slice(i + 2, e), e + 1 - i);
      continue;
    }
    if (c === '.' && !sp && ends() && (src[i + 1] === '$' || src[i + 1] === '(')) {
      // .$k · .($k.key) 처럼 값으로 고르는 속성(뒤는 따로 읽음)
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
      const m = /^\[([A-Za-z0-9.]+(?:\[\])?)\]/.exec(src.slice(i));
      if (!m) throw new Error('잘못된 형식');
      push('type', m[1].toLowerCase(), m[0].length);
      continue;
    }
    if ('(){}],;=+|&*/%'.indexOf(c) >= 0) {
      push(c, c, 1);
      continue;
    }
    if (/[0-9]/.test(c)) {
      const m = /^(?:0x[0-9A-Fa-f]+|[0-9]+(?:\.[0-9]+)?)/.exec(src.slice(i))!;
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

const KEYWORDS = ['if', 'try', 'foreach', 'for', 'while', 'switch', 'return', 'function', 'throw', 'break', 'continue', 'param', 'do', 'trap', 'filter', 'begin', 'process', 'end'];
/** 값을 받지 않는 이름 붙은 인수 */
const SWITCHES = ['compress', 'descending', 'usebasicparsing', 'minimum', 'maximum'];

class Parser {
  private p = 0;
  /** 메서드 인수 안이면 쉼표는 인수를 나누는 것(배열이 아님) */
  private argList = false;
  public constructor(private toks: Tok[]) {}
  private peek(k = 0): Tok {
    return this.toks[Math.min(this.p + k, this.toks.length - 1)];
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
  /** 괄호·블록 안에서는 쉼표가 다시 배열 */
  private inside<T>(argList: boolean, f: () => T): T {
    const was = this.argList;
    this.argList = argList;
    const r = f();
    this.argList = was;
    return r;
  }
  public program(): Node[] {
    return this.statements('eof');
  }
  private statements(end: string): Node[] {
    return this.inside(false, () => {
      const out: Node[] = [];
      this.skipNl();
      while (this.peek().t !== end) {
        out.push(this.statement());
        const t = this.peek().t;
        if (t !== end && t !== 'nl' && t !== ';') {
          // 블록으로 끝난 문장(if·foreach·function …) 뒤에는 바로 다음 문장이 올 수 있다
          if (this.toks[this.p - 1].t !== '}') throw new Error(`문장이 끝나지 않음: '${this.peek().v}' (${t})`);
        }
        this.skipNl();
      }
      return out;
    });
  }
  private block(): Node[] {
    this.skipNl();
    this.eat('{');
    const out = this.statements('}');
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
  private params(): { name: string; type?: string }[] {
    const params: { name: string; type?: string }[] = [];
    this.eat('(');
    while (this.peek().t !== ')') {
      let type: string | undefined;
      if (this.peek().t === 'type') type = this.next().v;
      params.push({ name: this.eat('var').v, type });
      if (this.peek().t === ',') this.next();
    }
    this.eat(')');
    return params;
  }
  private cond(): Node {
    this.eat('(');
    const c = this.inside(false, () => this.pipeline());
    this.eat(')');
    return c;
  }
  private statement(): Node {
    const w = this.peek().t === 'word' ? this.peek().v.toLowerCase() : '';
    if (w === 'function') {
      this.next();
      const name = this.eat('word').v;
      const params = this.params();
      return { k: 'func', name: name.toLowerCase(), params, body: this.block() };
    }
    if (w === 'if') {
      this.next();
      const arms: { cond: Node; body: Node[] }[] = [];
      const c = this.cond();
      arms.push({ cond: c, body: this.block() });
      let other: Node[] | undefined;
      for (;;) {
        if (this.lookWord('elseif')) {
          this.next();
          const c2 = this.cond();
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
    if (w === 'try') {
      this.next();
      const body = this.block();
      let handler: Node[] | undefined;
      let last: Node[] | undefined;
      if (this.lookWord('catch')) {
        this.next();
        handler = this.block();
      }
      if (this.lookWord('finally')) {
        this.next();
        last = this.block();
      }
      if (!handler && !last) throw new Error('try 뒤 catch 없음');
      return { k: 'try', body, handler, last };
    }
    if (w === 'foreach') {
      this.next();
      this.eat('(');
      const v = this.eat('var').v;
      if (!this.isWord('in')) throw new Error('foreach in 없음');
      this.next();
      const list = this.inside(false, () => this.pipeline());
      this.eat(')');
      return { k: 'foreach', v, list, body: this.block() };
    }
    if (w === 'for') {
      this.next();
      this.eat('(');
      const init = this.statement();
      this.eat(';');
      const cond = this.pipeline();
      this.eat(';');
      const step = this.statement();
      this.eat(')');
      return { k: 'for', init, cond, step, body: this.block() };
    }
    if (w === 'while') {
      this.next();
      const cond = this.cond();
      return { k: 'while', cond, body: this.block() };
    }
    if (w === 'switch') {
      this.next();
      const on = this.cond();
      const arms: { key: string; body: Node[] }[] = [];
      this.skipNl();
      this.eat('{');
      this.skipNl();
      while (this.peek().t !== '}') {
        arms.push({ key: this.eat('str').v, body: this.block() });
        this.skipNl();
      }
      this.eat('}');
      return { k: 'switch', on, arms };
    }
    if (w === 'break' || w === 'continue') {
      this.next();
      return { k: w };
    }
    if (w === 'return' || w === 'throw') {
      this.next();
      const t = this.peek().t;
      if (t === 'nl' || t === ';' || t === '}' || t === 'eof') return { k: w };
      return { k: w, e: this.pipeline() };
    }
    if (this.peek().t === 'var') {
      const save = this.p;
      const target = this.postfix();
      const op = this.peek().t;
      if (op === '=' || op === '+=') {
        this.next();
        return { k: 'assign', target, op, e: this.pipeline() };
      }
      if (op === '++' || op === '--') {
        this.next();
        return { k: 'assign', target, op: '+=', e: { k: 'lit', v: op === '++' ? 1 : -1 } };
      }
      this.p = save;
    }
    return { k: 'emit', e: this.pipeline() };
  }
  /** 명령 | 명령 …, 또는 식 */
  private pipeline(): Node {
    const first = this.element();
    if (this.peek().t !== '|') return first;
    const rest: Node[] = [];
    while (this.peek().t === '|') {
      this.next();
      while (this.peek().t === 'nl') this.next();
      const c = this.element();
      if (c.k !== 'call') throw new Error('파이프 뒤에는 명령만');
      rest.push(c);
    }
    return { k: 'pipe', first, rest };
  }
  private element(): Node {
    const x = this.peek();
    if (x.t === '&') {
      this.next();
      const target = this.postfix();
      return { k: 'amp', target, ...this.args() };
    }
    if (x.t === 'word') {
      if (KEYWORDS.indexOf(x.v.toLowerCase()) >= 0) throw new Error(`여기에는 '${x.v}'를 쓸 수 없음`);
      this.next();
      return { k: 'call', name: x.v.toLowerCase(), ...this.args() };
    }
    return this.expr();
  }
  /** 명령 인수: 빈칸으로 나누고, 쉼표는 배열 하나 */
  private args(): { args: Node[]; named: { name: string; e?: Node }[] } {
    const args: Node[] = [];
    const named: { name: string; e?: Node }[] = [];
    const stop = (): boolean => ['nl', ';', '}', ')', 'eof', 'op', '|', ','].indexOf(this.peek().t) >= 0;
    const one = (): Node => {
      const x = this.peek();
      if (x.t === 'word' || x.t === 'bare') return { k: 'lit', v: this.next().v };
      // 명령 인수 자리의 [형식]은 바꾸기가 아니라 글이 된다(괄호가 필요)
      if (x.t === 'type') throw new Error(`명령 인수의 [${x.v}]는 괄호로 싸야 함`);
      if (x.t === 'splat') return { k: 'splat', v: this.next().v };
      const list = [this.postfix()];
      while (this.peek().t === ',') {
        this.next();
        list.push(this.postfix());
      }
      return list.length === 1 ? list[0] : { k: 'list', items: list };
    };
    while (!stop()) {
      if (this.peek().t === 'param') {
        const name = this.next().v;
        if (stop() || this.peek().t === 'param' || SWITCHES.indexOf(name) >= 0) named.push({ name });
        else named.push({ name, e: one() });
      } else args.push(one());
    }
    return { args, named };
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
    let l = this.mul();
    while (this.peek().t === '+' || this.peek().t === '-') {
      const op = this.next().t;
      l = { k: 'bin', op, l, r: this.mul() };
    }
    return l;
  }
  private mul(): Node {
    let l = this.unary();
    while (this.peek().t === '*' || this.peek().t === '/' || this.peek().t === '%') {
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
    if (x.t === '-') {
      this.next();
      return { k: 'neg', e: this.unary() };
    }
    if (x.t === ',') {
      // 한 개짜리 배열(return ,$list: 겉 배열만 풀려 목록이 한 개의 물건으로 나감)
      this.next();
      return { k: 'wrap', e: this.cast() };
    }
    const first = this.cast();
    if (this.argList || this.peek().t !== ',') return first;
    const items = [first];
    while (this.peek().t === ',') {
      this.next();
      while (this.peek().t === 'nl') this.next();
      items.push(this.cast());
    }
    return { k: 'list', items };
  }
  /** [형식]값 은 쉼표보다 먼저 묶인다 */
  private cast(): Node {
    const x = this.peek();
    if (x.t === 'type' && this.peek(1).t !== '::') {
      this.next();
      return { k: 'cast', type: x.v, e: this.cast() };
    }
    return this.postfix();
  }
  private callArgs(): Node[] {
    this.eat('(');
    const args = this.inside(true, () => {
      const r: Node[] = [];
      while (this.peek().t !== ')') {
        r.push(this.expr());
        if (this.peek().t === ',') this.next();
        else if (this.peek().t !== ')') throw new Error(`인수가 이상함: '${this.peek().v}'`);
      }
      return r;
    });
    this.eat(')');
    return args;
  }
  private postfix(): Node {
    let e = this.primary();
    for (;;) {
      const x = this.peek();
      if (x.t === 'member') {
        this.next();
        if (this.peek().t === '(' && !this.peek().sp) e = { k: 'method', o: e, name: x.v.toLowerCase(), args: this.callArgs() };
        else e = { k: 'member', o: e, name: x.v };
        continue;
      }
      if (x.t === 'dyn') {
        this.next();
        e = { k: 'member', o: e, name: '', dyn: this.primary() };
        continue;
      }
      if (x.t === '[') {
        this.next();
        const i = this.inside(false, () => this.expr());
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
      const e = this.inside(false, () => this.pipeline());
      this.eat(')');
      return { k: 'paren', e };
    }
    if (x.t === 'type' && this.peek().t === '::') {
      // [regex]::Match(…) · [DateTime]::UtcNow
      this.next();
      const name = this.eat('word').v.toLowerCase();
      if (this.peek().t === '(' && !this.peek().sp) return { k: 'static', type: x.v, name, args: this.callArgs() };
      return { k: 'static', type: x.v, name };
    }
    if (x.t === '@{') {
      const pairs: { key: string | number; e: Node }[] = [];
      this.inside(false, () => {
        this.skipNl();
        while (this.peek().t !== '}') {
          const kt = this.next();
          if (kt.t !== 'word' && kt.t !== 'str' && kt.t !== 'num') throw new Error(`표 이름이 와야 함, 받은 것: '${kt.v}'`);
          this.eat('=');
          pairs.push({ key: kt.t === 'num' ? Number(kt.v) : kt.v, e: this.pipeline() });
          this.skipNl();
        }
      });
      this.eat('}');
      return { k: 'hash', pairs };
    }
    if (x.t === '@(') {
      const body = this.statements(')');
      this.eat(')');
      return { k: 'array', body };
    }
    if (x.t === '{') {
      let params: { name: string; type?: string }[] = [];
      while (this.peek().t === 'nl') this.next();
      if (this.isWord('param')) {
        this.next();
        params = this.params();
      }
      const body = this.statements('}');
      this.eat('}');
      return { k: 'sb', params, body };
    }
    throw new Error(`식이 와야 함, 받은 것: '${x.v}' (${x.t})`);
  }
}

/** 명령이 내보낸 물건들(0개 이상). 식의 값과 나눈다 */
class Out {
  public constructor(public items: unknown[]) {}
}
class ReturnSignal {
  public constructor(public items: unknown[]) {}
}
class LoopSignal {
  public constructor(public kind: 'break' | 'continue') {}
}
/** PowerShell이 던지는 오류(throw·잘못된 값). 시험 가짜 함수도 이것을 던지면 catch로 간다. 시험 해석기 자체의 오류(Error)와 나눈다 */
export class PsError extends Error {
  public readonly isPsError: boolean = true;
  public constructor(message?: string) {
    super(message);
    // ES5로 빌드하면 Error를 이어받은 클래스의 instanceof가 깨지므로 프로토타입을 다시 잇는다(heft 빌드·jest, R15C-8)
    Object.setPrototypeOf(this, PsError.prototype);
  }
}

/** System.Collections.ArrayList(담긴 것이 그대로 바뀜) */
class PsList {
  public items: unknown[] = [];
}
class PsChar {
  public constructor(public readonly code: number) {}
}
/** [DateTime] 값(밀리초) */
class PsDate {
  public constructor(public readonly ms: number) {}
}
class PsBytes {
  public constructor(public readonly bin: string) {}
}
class PsUri {
  public constructor(public readonly s: string) {}
}
class PsBlock {
  public constructor(public readonly node: Node) {}
}
class PsRef {
  public constructor(public readonly set: (v: unknown) => void) {}
}
class PsOpaque {
  public constructor(public readonly name: string) {}
}

/** 이 해석기의 @{ }로 만든 표: 소문자 열쇠 → 처음 넣은 열쇠 값(숫자·글을 나눠 봄) */
const HASH: WeakMap<object, { [k: string]: unknown }> = new WeakMap();
/** ConvertFrom-Json으로 만든 물건(PSCustomObject): 없는 속성에 쓰기·표 메서드가 안 됨 */
const JSON_OBJ: WeakSet<object> = new WeakSet();

/** Graph 응답처럼 JSON에서 온 물건으로 표시(깊은 복사). 시험의 가짜가 돌려줄 때 쓴다 */
export function psJson(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(psJson);
  if (!v || typeof v !== 'object') return v === undefined ? null : v;
  const o: Record<string, unknown> = {};
  Object.keys(v as object).forEach((k) => (o[k] = psJson((v as Record<string, unknown>)[k])));
  JSON_OBJ.add(o);
  return o;
}

const isObj = (v: unknown): v is Record<string, unknown> =>
  !!v &&
  typeof v === 'object' &&
  !Array.isArray(v) &&
  !(v instanceof PsList || v instanceof PsDate || v instanceof PsChar || v instanceof PsBytes || v instanceof PsUri || v instanceof PsBlock || v instanceof PsRef || v instanceof PsOpaque || v instanceof Out);

/** 배열·ArrayList면 담긴 것, 아니면 undefined(글·표·물건은 풀리지 않음) */
const listOf = (v: unknown): unknown[] | undefined => (Array.isArray(v) ? v : v instanceof PsList ? v.items : undefined);

/** 명령이 내보낸 것을 값 하나로: 0개 = $null, 1개 = 그 물건 그대로, 여럿 = 배열 */
const collapse = (v: unknown): unknown => {
  if (v instanceof Out) return v.items.length === 0 ? null : v.items.length === 1 ? v.items[0] : v.items.slice();
  return v;
};
export function truthy(v0: unknown): boolean {
  const v = collapse(v0);
  if (v === null || v === undefined) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'string') return v.length > 0;
  const l = listOf(v);
  if (l) {
    if (l.length !== 1) return l.length > 1;
    // 한 개짜리는 그 하나로 본다. 그 하나가 또 목록이면 비었는지만 본다
    const inner = listOf(l[0]);
    return inner ? inner.length > 0 : truthy(l[0]);
  }
  return true;
}
const asString = (v0: unknown): string => {
  const v = collapse(v0);
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'True' : 'False';
  if (v instanceof PsChar) return String.fromCharCode(v.code);
  if (v instanceof PsUri) return v.s;
  const l = listOf(v);
  if (l) return l.map(asString).join(' ');
  if (typeof v === 'object') {
    if (!isObj(v)) throw new Error('글로 바꾸는 것을 다루지 않는 값');
    if (HASH.has(v)) return 'System.Collections.Hashtable';
    return `@{${Object.keys(v)
      .map((k) => `${k}=${asString(v[k])}`)
      .join('; ')}}`;
  }
  return String(v);
};
const asNumber = (v0: unknown): number => {
  const v = collapse(v0);
  if (v === null || v === undefined) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v instanceof PsChar) return v.code;
  if (v instanceof PsDate) return v.ms;
  const s = typeof v === 'string' ? v.trim() : 'x';
  const n = s === '' ? 0 : Number(s);
  if (isNaN(n)) throw new PsError(`Cannot convert value "${asString(v)}" to type "System.Double"`);
  return n;
};
const eqPs = (a: unknown, b: unknown): boolean => {
  if (a === null || a === undefined || b === null || b === undefined) return (a === null || a === undefined) && (b === null || b === undefined);
  if (typeof a === 'string' || a instanceof PsChar) return asString(a).toLowerCase() === asString(b).toLowerCase();
  if (typeof a === 'number') return a === Number(typeof b === 'object' ? NaN : b);
  if (typeof a === 'boolean') return a === truthy(b);
  if (a instanceof PsDate) return b instanceof PsDate && a.ms === b.ms;
  return a === b;
};
const keyOf = (o: Record<string, unknown>, name: string): string | undefined => {
  if (Object.prototype.hasOwnProperty.call(o, name)) return name;
  const n = name.toLowerCase();
  return Object.keys(o).filter((k) => k.toLowerCase() === n)[0];
};
/** 표에서 열쇠 찾기. 넣을 때와 찾을 때의 형식(숫자·글)이 다르면 진짜 PowerShell은 못 찾으므로 시험을 실패시킨다 */
const hashKey = (o: Record<string, unknown>, key: unknown): string | undefined => {
  if (key === null || key === undefined) throw new PsError('Index operation failed; the array index evaluated to null.');
  const k = keyOf(o, asString(key));
  const keys = HASH.get(o);
  if (k !== undefined && keys && (typeof keys[k.toLowerCase()] === 'number') !== (typeof key === 'number')) throw new Error(`표 열쇠의 형식이 다름(숫자·글): ${k}`);
  return k;
};
const hashSet = (o: Record<string, unknown>, key: unknown, v: unknown): void => {
  const at = hashKey(o, key);
  const k = at === undefined ? asString(key) : at;
  o[k] = v;
  const keys = HASH.get(o);
  if (keys && at === undefined) keys[k.toLowerCase()] = key;
};
const newHash = (): Record<string, unknown> => {
  const o: Record<string, unknown> = {};
  HASH.set(o, {});
  return o;
};
const memberOf = (o: unknown, name: string): unknown => {
  const n = name.toLowerCase();
  if (o === null || o === undefined) return n === 'count' ? 0 : null;
  const l = listOf(o);
  if (l) {
    if (n === 'count' || n === 'length') return l.length;
    // 목록의 .이름은 하나하나의 .이름을 모은 것
    const r: unknown[] = [];
    l.forEach((x) => {
      const v = memberOf(x, name);
      if (v !== null && v !== undefined) (listOf(v) || [v]).forEach((y) => r.push(y));
    });
    return r.length === 0 ? null : r.length === 1 ? r[0] : r;
  }
  if (typeof o === 'string') return n === 'length' ? o.length : n === 'count' ? 1 : null;
  if (o instanceof PsDate) {
    const d = new Date(o.ms);
    if (n === 'year') return d.getUTCFullYear();
    if (n === 'month') return d.getUTCMonth() + 1;
    if (n === 'day') return d.getUTCDate();
    throw new Error(`다루지 않는 날짜 속성: ${name}`);
  }
  if (isObj(o)) {
    const k = keyOf(o, name);
    if (k !== undefined) return o[k] === undefined ? null : o[k];
    const keys = HASH.get(o);
    if (keys) {
      if (n === 'count') return Object.keys(o).length;
      if (n === 'keys') return Object.keys(o).map((x) => keys[x.toLowerCase()]);
      if (n === 'values') return Object.keys(o).map((x) => o[x]);
      if (n === 'psobject') throw new Error('표의 PSObject.Properties는 열쇠가 아님');
      return null;
    }
    if (n === 'psobject')
      return {
        Properties: Object.keys(o).map((x) => {
          const prop = { Name: x };
          Object.defineProperty(prop, 'Value', { enumerable: true, get: () => o[x], set: (v: unknown) => (o[x] = v) });
          return prop;
        })
      };
    if (n === 'count') return 1;
    return null;
  }
  return n === 'count' ? 1 : null;
};

/**
 * .NET 정규식 글을 JS 정규식 글로(R15C-9). 뜻이 같은 것만 바꾸고, 다르게 도는 것은 다루지 않는다고 오류를 낸다(PsError 아님: catch가 삼키지 않음).
 * unicodeClass: \w·\b(와 대문자)를 썼는지 — ASCII가 아닌 글에 쓰면 .NET(유니코드)과 JS(ASCII)가 달라 그때 오류.
 * digitClass: \d(와 대문자)를 썼는지 — ASCII가 아닌 숫자가 든 글에 쓰면 오류(한글처럼 숫자가 아닌 글자는 둘이 같음)
 */
export function netRegexSource(src: string): { source: string; unicodeClass: boolean; digitClass: boolean } {
  let out = '';
  let unicodeClass = false;
  let digitClass = false;
  let inClass = false;
  for (let i = 0; i < src.length; i++) {
    const c = src[i];
    if (c === '\\') {
      const n = src[i + 1];
      if (n === undefined) return { source: src, unicodeClass, digitClass }; // 끝의 \ 는 JS도 오류(잘못된 정규식)
      if ('wWbB'.indexOf(n) >= 0) unicodeClass = true;
      if ('dD'.indexOf(n) >= 0) digitClass = true;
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
  return { source: out, unicodeClass, digitClass };
}

/** .NET 정규식을 JS 정규식으로(ignoreCase: -match는 true, [regex]::Match는 false) */
function netRegex(pattern: string, subject: string, ignoreCase: boolean, all: boolean): RegExp {
  const t = netRegexSource(pattern);
  // eslint-disable-next-line no-control-regex
  const other = subject.replace(/[\x00-\x7f]/g, '');
  if (other && t.unicodeClass) throw new Error('다루지 않음: ASCII가 아닌 글에 \\w·\\b(.NET은 유니코드로 봄)');
  if (other && t.digitClass && new RegExp('\\p{Nd}', 'u').test(other)) throw new Error('다루지 않음: ASCII가 아닌 글(숫자)에 \\d(.NET은 유니코드로 봄)');
  try {
    // eslint-disable-next-line @rushstack/security/no-unsafe-regexp -- 시험이 runbook 글의 모양을 그대로 돌린다
    return new RegExp(t.source, (ignoreCase ? 'i' : '') + (all ? 'g' : ''));
  } catch {
    throw new PsError(`잘못된 정규식: ${pattern}`);
  }
}
const netExec = (pattern: string, subject: string, ignoreCase: boolean): RegExpExecArray | undefined => netRegex(pattern, subject, ignoreCase, false).exec(subject) || undefined;
/** 맞는 곳 모두 */
function netAll(pattern: string, subject: string, ignoreCase: boolean): RegExpExecArray[] {
  const re = netRegex(pattern, subject, ignoreCase, true);
  const out: RegExpExecArray[] = [];
  for (let m = re.exec(subject); m; m = re.exec(subject)) {
    out.push(m);
    if (!m[0]) re.lastIndex++;
  }
  return out;
}

export type PsStub = (...args: unknown[]) => unknown;

type Scope = Record<string, unknown> | undefined;

const pad = (n: number, w: number): string => {
  let s = String(Math.abs(n));
  while (s.length < w) s = `0${s}`;
  return (n < 0 ? '-' : '') + s;
};
const dateText = (ms: number, fmt: string): string => {
  const d = new Date(ms);
  return fmt.replace(/yyyy|MM|dd|HH|mm|ss|[A-Za-z]/g, (m) => {
    if (m === 'yyyy') return pad(d.getUTCFullYear(), 4);
    if (m === 'MM') return pad(d.getUTCMonth() + 1, 2);
    if (m === 'dd') return pad(d.getUTCDate(), 2);
    if (m === 'HH') return pad(d.getUTCHours(), 2);
    if (m === 'mm') return pad(d.getUTCMinutes(), 2);
    if (m === 'ss') return pad(d.getUTCSeconds(), 2);
    if (m === 'T' || m === 'Z') return m;
    throw new Error(`다루지 않는 날짜 모양: ${fmt}`);
  });
};
const parseDate = (t: string): PsDate => {
  const ms = t ? Date.parse(t) : NaN;
  if (isNaN(ms)) throw new PsError(`String was not recognized as a valid DateTime: ${t}`);
  return new PsDate(ms);
};

/** ConvertTo-Json -Depth n: n겹보다 깊은 것은 글로 뭉개진다(5.1) */
function toJson(v0: unknown, max: number, d: number = 0): string {
  const v = collapse(v0);
  if (v === null || v === undefined) return 'null';
  if (typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean') return JSON.stringify(v);
  if (v instanceof PsChar) return JSON.stringify(asString(v));
  if (d > max) return JSON.stringify(asString(v));
  const l = listOf(v);
  if (l) return `[${l.map((x) => toJson(x, max, d + 1)).join(',')}]`;
  if (!isObj(v)) throw new Error('JSON으로 바꾸는 것을 다루지 않는 값');
  return `{${Object.keys(v)
    .map((k) => `${JSON.stringify(k)}:${toJson(v[k], max, d + 1)}`)
    .join(',')}}`;
}

/** 해석기 하나(전역 변수·함수). 함수 본문은 runbook 글에서, 바깥 함수(G·Read-JsonFile 등)는 시험이 가짜로 넣는다 */
export class PsMini {
  public readonly globals: Record<string, unknown> = {};
  /** $env:이름 */
  public readonly env: Record<string, string> = {};
  private funcs: Record<string, Node> = {};
  private stubs: Record<string, PsStub> = {};
  private caught: PsError[] = [];
  /** 가짜 함수가 불린 기록(이름 소문자) */
  public readonly calls: { name: string; args: unknown[] }[] = [];

  public load(src: string): this {
    this.exec(new Parser(tokenize(src)).program(), undefined);
    return this;
  }
  /** 가짜가 배열을 돌려주면 return ,$배열 처럼 '배열 하나를 한 개의 물건으로' 내보낸다. undefined면 아무것도 내보내지 않음 */
  public stub(name: string, f: PsStub): this {
    this.stubs[name.toLowerCase()] = f;
    return this;
  }
  public set(name: string, v: unknown): this {
    this.globals[name.replace(/^script:/i, '').toLowerCase()] = v;
    return this;
  }
  public get(name: string): unknown {
    return collapse(this.globals[name.replace(/^script:/i, '').toLowerCase()]);
  }
  /** 함수를 불러 결과($x = 함수 처럼 변수에 받은 것)를 돌려준다. ArrayList는 배열로 */
  public call(name: string, ...args: unknown[]): unknown {
    const v = collapse(this.invoke(name.toLowerCase(), args, [], undefined));
    return v instanceof PsList ? v.items : v;
  }

  private invoke(name: string, args: unknown[], named: { name: string; v: unknown }[], from: Scope, input?: unknown[]): Out {
    const stub = this.stubs[name];
    if (stub) {
      const extra: Record<string, unknown> = {};
      named.forEach((n) => (extra[n.name] = n.v));
      const all = named.length ? args.concat([extra]) : args;
      this.calls.push({ name, args: all });
      const v = stub(...all);
      return new Out(v === undefined ? [] : [v]);
    }
    const f = this.funcs[name];
    if (!f) return this.cmdlet(name, args, named, from, input);
    if (input) throw new Error(`파이프로 받는 함수는 다루지 않음: ${name}`);
    if (named.length || args.length > f.params.length) throw new Error(`인수가 함수와 다름: ${name}`);
    return this.runBody(f, args, from);
  }

  /** 함수·스크립트 블록(& $x)을 새 범위에서 돌린다. 부른 쪽 변수는 읽을 수 있고(동적 범위), 쓰면 자기 것이 된다 */
  private runBody(f: Node, args: unknown[], from: Scope): Out {
    const local = Object.create(from || null) as Record<string, unknown>;
    f.params.forEach((p: { name: string; type?: string }, i: number) => {
      const a = args[i] === undefined ? null : args[i];
      local[p.name.toLowerCase()] = p.type ? this.castTo(p.type, a) : a;
    });
    const out: unknown[] = [];
    try {
      this.exec(f.body, local, out);
    } catch (e) {
      if (e instanceof ReturnSignal) return new Out(out.concat(e.items));
      if (e instanceof LoopSignal) throw new Error('반복 밖의 break/continue');
      throw e;
    }
    return new Out(out);
  }

  /** Where-Object·ForEach-Object 블록: 지금 범위에서 $_ 하나로 */
  private withItem(b: unknown, item: unknown, local: Scope): Out {
    if (!(b instanceof PsBlock)) throw new Error('스크립트 블록이 와야 함');
    const had = this.getVar('_', local);
    this.setVar('_', item, local);
    const out: unknown[] = [];
    try {
      this.exec(b.node.body, local, out);
    } catch (e) {
      if (e instanceof LoopSignal) throw new Error('파이프 블록 안의 break/continue');
      if (!(e instanceof ReturnSignal)) throw e;
      e.items.forEach((x) => out.push(x));
    }
    this.setVar('_', had, local);
    return new Out(out);
  }

  private cmdlet(name: string, args: unknown[], named: { name: string; v: unknown }[], local: Scope, input?: unknown[]): Out {
    const opt = (n: string): unknown => {
      const x = named.filter((y) => y.name === n)[0];
      return x ? (x.v === undefined ? true : x.v) : undefined;
    };
    const only = (...names: string[]): void => {
      named.forEach((n) => {
        if (names.indexOf(n.name) < 0) throw new Error(`다루지 않는 인수: ${name} -${n.name}`);
      });
    };
    const items = input || [];
    switch (name) {
      case 'where-object':
        only();
        return new Out(items.filter((x) => truthy(this.withItem(args[0], x, local))));
      case 'foreach-object': {
        only();
        const out: unknown[] = [];
        items.forEach((x) => this.withItem(args[0], x, local).items.forEach((y) => out.push(y)));
        return new Out(out);
      }
      case 'select-object':
        only('first');
        return new Out(items.slice(0, asNumber(opt('first'))));
      case 'sort-object': {
        only('property', 'culture');
        const p = opt('property');
        const specs = (p === undefined ? [undefined] : listOf(p) || [p]).map((s) => {
          const h = s as Record<string, unknown> | undefined;
          return { by: h && h.Expression, desc: !!h && truthy(h.Descending) };
        });
        const rows = items.map((x, i) => ({ x, i, keys: specs.map((s) => (s.by ? collapse(this.withItem(s.by, x, local)) : x)) }));
        rows.sort((a, b) => {
          for (let i = 0; i < specs.length; i++) {
            const c = this.compare(a.keys[i], b.keys[i]);
            if (c) return specs[i].desc ? -c : c;
          }
          return a.i - b.i;
        });
        return new Out(rows.map((r) => r.x));
      }
      case 'measure-object': {
        only('minimum', 'maximum');
        const n = items.map(asNumber);
        return new Out([{ Count: n.length, Minimum: n.length ? Math.min(...n) : null, Maximum: n.length ? Math.max(...n) : null }]);
      }
      case 'convertfrom-json': {
        only('inputobject');
        let v: unknown;
        try {
          v = JSON.parse(asString(opt('inputobject')));
        } catch {
          throw new PsError('Invalid JSON primitive');
        }
        // 5.1: 배열도 한 개의 물건으로 내보낸다(풀리지 않음)
        return new Out([psJson(v)]);
      }
      case 'convertto-json':
        only('depth', 'compress');
        return new Out([toJson(new Out(items), opt('depth') === undefined ? 2 : asNumber(opt('depth')))]);
      case 'new-object': {
        const t = asString(args[0]).toLowerCase();
        if (/(^|\.)arraylist$/.test(t)) return new Out([new PsList()]);
        if (t === 'byte[]') {
          const z: number[] = [];
          for (let i = 0; i < asNumber(args[1]); i++) z.push(0);
          return new Out([z]);
        }
        return new Out([new PsOpaque(t)]);
      }
      case 'write-output':
        only();
        return new Out(this.emitItems(args[0]));
      case 'out-null':
      case 'start-sleep':
        return new Out([]);
      default:
        throw new Error(`없는 함수: ${name}`);
    }
  }

  private exec(body: Node[], local: Scope, out: unknown[] = []): void {
    for (const s of body) this.stmt(s, local, out);
  }

  private setVar(name: string, v: unknown, local: Scope): void {
    if (/^env:/i.test(name)) throw new Error('$env: 쓰기는 다루지 않음');
    if (/^script:/i.test(name) || !local) this.globals[name.replace(/^script:/i, '').toLowerCase()] = v;
    else local[name.toLowerCase()] = v;
  }
  private getVar(name: string, local: Scope): unknown {
    if (/^env:/i.test(name)) {
      const e = this.env[name.slice(4)];
      return e === undefined ? null : e;
    }
    const n = name.replace(/^script:/i, '').toLowerCase();
    if (!/^script:/i.test(name) && local && n in local) return local[n];
    return Object.prototype.hasOwnProperty.call(this.globals, n) ? this.globals[n] : null;
  }

  /** 대상(변수·속성·색인)에 쓰기 */
  private assign(t: Node, v: unknown, local: Scope): void {
    if (t.k === 'var') {
      this.setVar(t.v, v, local);
      return;
    }
    const val = collapse(v);
    if (t.k !== 'member' && t.k !== 'index') throw new Error('쓸 수 없는 자리');
    const o = collapse(this.ev(t.o, local));
    if (t.k === 'member') {
      if (o === null || o === undefined) throw new PsError('The property cannot be found on this object.');
      if (!isObj(o)) throw new Error('속성에 쓸 수 없음');
      const name = this.memberName(t, local);
      const at = keyOf(o, name);
      if (at === undefined && JSON_OBJ.has(o)) throw new PsError(`The property '${name}' cannot be found on this object.`);
      if (HASH.has(o)) hashSet(o, name, val);
      else o[at || name] = val;
      return;
    }
    const i = collapse(this.ev(t.i, local));
    const l = listOf(o);
    if (l) {
      const n = asNumber(i);
      if (n < 0 || n >= l.length) throw new PsError('Index was outside the bounds of the array.');
      l[n] = val;
      return;
    }
    if (!isObj(o)) throw new Error('색인에 쓸 수 없음');
    hashSet(o, i, val);
  }

  /** 반복 몸 한 번. break면 true */
  private loopOnce(body: Node[], local: Scope, out: unknown[]): boolean {
    try {
      this.exec(body, local, out);
    } catch (e) {
      if (!(e instanceof LoopSignal)) throw e;
      return e.kind === 'break';
    }
    return false;
  }

  private stmt(s: Node, local: Scope, out: unknown[]): void {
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
          this.tryCatch(s, local, out);
        } finally {
          if (s.last) this.exec(s.last, local, out);
        }
        return;
      case 'foreach': {
        const v = collapse(this.ev(s.list, local));
        const list = listOf(v);
        const items = v === null || v === undefined ? [] : list ? list.slice() : [v];
        for (const x of items) {
          if (v instanceof PsList && v.items.length !== items.length) throw new PsError('Collection was modified; enumeration operation may not execute.');
          this.setVar(s.v, x, local);
          if (this.loopOnce(s.body, local, out)) return;
        }
        return;
      }
      case 'for':
        for (this.stmt(s.init, local, out); truthy(this.ev(s.cond, local)); this.stmt(s.step, local, out)) if (this.loopOnce(s.body, local, out)) return;
        return;
      case 'while':
        for (let n = 0; truthy(this.ev(s.cond, local)); n++) {
          if (n > 100000) throw new Error('끝나지 않는 while');
          if (this.loopOnce(s.body, local, out)) return;
        }
        return;
      case 'switch': {
        const v = collapse(this.ev(s.on, local));
        for (const a of s.arms) if (eqPs(v, a.key) && this.loopOnce(a.body, local, out)) return;
        return;
      }
      case 'break':
      case 'continue':
        throw new LoopSignal(s.k);
      case 'return':
        throw new ReturnSignal(s.e ? this.emitItems(this.ev(s.e, local)) : []);
      case 'throw':
        if (!s.e) throw this.caught[this.caught.length - 1] || new Error('catch 밖의 throw');
        throw new PsError(asString(this.ev(s.e, local)));
      case 'assign': {
        let v = this.ev(s.e, local);
        if (v instanceof Out && v.items.length) v = collapse(v);
        if (s.op === '+=') v = this.plus(this.ev(s.target, local), v);
        this.assign(s.target, v, local);
        return;
      }
      case 'emit':
        this.emitItems(this.ev(s.e, local)).forEach((x) => out.push(x));
        return;
      default:
        throw new Error(`모르는 문장: ${s.k}`);
    }
  }

  private tryCatch(s: Node, local: Scope, out: unknown[]): void {
    try {
      this.exec(s.body, local, out);
    } catch (e) {
      // PowerShell 예외만 잡는다. 해석기 자체 오류(없는 함수·다루지 않는 문법)와 시험의 expect 실패는 그대로 올려 시험을 실패시킨다(R15C-9)
      if (!s.handler || !(e instanceof PsError)) throw e;
      const had = this.getVar('_', local);
      this.setVar('_', { Exception: { Message: e.message } }, local);
      this.caught.push(e);
      try {
        this.exec(s.handler, local, out);
      } finally {
        this.caught.pop();
        this.setVar('_', had, local);
      }
    }
  }

  /** 식의 값을 파이프라인으로 내보낼 때 배열·ArrayList는 한 겹 풀린다. 명령(Out)은 이미 내보낸 것 그대로 */
  private emitItems(v: unknown): unknown[] {
    if (v instanceof Out) return v.items.slice();
    const l = listOf(v);
    return l ? l.slice() : [v === undefined ? null : v];
  }

  private plus(a0: unknown, b0: unknown): unknown {
    const a = collapse(a0);
    const b = collapse(b0);
    const la = listOf(a);
    if (la) return la.concat(b0 instanceof Out && !b0.items.length ? [] : listOf(b) || [b]);
    if (a === null || a === undefined) return b;
    if (typeof a === 'string' || a instanceof PsChar) return asString(a) + asString(b);
    if (typeof a === 'number') return a + asNumber(b);
    throw new Error('더할 수 없는 값');
  }

  /** 작으면 음수. 왼쪽이 글이면 글로, 아니면 숫자로 견준다 */
  private compare(l: unknown, r: unknown): number {
    if (listOf(l) || listOf(r)) throw new Error('배열 비교는 다루지 않음');
    if (typeof l === 'string') {
      const a = l.toLowerCase();
      const b = asString(r).toLowerCase();
      return a < b ? -1 : a > b ? 1 : 0;
    }
    return asNumber(l) - asNumber(r);
  }

  private castTo(type: string, v: unknown): unknown {
    switch (type) {
      case 'string':
        return asString(v);
      case 'int':
      case 'long':
      case 'byte': {
        if (listOf(v) || isObj(v)) throw new PsError(`Cannot convert value to type "${type}"`);
        const n = asNumber(v);
        const f = Math.floor(n);
        // .NET은 .5를 짝수 쪽으로
        return n - f === 0.5 ? (f % 2 ? f + 1 : f) : Math.round(n);
      }
      case 'double':
        return asNumber(v);
      case 'bool':
        return truthy(v);
      case 'char':
        if (typeof v === 'string' && v.length === 1) return new PsChar(v.charCodeAt(0));
        return v instanceof PsChar ? v : new PsChar(asNumber(v));
      case 'uri':
        return new PsUri(asString(v));
      case 'datetime':
        return v instanceof PsDate ? v : parseDate(asString(v).trim());
      case 'hashtable':
        if (v !== null && v !== undefined && (!isObj(v) || JSON_OBJ.has(v))) throw new PsError('Cannot convert value to type "System.Collections.Hashtable"');
        return v;
      case 'system.text.regularexpressions.matchevaluator':
        return v;
      default:
        throw new Error(`다루지 않는 형식: ${type}`);
    }
  }

  private isType(type: string, v: unknown): boolean {
    switch (type) {
      case 'string':
        return typeof v === 'string';
      case 'int':
      case 'long':
        return typeof v === 'number' && Math.floor(v) === v;
      case 'double':
      case 'decimal':
        return typeof v === 'number' && Math.floor(v) !== v;
      case 'byte[]':
        return v instanceof PsBytes;
      case 'system.collections.idictionary':
      case 'hashtable':
        return isObj(v) && HASH.has(v);
      case 'system.management.automation.pscustomobject':
        return isObj(v) && !HASH.has(v);
      case 'system.collections.ienumerable':
        return typeof v === 'string' || !!listOf(v) || (isObj(v) && HASH.has(v));
      default:
        throw new Error(`다루지 않는 형식: ${type}`);
    }
  }

  /** .이름 · .'글' · .$변수 · .(식) */
  private memberName(e: Node, local: Scope): string {
    return e.dyn ? asString(this.ev(e.dyn, local)) : e.name;
  }

  /** [regex]::Match(대소문자를 가림) · [DateTime]::UtcNow · [Math]::Min … */
  private staticCall(e: Node, local: Scope): unknown {
    const args: unknown[] = (e.args || []).map((a: Node) => collapse(this.ev(a, local)));
    const kind = `${e.type}::${e.name}${e.args ? '()' : ''}`;
    const match = (m: RegExpExecArray | undefined): unknown => ({
      Success: !!m,
      Value: m ? m[0] : '',
      Groups: m ? Array.from(m, (g) => ({ Success: g !== undefined, Value: g === undefined ? '' : g })) : [{ Success: false, Value: '' }]
    });
    const tryParse = (re: RegExp): boolean => {
      const s = asString(args[0]).trim();
      const ok = re.test(s);
      (args[1] as PsRef).set(ok ? Number(s) : 0);
      return ok;
    };
    if (args.length === 2) {
      const s = asString(args[0]);
      if (kind === 'regex::match()') return match(netExec(asString(args[1]), s, false));
      if (kind === 'regex::ismatch()') return !!netExec(asString(args[1]), s, false);
      if (kind === 'regex::matches()') return netAll(asString(args[1]), s, false).map(match);
      if (kind === 'regex::split()') {
        const r: string[] = [];
        let at = 0;
        netAll(asString(args[1]), s, false).forEach((m) => {
          r.push(s.slice(at, m.index));
          at = m.index + m[0].length;
        });
        return r.concat([s.slice(at)]);
      }
      if (kind === 'math::min()') return Math.min(asNumber(args[0]), asNumber(args[1]));
      if (kind === 'math::max()') return Math.max(asNumber(args[0]), asNumber(args[1]));
      if (kind === 'math::pow()') return Math.pow(asNumber(args[0]), asNumber(args[1]));
      if (kind === 'array::indexof()') return (listOf(args[0]) || []).indexOf(args[1]);
      if (kind === 'int::tryparse()') return tryParse(/^[-+]?\d+$/);
      if (kind === 'double::tryparse()') return tryParse(/^[-+]?\d+(\.\d+)?$/);
    }
    if (args.length === 1) {
      if (kind === 'math::floor()') return Math.floor(asNumber(args[0]));
      if (kind === 'datetime::parse()') return parseDate(asString(args[0]).trim());
      if (kind === 'uri::escapedatastring()') return encodeURIComponent(asString(args[0])).replace(/[!'()*]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
      if (kind === 'convert::frombase64string()') return new PsBytes(atob(asString(args[0])));
    }
    if (kind === 'datetime::utcnow' || kind === 'datetimeoffset::utcnow') return new PsDate(Date.now());
    if (kind === 'datetime::parseexact()' && args[1] === 'yyyy-MM-dd') {
      const t = asString(args[0]);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(t) || dateText(parseDate(t).ms, 'yyyy-MM-dd') !== t) throw new PsError(`String was not recognized as a valid DateTime: ${t}`);
      return parseDate(t);
    }
    if (!e.args && /^(text\.encoding::utf8|globalization\.cultureinfo::invariantculture|text\.normalizationform::formc|uripartial::authority)$/.test(kind)) return new PsOpaque(kind);
    throw new Error(`다루지 않는 정적 부르기: [${e.type}]::${e.name}`);
  }

  private method(o: unknown, name: string, args: unknown[]): unknown {
    const no = (): Error => new Error(`다루지 않는 메서드: ${name}`);
    const n = args.length;
    if (o === null || o === undefined) throw new PsError('You cannot call a method on a null-valued expression.');
    if (typeof o === 'string') {
      // Normalize([Text.NormalizationForm]::FormC)의 인수는 글이 아님
      if (name === 'normalize' && args[0] instanceof PsOpaque) return o.normalize('NFC');
      const a = n ? asString(args[0]) : '';
      const cut = (from: number, len: number): string => {
        if (from < 0 || len < 0 || from + len > o.length) throw new PsError('Index and length must refer to a location within the string.');
        return o.substr(from, len);
      };
      if (name === 'trim' && !n) return o.trim();
      if (name === 'trimstart' && !n) return o.replace(/^\s+/, '');
      if (name === 'trimend' && n === 1 && a.length === 1) {
        let s = o;
        while (s && s[s.length - 1] === a) s = s.slice(0, -1);
        return s;
      }
      if ((name === 'tolower' || name === 'tolowerinvariant') && !n) return o.toLowerCase();
      if (name === 'toupper' && !n) return o.toUpperCase();
      if (name === 'startswith' && n === 1) return o.indexOf(a) === 0;
      if (name === 'indexof' && n === 1) return o.indexOf(a);
      if (name === 'lastindexof' && n === 1) return o.lastIndexOf(a);
      // .NET Framework의 Split(글)은 글자 하나하나로 나눈다: 한 글자만 다룸
      if (name === 'split' && n === 1 && a.length === 1) return o.split(a);
      if (name === 'replace' && n === 2) return o.split(a).join(asString(args[1]));
      if (name === 'substring' && n === 1) return cut(asNumber(args[0]), o.length - asNumber(args[0]));
      if (name === 'substring' && n === 2) return cut(asNumber(args[0]), asNumber(args[1]));
      if (name === 'tochararray' && !n) return o.split('').map((c) => new PsChar(c.charCodeAt(0)));
      throw no();
    }
    if (typeof o === 'number') {
      if (name === 'tostring' && n === 1 && /^0+$/.test(asString(args[0]))) return pad(o, asString(args[0]).length);
      throw no();
    }
    if (o instanceof PsList) {
      if (name === 'add' && n === 1) return o.items.push(args[0]) - 1;
      if (name === 'toarray' && !n) return o.items.slice();
      throw no();
    }
    if (o instanceof PsDate) {
      if (name === 'touniversaltime' && !n) return o;
      if (name === 'adddays' && n === 1) return new PsDate(o.ms + asNumber(args[0]) * 86400000);
      if (name === 'addhours' && n === 1) return new PsDate(o.ms + asNumber(args[0]) * 3600000);
      if (name === 'addseconds' && n === 1) return new PsDate(o.ms + asNumber(args[0]) * 1000);
      if (name === 'tounixtimeseconds' && !n) return Math.floor(o.ms / 1000);
      if (name === 'tostring' && n >= 1) return dateText(o.ms, asString(args[0]));
      throw no();
    }
    if (o instanceof PsUri) {
      const m = /^https:\/\/[^/?#]+/.exec(o.s);
      if (name === 'getleftpart' && m) return m[0];
      throw no();
    }
    if (o instanceof PsOpaque) {
      if (o.name === 'text.encoding::utf8' && name === 'getstring' && args[0] instanceof PsBytes) return decodeURIComponent(escape(args[0].bin));
      throw no();
    }
    if (isObj(o) && (name === 'containskey' || name === 'contains') && n === 1) {
      if (JSON_OBJ.has(o)) throw new PsError(`Method invocation failed because [System.Management.Automation.PSCustomObject] does not contain a method named '${name}'.`);
      return hashKey(o, args[0]) !== undefined;
    }
    if (isObj(o) && name === 'remove' && n === 1 && HASH.has(o)) {
      const k = hashKey(o, args[0]);
      if (k !== undefined) {
        delete o[k];
        delete HASH.get(o)![k.toLowerCase()];
      }
      return new Out([]);
    }
    throw no();
  }

  private args(e: Node, local: Scope): { args: unknown[]; named: { name: string; v: unknown }[] } {
    return {
      args: e.args.map((a: Node) => collapse(this.ev(a, local))),
      named: e.named.map((n: { name: string; e?: Node }) => ({ name: n.name, v: n.e ? collapse(this.ev(n.e, local)) : undefined }))
    };
  }

  /** 식이면 값, 명령이면 내보낸 것(Out) */
  private ev(e: Node, local: Scope): unknown {
    switch (e.k) {
      case 'lit':
        return e.v;
      case 'var':
        return this.getVar(e.v, local);
      case 'paren': {
        // (명령)은 모아서 값 하나로: 목록 하나를 내보냈으면 그 목록. 아무것도 없으면 '빈 것'(@((명령))은 0개)
        const v = this.ev(e.e, local);
        return v instanceof Out && v.items.length ? collapse(v) : v;
      }
      case 'wrap':
        return [collapse(this.ev(e.e, local))];
      case 'list':
        return e.items.map((x: Node) => collapse(this.ev(x, local)));
      case 'array': {
        // @( ): 나온 물건을 담기만 한다. 명령이 배열 하나를 한 개로 내보냈으면 그대로 한 개, 식의 값이면 한 겹 풀린다
        const r: unknown[] = [];
        this.exec(e.body, local, r);
        return r;
      }
      case 'sb':
        return new PsBlock(e);
      case 'call': {
        const a = this.args(e, local);
        return this.invoke(e.name, a.args, a.named, local);
      }
      case 'amp': {
        const b = collapse(this.ev(e.target, local));
        if (!(b instanceof PsBlock)) throw new Error('& 뒤에는 스크립트 블록만');
        const a = this.args(e, local);
        if (a.named.length || a.args.length > b.node.params.length) throw new Error('인수가 블록과 다름');
        return this.runBody(b.node, a.args, local);
      }
      case 'pipe': {
        let items = this.emitItems(this.ev(e.first, local));
        for (const c of e.rest) {
          const a = this.args(c, local);
          items = this.invoke(c.name, a.args, a.named, local, items).items;
        }
        return new Out(items);
      }
      case 'member':
        return memberOf(collapse(this.ev(e.o, local)), this.memberName(e, local));
      case 'hash': {
        const o = newHash();
        e.pairs.forEach((p: { key: string | number; e: Node }) => hashSet(o, p.key, collapse(this.ev(p.e, local))));
        return o;
      }
      case 'static':
        return this.staticCall(e, local);
      case 'index': {
        const o = collapse(this.ev(e.o, local));
        const i = collapse(this.ev(e.i, local));
        if (o === null || o === undefined) throw new PsError('Cannot index into a null array.');
        const l = typeof o === 'string' ? o.split('').map((c) => new PsChar(c.charCodeAt(0))) : listOf(o);
        if (l) {
          const n = asNumber(i);
          const x = l[n < 0 ? l.length + n : n];
          return x === undefined ? null : x;
        }
        if (!isObj(o)) throw new Error('색인할 수 없는 값');
        if (JSON_OBJ.has(o)) throw new PsError('Unable to index into an object of type System.Management.Automation.PSObject.');
        const k = hashKey(o, i);
        return k === undefined || o[k] === undefined ? null : o[k];
      }
      case 'method':
        return this.method(
          collapse(this.ev(e.o, local)),
          e.name,
          e.args.map((a: Node) => collapse(this.ev(a, local)))
        );
      case 'cast': {
        if (e.type === 'ref') return new PsRef((v) => this.assign(e.e, v, local));
        const v = collapse(this.ev(e.e, local));
        return e.type === 'void' ? new Out([]) : this.castTo(e.type, v);
      }
      case 'is':
        return this.isType(e.type, collapse(this.ev(e.l, local)));
      case 'not':
        return !truthy(this.ev(e.e, local));
      case 'neg':
        return -asNumber(this.ev(e.e, local));
      case 'logic': {
        const l = truthy(this.ev(e.l, local));
        if (e.op === '-and') return l ? truthy(this.ev(e.r, local)) : false;
        return l ? true : truthy(this.ev(e.r, local));
      }
      case 'bin':
        return this.binary(e.op, collapse(this.ev(e.l, local)), this.ev(e.r, local));
      default:
        throw new Error(`모르는 식: ${e.k}`);
    }
  }

  private binary(op: string, l: unknown, r0: unknown): unknown {
    const r = collapse(r0);
    const la = listOf(l);
    switch (op) {
      case '+':
        return this.plus(l, r0);
      case '-':
        if (l instanceof PsDate && r instanceof PsDate) return { TotalDays: (l.ms - r.ms) / 86400000 };
        return asNumber(l) - asNumber(r);
      case '*':
        return asNumber(l) * asNumber(r);
      case '/':
        return asNumber(l) / asNumber(r);
      case '%':
        return asNumber(l) % asNumber(r);
      case '-eq':
      case '-ne':
        // 배열 왼쪽은 맞는(-ne는 다른) 것만 거른 배열(PowerShell처럼, R15C-9)
        if (la) return la.filter((x) => eqPs(x, r) === (op === '-eq'));
        return eqPs(l, r) === (op === '-eq');
      case '-ceq':
      case '-cne':
        if (la || typeof l !== 'string') throw new Error(`${op}는 글만 다룸`);
        return (l === asString(r)) === (op === '-ceq');
      case '-ge':
        return this.compare(l, r) >= 0;
      case '-gt':
        return this.compare(l, r) > 0;
      case '-lt':
        return this.compare(l, r) < 0;
      case '-le':
        return this.compare(l, r) <= 0;
      case '-match':
      case '-notmatch': {
        const want = op === '-match';
        if (la) return la.filter((x) => !!netExec(asString(r), asString(x), true) === want);
        return !!netExec(asString(r), asString(l), true) === want;
      }
      case '-replace': {
        if (la) throw new Error('배열 -replace는 다루지 않음');
        const p = listOf(r) || [r];
        const to = asString(p[1]);
        if (to.indexOf('$') >= 0) throw new Error('바꿀 글의 $는 다루지 않음');
        const s = asString(l);
        let done = '';
        let at = 0;
        netAll(asString(p[0]), s, true).forEach((m) => {
          done += s.slice(at, m.index) + to;
          at = m.index + m[0].length;
        });
        return done + s.slice(at);
      }
      case '-contains':
      case '-notcontains': {
        const items = l === null || l === undefined ? [] : la || [l];
        const hit = items.some((x) => eqPs(x, r));
        return op === '-contains' ? hit : !hit;
      }
      default:
        throw new Error(`모르는 연산자: ${op}`);
    }
  }
}

/** 글에 든 함수 이름과 문장 나무를 훑는다 */
function walk(n: Node, f: (x: Node) => void): void {
  if (!n || typeof n !== 'object') return;
  if (Array.isArray(n)) {
    n.forEach((x) => walk(x, f));
    return;
  }
  if (n.k) f(n);
  Object.keys(n).forEach((k) => walk(n[k], f));
}

/**
 * 정적 검사(6회차 R6D): 목록 하나를 한 개의 물건으로 내보내는 명령(return ,$목록 하는 함수, 그것을 그대로 돌려주는 함수, ConvertFrom-Json 5.1)을
 *  - @(명령) 로 받는 자리(한 겹 더 싸임: @((명령))이어야 함)
 *  - 명령 | … 로 넘기는 자리(목록이 통째로 $_ 하나가 됨: (명령) | … 이어야 함)
 * 를 모두 찾는다. commas = 그런 명령 이름, wrapped = 틀린 자리('함수: @(명령)'), calls = 그런 명령을 부르는 자리 수(검사가 헛돌지 않는지 볼 때).
 */
export function psWrapped(src: string): { commas: string[]; wrapped: string[]; calls: number } {
  const program = new Parser(tokenize(src)).program();
  const funcs: Node[] = [];
  walk(program, (x) => {
    if (x.k === 'func') funcs.push(x);
  });
  const commas = ['convertfrom-json'];
  const isComma = (x: Node): boolean => !!x && ((x.k === 'call' && commas.indexOf(x.name) >= 0) || (x.k === 'pipe' && x.rest[x.rest.length - 1].name === 'convertfrom-json'));
  for (let more = true; more; ) {
    more = false;
    for (const f of funcs) {
      let hit = false;
      // 함수가 바로 내보내는 문장만(값 안의 @( )·{ } 속 문장은 함수가 내보내는 것이 아님)
      const outs = (n: Node): void => {
        if (!n || typeof n !== 'object') return;
        if (n.k === 'array' || n.k === 'sb') return;
        if ((n.k === 'return' || n.k === 'emit') && n.e && (n.e.k === 'wrap' || isComma(n.e))) hit = true;
        Object.keys(n).forEach((k) => outs(n[k]));
      };
      outs(f.body);
      if (hit && commas.indexOf(f.name) < 0) {
        commas.push(f.name);
        more = true;
      }
    }
  }
  const wrapped: string[] = [];
  let calls = 0;
  const scan = (where: string, body: Node): void =>
    walk(body, (x) => {
      if (isComma(x)) calls++;
      if (x.k === 'array') x.body.filter((s: Node) => s.k === 'emit' && isComma(s.e)).forEach((s: Node) => wrapped.push(`${where}: @(${s.e.name})`));
      if (x.k === 'pipe' && isComma(x.first)) wrapped.push(`${where}: ${x.first.name} |`);
    });
  funcs.forEach((f) => scan(f.name, f.body));
  scan(
    '(바깥)',
    program.filter((x) => x.k !== 'func')
  );
  return { commas, wrapped, calls };
}

/** runbook 글에서 한 함수(또는 한 줄)부터 다음 표시 줄 앞까지를 잘라 낸다 */
export function psSlice(script: string, from: string, to: string): string {
  const i = script.indexOf(from);
  const j = script.indexOf(to, i + from.length);
  if (i < 0 || j < 0) throw new Error(`runbook에서 찾지 못함: ${i < 0 ? from : to}`);
  return script.slice(i, j);
}
