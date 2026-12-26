/**
 * @jest-environment jsdom
 */
/** 주간 업무 계획 글 칸(2회차 점검): 글 거르기(R2I-2) · 셀 합치기(R2I-3) · 그림 여러 장(R2I-6) */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { IWpEditorHandle, WpEditor } from './WpEditor';
import * as wpHtml from './wpHtml';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const { sanitizeWp } = wpHtml;

/** 거른 글을 다시 읽어 남은 태그·속성을 모두 모은다 */
function left(html: string): { tags: string[]; attrs: string[] } {
  const doc = new DOMParser().parseFromString(`<div>${html}</div>`, 'text/html');
  const tags: string[] = [];
  const attrs: string[] = [];
  doc.body.querySelectorAll('*').forEach((el) => {
    tags.push(el.tagName.toUpperCase());
    for (let i = 0; i < el.attributes.length; i++) attrs.push(`${el.attributes[i].name}=${el.attributes[i].value}`);
  });
  return { tags, attrs };
}

describe('R2I-2 주간 계획 글 거르기', () => {
  const IMG = '<img src="x" onerror="alert(1)">';

  it('콜론 태그 안쪽도 거른다(몇 겹이든)', () => {
    expect(sanitizeWp(`<x:y>${IMG}<b onclick="alert(2)">글</b></x:y>`)).toBe('<b>글</b>');
    expect(sanitizeWp(`<x:y><x:y><x:y>${IMG}가</x:y></x:y></x:y>`)).toBe('가');
    expect(sanitizeWp('<x:y><script>alert(1)</script><iframe src="https://a.b"></iframe><svg onload="alert(1)"></svg>나</x:y>')).toBe('나');
    // Word 붙여 넣기: 글과 서식은 남는다
    expect(sanitizeWp('<p>가<o:p><span onmouseover="x()" style="color: red">나</span></o:p>다</p>')).toBe('<p>가<span style="color: red">나</span>다</p>');
  });

  it('어떤 갈래로도 스크립트가 남지 않는다', () => {
    const J = 'javascript:alert(1)';
    const bad = [
      // 이름공간
      `<svg><a xlink:href="${J}"><text>x</text></a>${IMG}</svg>`,
      `<svg><foreignObject><div onclick="alert(1)">x</div></foreignObject></svg>`,
      `<svg></p><style><a title="</style>${IMG.replace(/"/g, "'")}">`,
      `<math><mtext><table><mglyph><style><!--</style><img title="--&gt;&lt;img src=x onerror=alert(1)&gt;">`,
      `<math href="${J}"><mi xlink:href="${J}">x</mi></math>`,
      `<svg:script>alert(1)</svg:script><svg:a xlink:href="${J}">x</svg:a>`,
      `<b:b><svg><x:y>${IMG}</x:y></svg></b:b>`,
      // 글로만 읽히는 태그 속
      `<noscript><p title="</noscript>${IMG.replace(/"/g, "'")}"></noscript>`,
      `<xmp>${IMG}</xmp><noembed>${IMG}</noembed><noframes>${IMG}</noframes><textarea>${IMG}</textarea><title>${IMG}</title><template>${IMG}</template>`,
      `<!--><img src=x onerror=alert(1)>--><![CDATA[${IMG}]]><?xml:namespace ${IMG}?>`,
      `<plaintext>${IMG}`,
      // 속성 이름
      `<img/onerror=alert(1)/src=x><IMG SRC=x OnErRoR=alert(1)><img src="https://a.b/c.png" x:onerror="alert(1)" onload="alert(1)" srcset="${J}">`,
      `<p xml:base="${J}" formaction="${J}" is="x-y" contenteditable autofocus onfocus="alert(1)" id="a" name="b" class="c">x</p>`,
      `<table background="${J}" onclick="alert(1)"><tr><td background="${J}" onclick="alert(1)">x</td></tr></table>`,
      `<font color="red" onclick="alert(1)" style="background:url(${J})"><x:y>${IMG}</x:y></font>`,
      // 링크·그림 주소
      ...[J, `  ${J}`, 'JaVaScRiPt:alert(1)', 'java\nscript:alert(1)', 'java&#x09;script:alert(1)', '&#1;javascript:alert(1)', 'jav&#x61;script&colon;alert(1)', 'vbscript:x', 'data:text/html,<script>alert(1)</script>', 'https&#58;&#10;javascript:x'].map(
        (u) => `<a href="${u.replace(/</g, '&lt;')}" ping="https://a.b">x</a><img src="${u.replace(/</g, '&lt;')}">`
      ),
      `<img src="data:image/svg+xml;base64,PHN2Zz4="><img src="data:text/html;base64,PHN2Zz4=">`,
      // style
      `<p style="background-image:url(${J});background:url('https://a.b/x');position:fixed;top:0;left:0;z-index:9;behavior:url(x);-moz-binding:url(x)">x</p>`,
      `<span style="color:expression(alert(1));width:expression(alert(1));color:red&quot; onclick=&quot;alert(1)">x</span>`,
      `<div style="background-color:url(${J});height:100vh;width:100vw;font-size:url(x)">x</div>`,
      `<style>*{background:url(${J})}</style><link rel="stylesheet" href="https://a.b"><meta http-equiv="refresh" content="0;url=${J}"><base href="${J}">`
    ];
    const TAGS = /^(P|DIV|BR|B|SPAN|A|IMG|TABLE|TBODY|TR|TD)$/;
    // is=는 등록한 부품이 없어 아무 일도 하지 않는다(브라우저가 글로 바꿀 때 다시 적음)
    const ATTR = /^(is=x-y|style=[^"<>]*|href=(https?:|mailto:)[\s\S]*|target=_blank|rel=noreferrer noopener|src=(https:|data:image\/(png|jpe?g|gif);base64,)[\s\S]*|alt=그림|(col|row)span=\d+)$/i;
    bad.forEach((h) => {
      const once = sanitizeWp(h);
      [once, sanitizeWp(once)].forEach((out) => {
        const l = left(out);
        expect([h, l.tags.filter((t) => !TAGS.test(t))]).toEqual([h, []]);
        expect([h, l.attrs.filter((a) => !ATTR.test(a) || /url\(|expression|position|z-index|behavior|binding/i.test(a.split('=')[0] === 'style' ? a : ''))]).toEqual([h, []]);
      });
    });
  });
});

describe('주간 계획 글 칸', () => {
  let root: Root;
  let host: HTMLElement;
  let ed: IWpEditorHandle;
  const doc = document as unknown as { execCommand?: unknown };
  const box = (): HTMLElement => host.querySelector('[role="textbox"]') as HTMLElement;
  const show = async (html: string): Promise<void> => {
    await act(async () => root.render(<WpEditor ref={(h) => (ed = h || ed)} initial={html} label="칸" />));
  };
  beforeEach(() => {
    (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div');
    document.body.appendChild(host);
    root = createRoot(host);
    // jsdom에는 execCommand가 없다: 고른 자리에 넣고 그 뒤로 글쇠를 옮긴다(브라우저와 같게)
    doc.execCommand = (cmd: string, _ui: boolean, v: string): boolean => {
      if (cmd !== 'insertHTML') return false;
      const s = window.getSelection()!;
      const r = s.getRangeAt(0);
      const f = r.createContextualFragment(v);
      const last = f.lastChild!;
      r.insertNode(f);
      s.collapse(last.parentNode, Array.prototype.indexOf.call(last.parentNode!.childNodes, last) + 1);
      return true;
    };
  });
  afterEach(() => {
    act(() => root.unmount());
    document.body.innerHTML = '';
    delete doc.execCommand;
    jest.restoreAllMocks();
  });

  const merge = async (rows: string[][], from: string, to: string): Promise<string> => {
    await show(`<table><tbody>${rows.map((r) => `<tr>${r.map((c) => (/^</.test(c) ? c : `<td>${c}</td>`)).join('')}</tr>`).join('')}</tbody></table>`);
    const find = (t: string): Node => (Array.prototype.slice.call(box().querySelectorAll('td')) as HTMLElement[]).filter((c) => c.textContent === t)[0].firstChild!;
    const r = document.createRange();
    r.setStart(find(from), 0);
    r.setEnd(find(to), to.length);
    const s = window.getSelection()!;
    s.removeAllRanges();
    s.addRange(r);
    await act(async () => {
      box().dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
    });
    const b = (Array.prototype.slice.call(host.querySelectorAll('button')) as HTMLElement[]).filter((x) => x.textContent === '셀 합치기')[0];
    await act(async () => b.click());
    return ed.getHtml().replace(/<\/?(table|tbody)>/g, '');
  };
  const T = [
    ['가1', '가2', '가3'],
    ['나1', '나2', '나3'],
    ['다1', '다2', '다3']
  ];
  const REFUSE = '가로 한 줄이나 세로 한 열로 이어진 칸만 합칠 수 있어요.';

  it('R2I-3 칸이 여러 열인 표에서도 세로로 고른 칸을 합친다', async () => {
    expect(await merge(T, '가1', '나1')).toBe('<tr><td rowspan="2">가1<br>나1</td><td>가2</td><td>가3</td></tr><tr><td>나2</td><td>나3</td></tr><tr><td>다1</td><td>다2</td><td>다3</td></tr>');
    expect(host.textContent).not.toContain(REFUSE);
  });
  it('R2I-3 가운데 열 세 칸, 이미 합친 칸 옆도 열을 맞게 본다', async () => {
    expect(await merge(T, '가2', '다2')).toBe('<tr><td>가1</td><td rowspan="3">가2<br>나2<br>다2</td><td>가3</td></tr><tr><td>나1</td><td>나3</td></tr><tr><td>다1</td><td>다3</td></tr>');
  });
  it('R2I-3 왼쪽 칸이 세로로 합쳐진 표', async () => {
    // 나2는 자기 줄의 첫 칸이지만 두 번째 열이다
    expect(await merge([['<td rowspan="2">가1</td>', '가2', '가3'], ['나2', '나3']], '가2', '나2')).toBe('<tr><td rowspan="2">가1</td><td rowspan="2">가2<br>나2</td><td>가3</td></tr><tr><td>나3</td></tr>');
  });
  it('R2I-3 가로는 그대로 합친다', async () => {
    expect(await merge(T, '나1', '나2')).toBe('<tr><td>가1</td><td>가2</td><td>가3</td></tr><tr><td colspan="2">나1<br>나2</td><td>나3</td></tr><tr><td>다1</td><td>다2</td><td>다3</td></tr>');
  });
  it('R2I-3 비스듬히 고르면 합치지 않고 안내한다', async () => {
    expect(await merge(T, '가1', '나2')).not.toMatch(/span/);
    expect(host.textContent).toContain(REFUSE);
  });
  it('R2I-3 너비가 다른 칸이 사이에 끼면 합치지 않고 안내한다', async () => {
    expect(await merge([T[0], ['<td colspan="2">나1</td>', '나3'], T[2]], '가1', '다1')).not.toMatch(/rowspan/);
    expect(host.textContent).toContain(REFUSE);
  });

  it('R2I-6 그림 여러 장을 한 번에 넣으면 고른 차례대로 들어간다', async () => {
    jest.spyOn(wpHtml, 'imageToDataUrl').mockImplementation(async (f: File) => `https://a.b/${f.name}`);
    await show('<p>앞뒤</p>');
    const s = window.getSelection()!;
    s.collapse(box().querySelector('p')!.firstChild, 1);
    await act(async () => {
      box().dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
    });
    const input = host.querySelector('input[type="file"]') as HTMLInputElement;
    Object.defineProperty(input, 'files', { value: ['1.png', '2.png', '3.png'].map((n) => new File(['x'], n, { type: 'image/png' })), configurable: true });
    await act(async () => {
      input.dispatchEvent(new Event('change', { bubbles: true }));
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
    expect((ed.getHtml().match(/\d\.png/g) || []).join()).toBe('1.png,2.png,3.png');
    expect(box().textContent).toBe('앞뒤');
  });
});
