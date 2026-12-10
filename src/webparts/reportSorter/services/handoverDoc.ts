/**
 * 관리자 인수인계 문서(Word .docx) 만들기(1.77.0).
 * 내용은 services/yearChecklist.ts의 YEAR_STEPS와 담당자 목록(services/roles.ts)에서 만든다 → 체크리스트 화면과 어긋나지 않는다.
 * 다음 관리자가 고쳐 쓰기 쉽게 Word로 만든다(라이브러리 없이 WordprocessingML을 직접 쓰고 jszip으로 묶음).
 */
import { loadJSZip } from './zip';
import { IStepRecord, IYearStep, YEAR_GROUPS, YEAR_STEPS } from './yearChecklist';

export interface IHandoverRole {
  /** 설정 키(표 줄 열쇠) */
  key: string;
  role: string;
  people: string[];
  changedBy?: string;
  changedAt?: string;
  /** 이번 준비 기간(지난해 11월 이후)에 바꿨나 */
  changedThisPrep: boolean;
  /** 관리자가 '이 담당자로 확인'을 누른 기록 */
  confirmedBy?: string;
  confirmedAt?: string;
}

export interface IHandoverInput {
  year: number;
  appName: string;
  appVersion: string;
  madeBy: string;
  madeAt: Date;
  recs: { [id: string]: IStepRecord };
  roles: IHandoverRole[];
  scopes: { scope: string; why: string }[];
  /** 앱 운영 정보(이름·값) */
  facts: { label: string; value: string }[];
  /** 그 항목의 화면이 지금 있나(없으면 '만드는 중' 안내를 넣는다) */
  ready: (s: IYearStep) => boolean;
  steps?: IYearStep[];
  /** 기능을 쓸 때만 동의하는 권한(문서 4장) */
  extraScopes?: { scope: string; why: string }[];
  /** 테스트 주소에서 만든 문서(제목에 표시) */
  test?: boolean;
}

export const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** XML에 넣을 수 없는 제어 문자를 빼고 특수 문자를 바꾼다 */
/** 짝 없는 서로게이트(깨진 이모지 조각)를 뺀다 */
function dropLoneSurrogates(s: string): string {
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c >= 0xd800 && c <= 0xdbff) {
      const d = i + 1 < s.length ? s.charCodeAt(i + 1) : 0;
      if (d >= 0xdc00 && d <= 0xdfff) {
        out += s[i] + s[i + 1];
        i++;
      }
      continue;
    }
    if (c >= 0xdc00 && c <= 0xdfff) continue;
    out += s[i];
  }
  return out;
}

export function xmlText(s: string): string {
  return dropLoneSurrogates(String(s === undefined || s === null ? '' : s))
    .replace(/\r\n?/g, '\n')
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function stamp(iso: string | Date | undefined): string {
  if (!iso) return '';
  const d = typeof iso === 'string' ? new Date(iso) : iso;
  if (isNaN(d.getTime())) return '';
  const p = (n: number): string => (n < 10 ? '0' : '') + n;
  // 날짜 중간에서 줄이 바뀌지 않게 붙임 빈칸
  return `${d.getFullYear()}.${p(d.getMonth() + 1)}.${p(d.getDate())}\u00A0${p(d.getHours())}:${p(d.getMinutes())}`;
}

/**
 * 역할 상태(2차 검토: 바꾼 기록만으로는 ‘다 바꿨다’고 보지 않는다 — 관리자가 역할마다 확인을 눌러야 ✔).
 * 확인한 뒤 담당자를 또 바꿨으면 다시 확인해야 한다.
 */
export function roleStatus(r: IHandoverRole): { ok: boolean; text: string } {
  const empty = !r.people.length;
  if (r.confirmedAt) {
    const later = r.changedAt && Date.parse(r.changedAt) > Date.parse(r.confirmedAt);
    if (later) return { ok: false, text: '⚠ 확인한 뒤 바뀜(다시 확인)' };
    return { ok: true, text: `✔ ${empty ? '비워 둠 ' : ''}확인(${[r.confirmedBy, stamp(r.confirmedAt)].filter((x) => x).join(' ')})` };
  }
  return { ok: false, text: empty ? '⚠ 담당자 없음' : '⚠ 아직 확인 안 함' };
}

interface IRun {
  t: string;
  b?: boolean;
  color?: string;
}

function run(r: IRun): string {
  const pr = (r.b ? '<w:b/>' : '') + (r.color ? `<w:color w:val="${r.color}"/>` : '');
  // 줄바꿈은 <w:br/>로
  const parts = xmlText(r.t).split('\n');
  const body = parts.map((x, i) => (i ? '<w:br/>' : '') + `<w:t xml:space="preserve">${x}</w:t>`).join('');
  return `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}${body}</w:r>`;
}

function para(runs: (IRun | string)[], o: { style?: string; indent?: number; keepNext?: boolean; align?: string } = {}): string {
  const ppr =
    (o.style ? `<w:pStyle w:val="${o.style}"/>` : '') +
    (o.keepNext ? '<w:keepNext/>' : '') +
    (o.indent ? `<w:ind w:left="${o.indent}" w:hanging="240"/>` : '') +
    (o.align ? `<w:jc w:val="${o.align}"/>` : '');
  const rs = runs.map((r) => run(typeof r === 'string' ? { t: r } : r)).join('');
  return `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${rs}</w:p>`;
}

const h1 = (t: string): string => para([t], { style: 'Heading1', keepNext: true });
const h2 = (t: string): string => para([t], { style: 'Heading2', keepNext: true });
const bullet = (runs: (IRun | string)[]): string => para(['• ', ...runs], { indent: 480 });
const label = (name: string, value: string): string => para([{ t: `${name}: `, b: true }, value], { indent: 240 });

/** 표: widths는 twip(합 9000 정도), 첫 줄은 머리글 */
function table(widths: number[], rows: (IRun | string)[][][]): string {
  const grid = widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
  const border = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((k) => `<w:${k} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>`).join('');
  const trs = rows
    .map((cells, ri) => {
      const tcs = cells
        .map((c, ci) => {
          const shade = ri === 0 ? '<w:shd w:val="clear" w:color="auto" w:fill="EDE7F6"/>' : '';
          const runs = ri === 0 ? c.map((x) => (typeof x === 'string' ? { t: x, b: true } : { ...x, b: true })) : c;
          return `<w:tc><w:tcPr><w:tcW w:w="${widths[ci]}" w:type="dxa"/>${shade}</w:tcPr>${para(runs.length ? runs : [''])}</w:tc>`;
        })
        .join('');
      return `<w:tr>${ri === 0 ? '<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>' : '<w:trPr><w:cantSplit/></w:trPr>'}${tcs}</w:tr>`;
    })
    .join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${border}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${trs}</w:tbl>${para([''])}`;
}

function stateText(r: IStepRecord | undefined): IRun {
  if (!r) return { t: '☐ 아직', color: 'B00020' };
  if (r.state === 'skip') return { t: `➖ 해당 없음 (${r.by} ${stamp(r.at)})`, color: '595959' };
  return { t: `☑ 끝남 (${r.by} ${stamp(r.at)})`, color: '1B5E20' };
}

/** 항목을 묶음 순서대로(번호 = 문서·화면 공통) */
export function orderedSteps(steps: IYearStep[] = YEAR_STEPS): IYearStep[] {
  const out: IYearStep[] = [];
  for (const g of YEAR_GROUPS) for (const s of steps) if (s.group === g.key) out.push(s);
  // 묶음을 잘못 적은 항목도 빠지지 않게 맨 뒤에
  for (const s of steps) if (out.indexOf(s) < 0) out.push(s);
  return out;
}

/** word/document.xml 본문 */
export function buildHandoverXml(inp: IHandoverInput): string {
  const steps = orderedSteps(inp.steps || YEAR_STEPS);
  const body: string[] = [];
  body.push(para([`${inp.appName} 관리자 인수인계 문서${inp.test ? ' (테스트)' : ''}`], { style: 'Title' }));
  if (inp.test) body.push(para([{ t: '테스트 주소에서 만든 문서입니다. 체크 기록은 테스트 설정 폴더의 것이라 운영과 다를 수 있습니다.', b: true, color: 'B00020' }]));
  body.push(para([{ t: `${inp.year}학년도 새 학년도 준비`, b: true }]));
  body.push(para([`만든 날: ${stamp(inp.madeAt)} · 만든 사람: ${inp.madeBy} · 앱 버전: ${inp.appVersion}`]));
  body.push(
    para([
      { t: '이 문서는 앱의 ⚙️ 관리 › 새 학년도 체크리스트와 같은 목록으로 만들어집니다. 앱에 기능이 더해지면 목록도 함께 바뀌니, 인계할 때마다 앱에서 새로 내려받으세요. ', color: '595959' },
      { t: '상태 칸은 내려받은 때의 체크 기록입니다.', color: '595959' }
    ])
  );

  // 1. 한눈에
  body.push(h1('1. 한눈에 보기(순서대로)'));
  const rows: (IRun | string)[][][] = [[['번호'], ['할 일'], ['시기'], ['상태']]];
  steps.forEach((s, i) => {
    const g = YEAR_GROUPS.find((x) => x.key === s.group);
    rows.push([[String(i + 1)], [s.title + (inp.ready(s) || !s.pendingNote ? '' : ' (화면 만드는 중)')], [s.when || (g ? g.when : '')], [stateText(inp.recs[s.id])]]);
  });
  body.push(table([700, 4300, 1800, 2200], rows));

  // 2. 담당자
  body.push(h1('2. 담당자(문서를 받은 때 기준)'));
  body.push(
    para([
      {
        t: '새 학년도 업무 분장대로 바꾼 뒤(그대로면 바꾸지 않고) 체크리스트의 담당자 표에서 역할마다 ‘이 담당자로 확인’을 누릅니다. 새 담당자 칸은 인계할 때 손으로 적어도 됩니다. 위치: ⚙️ 관리 › 담당자·권한',
        color: '595959'
      }
    ])
  );
  const rr: (IRun | string)[][][] = [[['역할'], ['지금 담당자'], ['마지막으로 바꾼 때 · 상태'], ['새 담당자']]];
  for (const r of inp.roles) {
    const st = roleStatus(r);
    rr.push([
      [r.role],
      [r.people.length ? r.people.join(', ') : { t: '(없음)', color: 'B00020' }],
      [r.changedAt ? `${stamp(r.changedAt)}${r.changedBy ? ` ${r.changedBy}` : ''}${r.changedThisPrep ? ' (이번 준비 기간)' : ''}` : '바꾼 기록 없음', { t: `\n${st.text}`, color: st.ok ? '1B5E20' : 'B00020' }],
      ['']
    ]);
  }
  if (!inp.roles.length) rr.push([['(담당자 역할 없음)'], [''], [''], ['']]);
  body.push(table([2600, 2200, 2600, 1600], rr));

  // 2. 자세히
  body.push(h1('3. 순서대로 할 일'));
  let lastGroup = '';
  steps.forEach((s, i) => {
    if (s.group !== lastGroup) {
      lastGroup = s.group;
      const g = YEAR_GROUPS.find((x) => x.key === s.group);
      body.push(para([{ t: g ? `▶ ${g.name} (${g.when})` : '▶ 기타', b: true, color: '5E35B1' }], { keepNext: true }));
    }
    body.push(h2(`${i + 1}. ${s.title}`));
    body.push(label('할 일', s.what));
    body.push(label('위치', s.where));
    if (s.when) body.push(label('시기', s.when));
    if (s.perms) body.push(label('필요한 권한', s.perms));
    if (s.pendingNote && !inp.ready(s)) body.push(label('지금은', s.pendingNote));
    if (s.cautions && s.cautions.length) {
      body.push(para([{ t: '주의: ', b: true }], { indent: 240, keepNext: true }));
      for (const c of s.cautions) body.push(bullet([c]));
    }
    const r = inp.recs[s.id];
    body.push(para([{ t: '상태: ', b: true }, stateText(r)], { indent: 240 }));
    if (r && r.note) body.push(label('메모', r.note));
  });

  // 4. 권한
  body.push(h1('4. 앱 권한(Entra)'));
  body.push(
    para([
      { t: '평소 쓰는 권한은 아래와 같습니다(⚙️ 관리 › 점검·정보에서 있는지 확인). 없으면 Entra 관리 센터 › 앱 등록 › 이 앱 › API 사용 권한에서 위임 권한을 추가하고 ‘관리자 동의 허용’을 누릅니다.', color: '595959' }
    ])
  );
  const sr: (IRun | string)[][][] = [[['권한'], ['쓰는 곳']]];
  for (const s of inp.scopes) sr.push([[s.scope], [s.why]]);
  if (!inp.scopes.length) sr.push([['(없음)'], ['']]);
  body.push(table([4200, 4800], sr));
  if (inp.extraScopes && inp.extraScopes.length) {
    body.push(para([{ t: '기능을 처음 쓸 때 동의 창이 뜨는 권한', b: true }], { keepNext: true }));
    const er: (IRun | string)[][][] = [[['권한'], ['쓰는 곳']]];
    for (const s of inp.extraScopes) er.push([[s.scope], [s.why]]);
    body.push(table([4200, 4800], er));
  }
  const extra = steps.filter((s) => s.perms && s.id !== 'scopes');
  if (extra.length) {
    body.push(para([{ t: '작업별로 필요한 권한·역할', b: true }], { keepNext: true }));
    for (const s of extra) body.push(bullet([{ t: `${s.title}: `, b: true }, s.perms || '']));
  }

  // 5. 운영 정보
  body.push(h1('5. 앱 운영 정보'));
  for (const f of inp.facts) body.push(label(f.label, f.value));

  // 6. 인계 확인
  body.push(h1('6. 인계 확인'));
  body.push(
    table(
      [2200, 3400, 3400],
      [
        [[''], ['인계자(넘기는 분)'], ['인수자(받는 분)']],
        [['이름'], [''], ['']],
        [['날짜'], [''], ['']],
        [['서명'], [''], ['']]
      ]
    )
  );

  const sect =
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>';
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<w:body>${body.join('')}${sect}</w:body></w:document>`
  );
}

const FONT = '맑은 고딕';

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${FONT}" w:hAnsi="${FONT}" w:eastAsia="${FONT}" w:cs="${FONT}"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="ko-KR" w:eastAsia="ko-KR"/></w:rPr></w:rPrDefault>` +
  '<w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="160"/></w:pPr><w:rPr><w:b/><w:color w:val="4527A0"/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="320" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="4527A0"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="60"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="23"/><w:szCs w:val="23"/></w:rPr></w:style>' +
  '</w:styles>';

const CONTENT_TYPES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
  '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
  '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
  '</Types>';

const ROOT_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
  '</Relationships>';

const DOC_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
  '</Relationships>';

function coreXml(title: string, by: string, at: Date): string {
  const iso = isNaN(at.getTime()) ? new Date(0).toISOString() : at.toISOString();
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:title>${xmlText(title)}</dc:title><dc:creator>${xmlText(by)}</dc:creator>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${iso.replace(/\.\d+Z$/, 'Z')}</dcterms:created>` +
    '</cp:coreProperties>'
  );
}

/** docx 안 파일들(테스트에서 바로 볼 수 있게 따로) */
export function handoverParts(inp: IHandoverInput): { [path: string]: string } {
  return {
    '[Content_Types].xml': CONTENT_TYPES,
    '_rels/.rels': ROOT_RELS,
    'word/_rels/document.xml.rels': DOC_RELS,
    'word/document.xml': buildHandoverXml(inp),
    'word/styles.xml': STYLES,
    'docProps/core.xml': coreXml(`${inp.appName} 관리자 인수인계 문서(${inp.year}학년도)`, inp.madeBy, inp.madeAt)
  };
}

export function handoverFileName(year: number, at: Date = new Date()): string {
  const p = (n: number): string => (n < 10 ? '0' : '') + n;
  const d = isNaN(at.getTime()) ? '' : ` ${at.getFullYear()}${p(at.getMonth() + 1)}${p(at.getDate())}`;
  return `관리자 인수인계(${year}학년도)${d}.docx`;
}

export async function buildHandoverDocx(inp: IHandoverInput): Promise<Blob> {
  const JSZip = await loadJSZip();
  const zip = new JSZip();
  const parts = handoverParts(inp);
  // [Content_Types].xml을 맨 앞에
  for (const k of Object.keys(parts)) zip.file(k, parts[k]);
  const blob = await zip.generateAsync({ type: 'blob', mimeType: DOCX_TYPE, compression: 'DEFLATE' });
  return blob;
}
