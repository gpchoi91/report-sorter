/**
 * 학생 이름 비교 공통 규칙(8회차 더하기 A).
 *
 * 외국 국적 학생은 나이스·수강 시트에 영문 정식 이름(예: 'MAPLE TESTNAME')으로, 학생 시트에는 부르는 이름(예: '가상학생')으로
 * 적힐 수 있다. 학생 시트 '비고' 칸에 '정식 이름: MAPLE TESTNAME'을 적어 두면 두 이름 가운데 하나만 같아도 같은 학생으로 본다.
 * 화면에는 늘 학생 시트 이름을 보인다.
 *
 * 비교 규칙: 띄어쓰기는 모두 무시, 영문 대소문자 무시, 한글은 모은 꼴(NFC)로 맞춘다.
 * 수강 시트 이름과 학생 시트 이름을 비교하는 곳(분반 조회·보고서 분류·우리 반·세특 부탁·학생 사진 등)은 모두 이 파일을 쓴다.
 */

/** 비고 칸에 적는 머리말 */
export const FORMAL_NAME_LABEL = '정식 이름';

/** 비고에 적는 예(가짜 이름) */
export const FORMAL_NAME_EXAMPLE = `${FORMAL_NAME_LABEL}: MAPLE TESTNAME`;

/** 이름 비교 열쇠: 모은 꼴(NFC), 띄어쓰기 모두 뺌, 영문 소문자 */
export function studentNameKey(v: string | undefined): string {
  const t = String(v || '');
  return (typeof t.normalize === 'function' ? t.normalize('NFC') : t).replace(/\s/g, '').toLowerCase();
}

/** 보이기용으로 다듬은 이름(앞뒤 공백 빼고 여러 칸 띄어쓰기를 한 칸으로) */
export function tidyName(v: string | undefined): string {
  return String(v || '')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * 정식 이름 읽기 규칙(정규식 글). 앱과 실행기 runbook(.NET 정규식)이 같은 규칙을 쓰도록 한 곳에 둔다(9회차 R9F-2).
 * - re: '정식 이름:' 머리말과 같은 줄의 나머지(콜론 뒤 띄어쓰기는 같은 줄만: 콜론 뒤가 비면 다음 줄 글을 정식 이름으로 읽지 않는다)
 * - end: 정식 이름 값이 끝나는 글자(쉼표·세미콜론·가운뎃점 쉼표·빗금·괄호, 전각 포함)
 * - blank: 비어 있음을 뜻하는 값(이름 열쇠 꼴)
 * - letter: 이름이면 하나는 있어야 하는 글자(한글·영문·악센트 영문·가나·한자)
 */
const FORMAL_RE = /정식\s*이름\s*[:：][ \t\u3000]*([^\r\n]*)/;
const FORMAL_END = /[,;，；、/／(（]/;
const FORMAL_LETTER = /[a-z가-힣\u00c0-\u024f\u3040-\u30ff\u3400-\u9fff]/;
export const FORMAL_RULE = {
  re: FORMAL_RE.source,
  end: FORMAL_END.source,
  blank: ['없음', '해당없음', '미정', 'x', 'na', 'none', 'null'],
  letter: FORMAL_LETTER.source
};

/** 비어 있음을 뜻하는 값('-', '없음', '해당 없음', 'X' 등)은 정식 이름으로 보지 않는다 */
function blankFormal(v: string): boolean {
  const k = studentNameKey(v);
  // 글자(한글·영문·한자 등)가 하나도 없으면('-', '—', '...', '?') 이름이 아니다
  return !k || FORMAL_RULE.blank.indexOf(k) >= 0 || !FORMAL_LETTER.test(k);
}

/**
 * 비고 칸에서 정식 이름 읽기: 같은 줄의 '정식 이름:' 뒤 값(쉼표·세미콜론·빗금·괄호·줄바꿈 앞까지).
 * '정식이름', 콜론 앞뒤 띄어쓰기, 전각 콜론(：)·전각 쉼표(，)·전각 세미콜론(；)도 읽는다.
 * 없거나, 값이 비었거나 '-'·'없음'처럼 비어 있음을 뜻하면 undefined(9회차 R9C-2)
 */
export function formalNameFromNote(note: string | undefined): string | undefined {
  const m = FORMAL_RE.exec(String(note || ''));
  if (!m) return undefined;
  const v = tidyName(m[1].split(FORMAL_END)[0]);
  return blankFormal(v) ? undefined : v;
}

/** '정식 이름(여권):'처럼 머리말과 콜론 사이에 다른 글(같은 줄, 20글자까지)이 있는 칸 */
const FORMAL_LABEL_RE = /정식\s*이름[^\r\n:：]{1,20}[:：]/;

/**
 * 비고에 '정식 이름' 칸(머리말과 콜론)이 있는지(값이 비었거나 '없음'이어도, '정식 이름(여권):'처럼 콜론 앞에 다른 글이 있어도 true).
 * '정식 이름 확인 필요'처럼 콜론 없이 말로만 적은 것은 칸이 아니라 false(11회차 R11C-7: 정식 이름을 이어받게)
 */
export function hasFormalLabel(note: string | undefined): boolean {
  const t = String(note || '');
  return FORMAL_RE.test(t) || FORMAL_LABEL_RE.test(t);
}

/**
 * 비고에서 비어 있음을 뜻하는 '정식 이름: 없음'·'정식 이름: -'·'정식 이름:' 토막을 지운 글(10회차 R10C-5·R10F-3).
 * 명단을 올려 정식 이름을 지울 때 비고에 '정식 이름: 없음'이 남아 노란 알림이 늘 뜨지 않게 한다. 값이 있으면 그대로
 */
export function dropBlankFormal(note: string | undefined): string {
  const t = String(note || '');
  const m = FORMAL_RE.exec(t);
  if (!m || formalNameFromNote(t)) return t;
  // 머리말부터 값이 끝나는 곳(쉼표·세미콜론 등은 함께 지움)까지 빼고, 앞뒤 나눔 글자를 다듬는다
  const val = m[1].split(FORMAL_END)[0];
  const end = m.index + m[0].length - m[1].length + val.length;
  const rest = m[1].charAt(val.length);
  const tail = t.slice(end + (rest && FORMAL_END.test(rest) && rest !== '(' && rest !== '（' ? 1 : 0));
  return (t.slice(0, m.index) + tail).replace(/^[\s,;，；、]+|[\s,;，；、]+$/g, '').replace(/([,;，；、])\s*[,;，；、]/g, '$1');
}

/**
 * 비고의 '정식 이름'에서 관리자에게 알릴 것(학생 시트를 읽을 때 노란 막대에 한 줄, 막지 않음):
 * - 'empty': '정식 이름'이라고 적었지만 같은 줄에 읽을 값이 없음('정식 이름:' 뒤가 비었거나 '-'·'없음')
 * - 'comma': 'LIAN, ZHIXUN'처럼 정식 이름 안에 쉼표를 넣은 것 같음(쉼표 앞 한 낱말만 읽힘)
 * - 'label': '정식 이름(여권): …'처럼 '정식 이름'과 콜론 사이에 다른 글이 있어 읽지 않음(10회차 R10C-5)
 * 문제가 없거나 '정식 이름'이 없으면 undefined
 */
export function formalNoteIssue(note: string | undefined): 'empty' | 'comma' | 'label' | undefined {
  const t = String(note || '');
  const m = FORMAL_RE.exec(t);
  if (!m) return FORMAL_LABEL_RE.test(t) ? 'label' : undefined;
  const parts = m[1].split(FORMAL_END);
  const first = tidyName(parts[0]);
  if (blankFormal(first)) return 'empty';
  // 쉼표 앞이 영문 한 낱말이고 쉼표 뒤도 영문 낱말뿐이면 성·이름 사이에 쉼표를 찍은 것으로 본다
  const sep = m[1].charAt(parts[0].length);
  const next = tidyName(parts[1] || '');
  if ((sep === ',' || sep === '，') && /^[A-Za-z\u00c0-\u024f'-]+$/.test(first) && /^[A-Za-z\u00c0-\u024f' -]+$/.test(next)) return 'comma';
  return undefined;
}

/** 학생 시트 한 줄의 이름들(학생 시트 이름 + 비고의 정식 이름) */
export interface INamedStudent {
  name: string;
  /** 학생 시트 비고 칸의 정식 이름(없으면 비움) */
  formalName?: string;
}

/**
 * 글에서 이 이름(대소문자·띄어쓰기·밑줄 차이 무시)이 나오는 곳을 모두 mask로 바꾼다(밖으로 보낼 글에서 정식 이름 가리기).
 * 이름 열쇠가 2글자 미만이면 그대로 둔다
 */
export function maskName(text: string, name: string | undefined, mask: string): string {
  const key = studentNameKey(name);
  if (key.length < 2) return text;
  const skip = (ch: string): boolean => /[\s_]/.test(ch);
  let out = '';
  let i = 0;
  while (i < text.length) {
    let j = i;
    let k = 0;
    if (!skip(text[i])) {
      while (j < text.length && k < key.length) {
        if (skip(text[j])) j++;
        else if (text[j].toLowerCase() === key[k]) {
          j++;
          k++;
        } else break;
      }
    }
    if (k === key.length) {
      out += mask;
      i = j;
    } else {
      out += text[i];
      i++;
    }
  }
  return out;
}

/** 이 학생의 비교 열쇠들(학생 시트 이름, 정식 이름. 빈 것은 뺌) */
export function studentNameKeys(s: INamedStudent | string | undefined): string[] {
  if (!s) return [];
  const list = typeof s === 'string' ? [s] : [s.name, s.formalName];
  const out: string[] = [];
  list.forEach((n) => {
    const k = studentNameKey(n);
    if (k && out.indexOf(k) < 0) out.push(k);
  });
  return out;
}

/**
 * 다른 곳(수강 시트·학적변동·설문·파일 이름 등)에 적힌 이름이 이 학생인가:
 * 학생 시트 이름이나 정식 이름 가운데 하나와 같으면 true. 빈 이름은 false
 */
export function sameStudentName(s: INamedStudent | string | undefined, name: string | undefined): boolean {
  const k = studentNameKey(name);
  return !!k && studentNameKeys(s).indexOf(k) >= 0;
}

/** 두 학생 기록이 이름으로 같은 학생인가(어느 쪽이든 학생 시트 이름·정식 이름 하나가 겹치면) */
export function sameStudentNames(a: INamedStudent | string | undefined, b: INamedStudent | string | undefined): boolean {
  const ka = studentNameKeys(a);
  return studentNameKeys(b).some((k) => ka.indexOf(k) >= 0);
}

/** '이름 다름' 알림 끝에 붙이는 해결 방법(9회차 R9F-8·R9U-10, 10회차 R10U-9: 모든 선생님에게 보이므로 누가 할 일인지 밝힘) */
export const FORMAL_NAME_FIX =
  `외국 이름처럼 일부러 다르게 적은 학생이면 이름을 한쪽에 맞추지 않아도 됩니다. 관리자가 학생 통합 자료 '학생' 시트 비고에 '${FORMAL_NAME_EXAMPLE}'처럼 수강 시트 이름을 적으면 풀립니다. 관리자가 아니면 관리자에게 알려 주세요.`;

/** 양식 '작성 방법'·새 학년도 체크리스트·인수인계 문서에 넣는 비고 적는 법(쉬운 말, 가짜 이름 예) */
export const FORMAL_NAME_HOWTO =
  `외국 이름 학생처럼 나이스·수강 시트에는 정식 이름(예: MAPLE TESTNAME)으로, 학생 시트에는 부르는 이름(예: 가상학생)으로 적히는 학생은 ` +
  `학생 시트 '비고' 칸에 '${FORMAL_NAME_EXAMPLE}'처럼 적습니다. 그러면 다른 곳에 적힌 이름이 둘 중 하나와 같으면 같은 학생으로 보고 ` +
  `계정을 붙이며 '이름 다름' 알림을 띄우지 않습니다. 화면에는 학생 시트 이름이 보입니다. 정식 이름은 콜론 뒤 같은 줄에 적고, ` +
  `정식 이름 안에는 쉼표를 넣지 않습니다(성과 이름 사이는 띄어쓰기). 비고에 다른 글이 있으면 쉼표나 줄바꿈으로 나눠 적습니다. ` +
  `영문 대소문자와 띄어쓰기 차이는 같게 봅니다. 학생 명단 파일을 올릴 때 이름 칸에는 학생 시트 이름(부르는 이름)을 적습니다. ` +
  `나이스 명단처럼 정식 이름을 적어 올려도 지금 학생 시트에서 같은 학생을 찾으면 학생 시트 이름은 그대로 둡니다. ` +
  `올린 파일 비고에 정식 이름이 없으면 지금 학생 시트의 같은 학생 정식 이름을 이어받습니다. ` +
  `정식 이름을 지우려면 학생 시트 비고에서 그 글을 지우거나, 올리는 파일 비고에 '${FORMAL_NAME_LABEL}: 없음'이라고 적습니다.`;
