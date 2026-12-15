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
 * 비고 칸에서 정식 이름 읽기: '정식 이름:' 뒤 값(쉼표·세미콜론·줄바꿈 앞까지).
 * '정식이름', 콜론 앞뒤 띄어쓰기, 전각 콜론(：)·전각 쉼표(，)·전각 세미콜론(；)도 읽는다. 없으면 undefined
 */
export function formalNameFromNote(note: string | undefined): string | undefined {
  const t = String(note || '');
  const m = /정식\s*이름\s*[:：]\s*([^,;，；、\r\n]*)/.exec(t);
  if (!m) return undefined;
  const v = tidyName(m[1]);
  return studentNameKey(v) ? v : undefined;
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

/** 양식 '작성 방법'·새 학년도 체크리스트·인수인계 문서에 넣는 비고 적는 법(쉬운 말, 가짜 이름 예) */
export const FORMAL_NAME_HOWTO =
  `외국 이름 학생처럼 나이스·수강 시트에는 정식 이름(예: MAPLE TESTNAME)으로, 학생 시트에는 부르는 이름(예: 가상학생)으로 적히는 학생은 ` +
  `학생 시트 '비고' 칸에 '${FORMAL_NAME_EXAMPLE}'처럼 적습니다. 그러면 수강 시트 성명이 둘 중 하나와 같으면 같은 학생으로 보고 ` +
  `계정을 붙이며 '이름 다름' 알림을 띄우지 않습니다. 화면에는 학생 시트 이름이 보입니다. 비고에 다른 글이 있으면 쉼표나 줄바꿈으로 나눠 적습니다. ` +
  `영문 대소문자와 띄어쓰기 차이는 같게 봅니다.`;
