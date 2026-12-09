// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체(1.62.0 반 파일 확인용)
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

import { IStudent, sanitizeName } from './classify';
import { answerCols, checkLines, checkText, classWorkbook, findTable, identify, missingText, outsideResponses, parseResponses, summarize, surveyChatHtml, tidyCell, timeValue, pct } from './survey';
import { cellText, loadExcelJS } from './excelSplit';

const roster: IStudent[] = [
  { grade: 1, cls: 1, num: 1, name: '김가람', email: '26_10101@school.kr' },
  { grade: 1, cls: 1, num: 2, name: '이나래', email: '26_10102@school.kr' },
  { grade: 1, cls: 1, num: 3, name: '박다온', email: '26_10103@school.kr' },
  { grade: 1, cls: 2, num: 1, name: '최라온' },
  { grade: 2, cls: 1, num: 1, name: '한바다', email: '25_20101@school.kr' },
  { grade: 2, cls: 1, num: 2, name: '한바다' } // 동명이인
];
const HEAD = ['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '학번', '질문'];
const tbl = (rows: string[][], header: string[] = HEAD): { name: string; rows: string[][] }[] => [{ name: 'S', rows: [header, ...rows] }];
const parse = (rows: string[][], header: string[] = HEAD): ReturnType<typeof parseResponses> => parseResponses(findTable(tbl(rows, header))!, roster);

describe('설문 결과 모으기: 오류 상황', () => {
  it('P01 헤더만 있고 응답 0개: findTable은 rows가 빈 표를 돌려줌(화면은 "응답이 아직 없다"로 안내)', () => {
    const t = findTable(tbl([]));
    expect(t).toBeDefined();
    expect(t!.rows.length).toBe(0);
  });
  it('P02 열 이름 바뀜(영문 Forms): Email/Name/Completion time 인식', () => {
    const h = ['ID', 'Start time', 'Completion time', 'Email', 'Name', 'Q'];
    const p = parse([['1', '', '', '26_10101@school.kr', '김가람', 'a']], h);
    expect(p.cols).toEqual({ email: 3, name: 4, id: -1, time: 2 });
    expect(p.matched.length).toBe(1);
  });
  it('P03 이름 열이 "성함"·"응답자 이름"이어도 이름 칸으로 찾음', () => {
    const p = parse([['1', '', '', 'anonymous', '김가람', '']], ['ID', '시작 시간', '완료 시간', '전자 메일', '성함', '질문']);
    expect(p.cols.name).toBe(4);
    expect(p.matched.length).toBe(1);
    expect(parse([], ['ID', '응답자 이름', '질문']).cols.name).toBe(1);
  });
  it('P04 명단에 없는 학번(오타)이면 이름·메일로 다시 찾음, 그래도 없으면 명단에 없는 응답', () => {
    const p = parse([['1', '', '', 'anonymous', '이나래', '10199', 'x']]);
    expect(p.matched.length).toBe(1);
    expect((p.matched[0].student as IStudent).name).toBe('이나래');
    expect(p.matched[0].how).toBe('name');
    const q = parse([['1', '', '', 'anonymous', '모르는 학생', '10199', 'x']]);
    expect(q.matched.length).toBe(1);
    expect(q.matched[0].outside).toBe(true);
    expect(outsideResponses(q).length).toBe(1);
  });
  it('P05 학번이 다른 학생 것이고 이름이 다르면 셈에서 빼고 확인 필요로', () => {
    const p = parse([
      ['1', '', '', 'anonymous', '이나래', '10101', 'x'],
      ['2', '', '', '26_10101@school.kr', '김가람', '', 'y']
    ]);
    expect(p.mismatched.length).toBe(1);
    expect(p.mismatched[0].mismatch).toContain('김가람');
    expect(p.mismatched[0].mismatch).toContain('이나래');
    // 김가람 본인 응답을 덮어쓰지 않음
    expect(p.matched.map((r) => r.row[6])).toEqual(['y']);
    expect(p.duplicates.length).toBe(0);
    // 이름에 학번이 붙어 있어도 같은 학생
    expect(parse([['1', '', '', 'anonymous', '김가람(10101)', '10101', 'x']]).mismatched.length).toBe(0);
  });
  it('P06 명단에 없는 학번 응답은 반 응답으로 세지 않고, 명단에 없는 반은 목록에서 뺌', () => {
    const p = parse([
      ['1', '', '', '26_10101@school.kr', '', '', 'x'],
      ['2', '', '', '26_10102@school.kr', '', '', 'x'],
      ['3', '', '', '26_10103@school.kr', '', '', 'x'],
      ['4', '', '', 'anonymous', '', '10104', 'x']
    ]);
    const s = summarize(p, roster, [], [1]);
    const c = s.find((x) => x.grade === 1 && x.cls === 1)!;
    expect(c.responses.length).toBe(3);
    expect(c.total).toBe(3);
    expect(outsideResponses(p).length).toBe(1);
    const q = parse([['1', '', '', 'anonymous', '', '10501', 'x']]);
    expect(summarize(q, roster, [], [1]).some((x) => x.cls === 5)).toBe(false);
  });
  it('P07 선생님 메일에 5자리 숫자가 들어 있어도(kim10234@) 학생으로 보지 않음', () => {
    const r = identify(['1', '', '', 'kim10234@school.kr', '김선생', '', ''], parse([]).cols, roster);
    expect(r.student).toBeUndefined();
  });
  it('P07b 학교 계정 모양(26_10201@학교 도메인)이면 메일 속 학번으로 찾음', () => {
    const r = identify(['1', '', '', '26_10201@school.kr', '', '', ''], parse([]).cols, roster);
    expect(r.student && (r.student as IStudent).name).toBe('최라온');
  });
  it('P08 외부 도메인 메일은 앞부분이 학생 계정과 같아도 학생으로 세지 않음', () => {
    const p = parse([['1', '', '', '26_10101@gmail.com', '', '', 'x']]);
    expect(p.matched.length).toBe(0);
  });
  it('P09 같은 학생 여러 번: 완료 시간이 가장 늦은 응답을 채택(시간이 없으면 아래 줄)', () => {
    const p = parse([
      ['2', '', '2026-12-02 10:00', '26_10101@school.kr', '김가람', '', '새 답'],
      ['1', '', '2026-12-01 10:00', '26_10101@school.kr', '김가람', '', '옛 답']
    ]);
    expect(p.matched[0].row[6]).toBe('새 답');
    expect(p.duplicates.map((r) => r.row[6])).toEqual(['옛 답']);
    const q = parse([
      ['1', '', '', '26_10101@school.kr', '김가람', '', '앞'],
      ['2', '', '', '26_10101@school.kr', '김가람', '', '뒤']
    ]);
    expect(q.matched[0].row[6]).toBe('뒤');
  });
  it('P09b 완료 시간 글자 읽기', () => {
    expect(timeValue('2026-12-01 08:03')).toBe(Date.UTC(2026, 11, 1, 8, 3));
    expect(timeValue('2026. 12. 7. 오후 3:12')).toBe(Date.UTC(2026, 11, 7, 15, 12));
    expect(timeValue('2026. 12. 7. 오전 12:05')).toBe(Date.UTC(2026, 11, 7, 0, 5));
    expect(timeValue('12/7/2026 3:12:00 PM')).toBe(Date.UTC(2026, 11, 7, 15, 12));
    expect(timeValue('2026-12-07')).toBe(Date.UTC(2026, 11, 7));
    expect(timeValue('어제')).toBeUndefined();
  });
  it('P10 동명이인(명단에 같은 이름 2명)·메일 없음 → 확인 못 한 응답으로', () => {
    const p = parse([['1', '', '', 'anonymous', '한바다', '', 'x']]);
    expect(p.unknown.length).toBe(1);
  });
  it('P11 이름 NFD(맥)·영문 대소문자·공백', () => {
    const p = parse([['1', '', '', 'anonymous', '김가람'.normalize('NFD'), '', 'x']]);
    expect(p.matched.length).toBe(1);
    const en: IStudent[] = [{ grade: 1, cls: 1, num: 1, name: 'John Kim' }];
    expect(parseResponses(findTable(tbl([['1', '', '', '', 'JOHN  KIM', '', 'x']]))!, en).matched.length).toBe(1);
  });
  it('P12 빈 응답(이름·메일만 있고 답 칸이 모두 비어 있음)도 응답으로 셈(현재 정책, 관리자 결정 대기)', () => {
    const p = parse([['1', '', '', '26_10101@school.kr', '김가람', '', '']]);
    expect(p.matched.length).toBe(1); // 현재 동작
  });
  it('P13 완전 빈 줄만 있는 응답은 건너뜀, ID만 있는 줄은 확인 못 한 응답', () => {
    const t = findTable(tbl([['', '', '', '', '', '', ''], ['3', '', '', '', '', '', '']]))!;
    expect(t.rows.length).toBe(1);
  });
  it('P14 수천 행(8000행)에서 분석 시간', () => {
    const rows: string[][] = [];
    for (let i = 0; i < 8000; i++) rows.push([String(i), '', '', `26_${10000 + (i % 3) + 101}@school.kr`, '김가람', '', 'x' + i]);
    const big: IStudent[] = [];
    for (let c = 1; c <= 12; c++) for (let n = 1; n <= 35; n++) big.push({ grade: 1, cls: c, num: n, name: `학생${c}-${n}`, email: `26_1${String(c).padStart(2, '0')}${String(n).padStart(2, '0')}@school.kr` });
    const t0 = Date.now();
    const p = parseResponses(findTable(tbl(rows))!, big);
    summarize(p, big, [], [1]);
    expect(Date.now() - t0).toBeLessThan(3000);
  });
  it('P15 날짜 서식: ISO·텍스트·초 포함·시간대', () => {
    expect(tidyCell('2026-12-07T09:12:33.000Z')).toBe('2026-12-07 09:12');
    expect(tidyCell('2026. 12. 7. 오후 3:12')).toBe('2026. 12. 7. 오후 3:12');
    expect(cellText(new Date(Date.UTC(2026, 11, 7, 0, 0, 0)))).toBe('2026-12-07'); // 자정은 시간 생략
    expect(cellText(new Date(Date.UTC(2026, 11, 7, 15, 5, 59)))).toBe('2026-12-07 15:05');
  });
  it('P16 설문 이름이 특수문자뿐이면 sanitize 결과가 빈 문자열(화면에서 보내기를 막음)', () => {
    expect(sanitizeName('???')).toBe('');
    expect(sanitizeName('..')).toBe('');
  });
  it('P17 설문 이름 "A/B" 와 "A B" 는 같은 이름이 됨(현재 동작)', () => {
    expect(sanitizeName('A/B')).toBe(sanitizeName('A B'));
  });
  it('P18 대상 학년을 해제하면 그 학년 반은 응답이 있어도 목록에서 빠짐', () => {
    const p = parse([['1', '', '', '25_20101@school.kr', '한바다', '', 'x']]);
    const s = summarize(p, roster, [], [1]);
    expect(s.some((x) => x.grade === 2)).toBe(false);
  });
  it('P19 응답이 하나도 확인 안 될 때 grades=[]·반 목록 0', () => {
    const p = parse([['1', '', '', 'anonymous', '모름', '', 'x']]);
    expect(summarize(p, roster, [], []).length).toBe(0);
    expect(pct(0, 0)).toBe(0);
  });
  it('P23 채팅 HTML 이스케이프·긴 미응답', () => {
    const p = parse([]);
    const s = summarize(p, roster, [], [1]);
    const h = surveyChatHtml({ title: '<b>"x"</b>', s: s[0], sender: '홍', withMissing: true, note: '<script>', appName: 'A' });
    expect(h).not.toContain('<script>');
    expect(h).not.toContain('<b>"x"');
  });
  it('P24 다른 시트에 응답이 있고 첫 시트는 요약(헤더 점수 동률)', () => {
    const t = findTable([
      { name: '요약', rows: [['이름', '횟수'], ['김', '3']] },
      { name: '응답', rows: [HEAD, ['1', '', '', 'a@b', '김', '', 'x']] }
    ])!;
    expect(t.sheet).toBe('응답');
  });
});

describe('1회차 검토 반영(B팀): 설문', () => {
  it('C7 학번은 맞고 이름만 다른 응답의 학생은 미응답이 아니라 확인 필요로 따로', () => {
    const p = parse([
      ['1', '', '', 'anonymous', '가람', '10101', 'x'], // 성 빼고 씀 → 확인 필요
      ['2', '', '', '26_10102@school.kr', '', '', 'x']
    ]);
    const c = summarize(p, roster, [], [1]).find((x) => x.grade === 1 && x.cls === 1)!;
    expect(c.responses.length).toBe(1);
    expect(c.check.map((s) => s.name)).toEqual(['김가람']);
    expect(c.missing.map((s) => s.name)).toEqual(['박다온']);
    const h = surveyChatHtml({ title: 't', s: c, sender: '홍', withMissing: true, appName: 'A' });
    expect(h).toContain('확인 필요 1명');
    expect(h).toContain('김가람');
    expect(h).toContain('아직 응답하지 않은 학생 1명');
  });
  it('C7 확인 필요 학생이 따로 정상 응답도 냈으면 응답으로 센다', () => {
    const p = parse([
      ['1', '', '', 'anonymous', '가람', '10101', 'x'],
      ['2', '', '', '26_10101@school.kr', '', '', 'x']
    ]);
    const c = summarize(p, roster, [], [1]).find((x) => x.grade === 1 && x.cls === 1)!;
    expect(c.check.length).toBe(0);
    expect(c.responses.length).toBe(1);
  });
  it('D8 missingText는 50명까지 이름을 모두 보인다', () => {
    const many = Array.from({ length: 51 }, (_, i) => ({ grade: 1, cls: 1, num: i + 1, name: `학생${i + 1}` }));
    expect(missingText(many.slice(0, 50))).not.toContain('외');
    expect(missingText(many)).toContain('외 1명');
  });
});

describe('2회차 검토 반영(B팀): 설문', () => {
  it('C10 확인 필요 학생을 담임께 보낼 때 그 응답의 이름 칸 글도 함께', () => {
    const p = parse([
      ['1', '', '', 'anonymous', '이나래', '10101', 'x'],
      ['2', '', '', '26_10102@school.kr', '', '', 'x']
    ]);
    const c = summarize(p, roster, [], [1]).find((x) => x.grade === 1 && x.cls === 1)!;
    expect(checkText(c)).toBe('학번 10101 김가람 — 이름 칸: 이나래');
    const h = surveyChatHtml({ title: 't', s: c, sender: '홍', withMissing: true, appName: 'A' });
    expect(h).toContain('학번 10101 김가람 — 이름 칸: 이나래');
    expect(h).toContain('다른 학생이 학번을 잘못 썼는지');
  });
});

describe('3회차 검토 반영(B팀): 설문 확인 필요 줄', () => {
  it('D 한 사람씩 한 줄, 번호 표기는 10102 한 가지', () => {
    const p = parse([
      ['1', '', '', 'anonymous', '이나래', '10101', 'x'],
      ['2', '', '', 'anonymous', '박다온', '10102', 'x']
    ]);
    expect(p.mismatched.map((r) => r.mismatch)).toEqual(["학번 10101(김가람 학생)인데 이름 칸은 '이나래'입니다.", "학번 10102(이나래 학생)인데 이름 칸은 '박다온'입니다."]);
    const c = summarize(p, roster, [], [1]).find((x) => x.grade === 1 && x.cls === 1)!;
    expect(checkLines(c)).toEqual(['학번 10101 김가람 — 이름 칸: 이나래', '학번 10102 이나래 — 이름 칸: 박다온']);
    const h = surveyChatHtml({ title: 't', s: c, sender: '홍', withMissing: true, appName: 'A' });
    expect(h).toContain('· 학번 10101 김가람 — 이름 칸: 이나래<br>· 학번 10102 이나래 — 이름 칸: 박다온<br>');
    expect(h).not.toMatch(/\d-\d-\d/);
  });
});

describe('1.62.0: 설문 반 파일은 번호·이름과 답만', () => {
  const sheetRows = async (buf: ArrayBuffer): Promise<{ [name: string]: string[][] }> => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    const out: { [name: string]: string[][] } = {};
    wb.worksheets.forEach((ws) => {
      const rows: string[][] = [];
      ws.eachRow((r) => {
        const vals: string[] = [];
        for (let i = 1; i <= ws.columnCount; i++) vals.push(cellText(r.getCell(i).value));
        rows.push(vals);
      });
      out[ws.name] = rows;
    });
    return out;
  };

  it('answerCols: ID·시간·메일·이름·학번·퀴즈 채점 열은 빼고 질문 답 열만', () => {
    expect(answerCols(HEAD)).toEqual([6]);
    expect(answerCols(['ID', 'Start time', 'Completion time', 'Email', 'Name', 'Last modified time', 'Total points', '희망 진로', '포인트 - 희망 진로', '좋아하는 과목'])).toEqual([7, 9]);
    expect(answerCols(['ID', '응답자 이름', '학생 학번', '하고 싶은 말'])).toEqual([3]);
    // 2회차 C11: Forms·Google 설문 메타 열 6개
    expect(answerCols(['Student ID', 'Full name', '타임스탬프', '이메일 주소', 'Timestamp', 'Email address', '하고 싶은 말'])).toEqual([6]);
    expect(answerCols(['학생 ID를 쓰는 이유', '이메일 주소 확인 방법'])).toEqual([0, 1]);
  });

  it('answerCols(1.62 I4): 메타 열은 제목 전체 일치로만, 이름·학번이 들어간 질문은 남긴다', () => {
    // 이름 열이 없을 때 '이름'이 든 짧은 제목을 이름 열로 보는 대체 규칙으로 질문을 빼지 않는다
    expect(answerCols(['ID', '전자 메일', '좋아하는 작가 이름', '하고 싶은 말'])).toEqual([2, 3]);
    expect(answerCols(['ID', '이름', '학번', '학번을 쓰는 이유', '완료 시간에 대한 의견'])).toEqual([3, 4]);
    // 공백·대소문자 무시, 전체 일치
    expect(answerCols([' id ', 'START  TIME', 'completion time', 'Last Modified Time', 'EMAIL', 'name', '학번(5자리)', '마지막 수정 시간', '퀴즈 피드백', '총점', '질문'])).toEqual([10]);
    expect(answerCols(['이메일 주소를 쓰는 까닭', '응답자 이메일'])).toEqual([0]);
  });

  it('응답·미응답·확인 필요 시트 모두 메타 열과 계정이 없다', async () => {
    const p = parse([
      ['1', '2026-12-01 08:00', '2026-12-01 08:03', '26_10101@school.kr', '김가람', '10101', '예'],
      ['2', '', '', 'anonymous', '박다온', '10102', '아니오']
    ]);
    const c = summarize(p, roster, [], [1]).find((x) => x.grade === 1 && x.cls === 1)!;
    const rows = await sheetRows(await classWorkbook('t', p.table.header, c));
    expect(rows['응답'][0]).toEqual(['번호', '이름', '질문']);
    expect(rows['응답'][1]).toEqual(['1', '김가람', '예']);
    expect(rows['미응답'][0]).toEqual(['번호', '이름']);
    expect(rows['미응답'][1]).toEqual(['3', '박다온']);
    expect(rows['확인 필요'][0]).toEqual(['번호', '이름(명단)', '이름 칸에 적힌 글', '까닭', '질문']);
    expect(rows['확인 필요'][1][0]).toBe('2');
    expect(rows['확인 필요'][1][2]).toBe('박다온');
    expect(rows['확인 필요'][1][4]).toBe('아니오');
    const all = JSON.stringify(rows);
    expect(all).not.toContain('@school.kr');
    expect(all).not.toContain('10101');
    expect(all).not.toContain('2026-12-01');
  });
});
