import {
  IStudent,
  classFolderName,
  classifyPath,
  currentSchoolYear,
  findClassOnly,
  findStudentRefs,
  sanitizeName
} from './classify';
import { parseHomerooms, parseStudents } from './roster';

const roster: IStudent[] = [
  { grade: 1, cls: 4, num: 15, name: '윤승민' },
  { grade: 1, cls: 10, num: 1, name: '강신욱' },
  { grade: 2, cls: 3, num: 7, name: '이진' },
  { grade: 3, cls: 5, num: 2, name: '이진우' }
];

describe('findStudentRefs', () => {
  it('5자리 학번', () => {
    expect(findStudentRefs('10415_윤승민_보고서.hwp')).toEqual([{ grade: 1, cls: 4, num: 15 }]);
    expect(findStudentRefs('보고서(11001).hwpx')).toEqual([{ grade: 1, cls: 10, num: 1 }]);
  });
  it('계정 이메일 26_10415@...', () => {
    expect(findStudentRefs('26_10415@daejin.sen.hs.kr')).toEqual([{ grade: 1, cls: 4, num: 15 }]);
  });
  it('학년-반-번호 표기', () => {
    expect(findStudentRefs('1-4-15 윤승민.hwp')[0]).toEqual({ grade: 1, cls: 4, num: 15 });
    expect(findStudentRefs('1학년4반15번 윤승민.hwp')[0]).toEqual({ grade: 1, cls: 4, num: 15 });
    expect(findStudentRefs('[1학년 4반 15번]윤승민')[0]).toEqual({ grade: 1, cls: 4, num: 15 });
  });
  it('날짜·연도·전화번호는 학번으로 보지 않음', () => {
    expect(findStudentRefs('2026-12-05 보고서.hwp')).toEqual([]);
    expect(findStudentRefs('20261205_보고서.hwp')).toEqual([]);
    expect(findStudentRefs('2026학년도 보고서.hwp')).toEqual([]);
    expect(findStudentRefs('010-1234-5678')).toEqual([]);
  });
  it('전각 숫자', () => {
    expect(findStudentRefs('１０４１５ 보고서')[0]).toEqual({ grade: 1, cls: 4, num: 15 });
  });
});

describe('classifyPath', () => {
  it('학번 → 명단의 학생', () => {
    const r = classifyPath('10415 보고서.hwp', roster);
    expect(r.reason).toBe('id');
    expect(r.student).toEqual(roster[0]);
  });
  it('이름만 있으면 명단 대조 (긴 이름 우선)', () => {
    expect(classifyPath('윤승민 보고서.hwp', roster).student).toEqual(roster[0]);
    const r = classifyPath('이진우_보고서.hwp', roster);
    expect(r.grade).toBe(3);
    expect(r.cls).toBe(5);
  });
  it('zip 안 폴더 이름의 반 표기', () => {
    const r = classifyPath('1학년 4반/보고서.hwp', roster);
    expect(r).toMatchObject({ grade: 1, cls: 4, reason: 'class' });
  });
  it('서로 다른 반이 섞이면 ambiguous', () => {
    expect(classifyPath('10415_20307.hwp', roster).reason).toBe('ambiguous');
  });
  it('못 찾으면 none', () => {
    expect(classifyPath('보고서.hwp', roster).reason).toBe('none');
  });
});

describe('기타', () => {
  it('학년반 폴더 이름', () => {
    expect(classFolderName({ grade: 1, cls: 4, teacherName: '최기쁨' })).toBe('104(최기쁨)');
    expect(classFolderName({ grade: 3, cls: 11, teacherName: '김세연' })).toBe('311(김세연)');
  });
  it('학년도', () => {
    expect(currentSchoolYear(new Date(2026, 11, 5))).toBe(2026);
    expect(currentSchoolYear(new Date(2027, 1, 20))).toBe(2026);
    expect(currentSchoolYear(new Date(2027, 2, 2))).toBe(2027);
  });
  it('반만 적힌 표기', () => {
    expect(findClassOnly('2학년 3반 제출')).toEqual({ grade: 2, cls: 3 });
    expect(findClassOnly('104반')).toEqual({ grade: 1, cls: 4 });
  });
  it('이름 정리', () => {
    expect(sanitizeName('과학: 탐구/보고서?')).toBe('과학 탐구 보고서');
  });
});

describe('roster', () => {
  it('담임 명단 시트', () => {
    const rows = [
      ['담임 명단 — 학년·반별 담임 교사'],
      [],
      ['학년', '반', '담임', '담임 이메일', '재학'],
      [1, 4, '최기쁨', 't077@daejin.sen.hs.kr', '27명'],
      [3, 11, '김세연', '', '11명'],
      ['합계', '', '', '', '758명']
    ];
    expect(parseHomerooms(rows)).toEqual([
      { grade: 1, cls: 4, teacherName: '최기쁨', teacherEmail: 't077@daejin.sen.hs.kr' },
      { grade: 3, cls: 11, teacherName: '김세연', teacherEmail: undefined }
    ]);
  });
  it('계정 시트', () => {
    const rows = [
      ['표시 이름', '학년', '반', '번호', '이름', '계정', '계정 확인사항', '1학년'],
      ['', '', '', '', '', ''],
      ['[1학년 1반 1번]강민규', 1, 1, 1, '강민규', '26_10101@daejin.sen.hs.kr', '', '반']
    ];
    expect(parseStudents(rows)).toEqual([
      { grade: 1, cls: 1, num: 1, name: '강민규', email: '26_10101@daejin.sen.hs.kr' }
    ]);
  });
});

import { GraphError, isStatus } from './graph';
describe('GraphError', () => {
  it('ES5 컴파일에서도 instanceof와 상태 판별이 동작', () => {
    const e = new GraphError(404, 'not found');
    expect(e instanceof GraphError).toBe(true);
    expect(isStatus(e, 404)).toBe(true);
    expect(isStatus(new Error('x'), 404)).toBe(false);
  });
});

import { isBinary, toArrayBuffer } from './graph';
describe('이진 데이터 판별 (엑셀 업로드가 JSON으로 바뀌던 버그)', () => {
  it('Uint8Array/Buffer도 이진으로 보고 ArrayBuffer로 바꾼다', () => {
    const u = new Uint8Array([1, 2, 3, 4]).subarray(1, 3);
    expect(isBinary(u)).toBe(true);
    expect(isBinary(new ArrayBuffer(2))).toBe(true);
    expect(isBinary({ a: 1 })).toBe(false);
    const ab = toArrayBuffer(u);
    expect(Array.from(new Uint8Array(ab))).toEqual([2, 3]);
  });
});

import { similarNames } from './history';
import { buildChatHtml } from './processor';

describe('similarNames', () => {
  const known = ['과학 탐구 보고서', '독서 감상문', '진로 활동'];
  it('띄어쓰기만 다른 이름을 찾는다', () => {
    expect(similarNames('과학탐구보고서', known)).toEqual(['과학 탐구 보고서']);
  });
  it('똑같은 이름은 경고하지 않는다', () => {
    expect(similarNames('독서 감상문', known)).toEqual([]);
  });
  it('한두 글자 다른 이름을 찾는다', () => {
    expect(similarNames('독서 감상글', known)).toEqual(['독서 감상문']);
  });
  it('관계없는 이름은 무시한다', () => {
    expect(similarNames('수학 과제', known)).toEqual([]);
  });
});

describe('buildChatHtml', () => {
  it('입력을 이스케이프하고 메모를 넣는다', () => {
    const h = buildChatHtml({
      classLabel: '1학년 4반',
      uploader: '김',
      sections: [{ activity: '<b>x</b>', fileCount: 2, students: ['10415 홍길동'] }],
      note: '참고\n부탁'
    });
    expect(h).toContain('&lt;b&gt;x&lt;/b&gt;');
    expect(h).toContain('참고<br>부탁');
    expect(h).not.toContain('보고서 폴더 열기');
  });
});

import { shortName, classifyPath as cp2 } from './classify';
describe('shortName / 폴더 경로', () => {
  it('부서 표기를 뗀다', () => {
    expect(shortName('최기쁨(교육정보부/홈페이지, 구글계정/3501)')).toBe('최기쁨');
    expect(shortName('김선생')).toBe('김선생');
  });
  it('폴더 이름의 반 표기로 반을 찾는다', () => {
    const r = cp2('보고서/1학년 4반/아무개.hwp', []);
    expect([r.grade, r.cls, r.reason]).toEqual([1, 4, 'class']);
  });
  it('앱 링크를 채팅에 넣는다', () => {
    const h = buildChatHtml({ classLabel: 'b', uploader: '최기쁨(교육정보부)', sections: [{ activity: 'a', fileCount: 1, students: [] }], appLink: 'https://x/y' });
    expect(h).toContain('href="https://x/y"');
    expect(h).toContain('담당: 최기쁨 선생님');
  });
});

describe('여러 활동 채팅', () => {
  it('활동 두 개를 한 메시지에 모은다', () => {
    const h = buildChatHtml({
      classLabel: '1학년 4반',
      uploader: '김',
      sections: [
        { activity: '독서', fileCount: 1, students: ['10401 홍길동'], folderUrl: 'https://f/1' },
        { activity: '과학', fileCount: 2, students: [] }
      ]
    });
    expect(h).toContain('2건');
    expect(h).toContain('1. <b>[독서]</b>');
    expect(h).toContain('2. <b>[과학]</b>');
  });
});
