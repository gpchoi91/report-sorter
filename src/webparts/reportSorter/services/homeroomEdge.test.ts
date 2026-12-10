import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

import { Graph, GraphError, IDriveItem, friendlyError } from './graph';
import { IHomeroom, toStudentId } from './classify';
import { pickClassFolder, classFolderPath, sameClassFolders, folderTeacher, isYearBoundary, rosterMismatches } from './classFolder';
import { activityKey, findLogHeader, normStudentId } from './activities';
import { buildZip, loadJSZip } from './zip';
import { myClasses } from './config';
import * as fs from 'fs';
import * as path from 'path';

const hr: IHomeroom = { grade: 1, cls: 4, teacherName: '최기쁨' };

/** 가짜 Graph: 폴더 트리 {경로: 자식[]} 와 파일 내용 */
function fakeGraph(tree: Record<string, IDriveItem[]>, files: Record<string, ArrayBuffer | Error> = {}): Graph {
  const byPath: Record<string, IDriveItem> = {};
  Object.keys(tree).forEach((p) => (byPath[p] = { id: `id:${p}`, name: p.split('/').pop() as string, webUrl: `https://x/${p}`, folder: {} } as IDriveItem));
  Object.keys(tree).forEach((p) => tree[p].forEach((c) => (byPath[`${p}/${c.name}`] = byPath[`${p}/${c.name}`] || c)));
  return {
    getItemByPath: async (_d: string, p: string) => byPath[p],
    listChildren: async (_d: string, id: string) => tree[id.replace(/^id:/, '')] || [],
    downloadItem: async (it: IDriveItem) => {
      const f = files[it.id];
      if (f instanceof Error) throw f;
      if (!f) throw new GraphError(404, 'itemNotFound');
      return f;
    }
  } as unknown as Graph;
}
const folder = (name: string): IDriveItem => ({ id: `id:${name}`, name, webUrl: `https://x/${name}`, folder: { childCount: 0 } } as IDriveItem);

function blobBuf(b: Blob): Promise<ArrayBuffer> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result as ArrayBuffer);
    r.onerror = () => reject(r.error);
    r.readAsArrayBuffer(b);
  });
}

describe('homeroom: 폴더 선택', () => {
  it('H01 담임이 바뀐 반: 옛 폴더가 둘 이상이면 이름순 마지막 하나만 쓴다(나머지 보고서는 안 보임)', () => {
    const picked = pickClassFolder(['104(가나다)', '104(최기쁨2)', '104(마바사)'], { ...hr, teacherName: '새담임' });
    // 현재 동작 기록: 가나다순 마지막 = '104(최기쁨2)' -- 가장 최근(활동이 많은) 폴더가 아닐 수 있다
    expect(picked).toBe('104(최기쁨2)');
  });
  it('H02 지난 학년도: 담임이 바뀌었으면 옛 이름 폴더로 이어 쓰지 않는다(화면은 다른 폴더를 따로 안내)', async () => {
    const root = 'R-H02';
    const g = fakeGraph({ [`${root}/2025학년도`]: [folder('104(옛담임)')] });
    (g as unknown as { getItemByPath: unknown }).getItemByPath = async (_d: string, p: string) =>
      p === `${root}/2025학년도` ? ({ id: `id:${root}/2025학년도`, name: '2025학년도', folder: {} } as IDriveItem) : undefined;
    const p = await classFolderPath(g, 'd', root, 2025, hr);
    expect(p.endsWith('104(최기쁨)')).toBe(true); // 존재하지 않는 폴더 -> 화면은 같은 반의 다른 폴더 링크를 안내
  });
  it('H03 같은 반 번호의 다른 폴더를 찾아 화면에서 안내할 수 있다(지난 학년도는 이어 쓰지 않음)', () => {
    const names = ['104(옛담임)', '105(남)', '1040', '104(가)'];
    expect(sameClassFolders(names, hr)).toEqual(['104(가)', '104(옛담임)']);
    expect(pickClassFolder(['104(옛담임)'], hr, false)).toBe('104(최기쁨)');
  });
});

describe('homeroom: 오류 문구·학번 형식·참여기록 머리글', () => {
  // (참고) 참여기록 엑셀 파싱 상황(열 순서·머리글 다름·깨진 파일 등)은 jest에서 ExcelJS를 못 불러와 미리보기에서 확인했다.
  it('H08 Graph 오류의 영어 원문은 한국어 안내로 바뀐다(423 잠김, 500 등)', () => {
    const locked = friendlyError(new GraphError(423, 'The resource you are attempting to access is locked'));
    expect(locked).toMatch(/잠겨/);
    expect(locked).not.toMatch(/resource/);
    const boom = friendlyError(new GraphError(500, 'boom'));
    expect(boom).toMatch(/[가-힣]/);
    expect(boom).not.toMatch(/boom/);
    expect(friendlyError(new GraphError(400, 'Invalid request'))).not.toMatch(/Invalid/);
    // 앱이 만든 한국어 문구는 그대로
    expect(friendlyError(new GraphError(409, '그사이 바뀌었습니다'))).toBe('그사이 바뀌었습니다');
  });
  it('H08b friendlyError는 423을 올바르게 안내한다', () => {
    expect(friendlyError(new GraphError(423, 'locked'))).toMatch(/잠겨/);
  });
  it('H09 학번 "1-4-15"/"10415.0"/"1학년 4반 15번"도 같은 학생으로 맞춘다', () => {
    const want = toStudentId({ grade: 1, cls: 4, num: 15 });
    expect(normStudentId('10415')).toBe(want);
    expect(normStudentId(' 10415 ')).toBe(want);
    expect(normStudentId('1-4-15')).toBe(want);
    expect(normStudentId('10415.0')).toBe(want);
    expect(normStudentId('1학년 4반 15번')).toBe(want);
    expect(normStudentId('3-2-1')).toBe('30201');
    expect(normStudentId('30201.0')).toBe('30201');
    expect(normStudentId('')).toBe('');
  });
  it('H10 띄어쓰기만 다른 활동명은 같은 활동으로 묶는다', () => {
    expect(activityKey('활 동1')).toBe(activityKey('활동1'));
    expect(activityKey('활동1 ')).toBe(activityKey('활동1'));
    expect(activityKey('활동1')).not.toBe(activityKey('활동2'));
  });
  it('H11 참여기록 머리글: 제목 행이 끼어 있어도 찾고, 열 순서가 달라도 이름으로 찾는다', () => {
    const head = ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'];
    expect(findLogHeader([head, ['10415', '홍', '봉사']])).toEqual({ row: 1, col: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11] });
    const t = findLogHeader([['104 참여기록'], [], ['이름', '활동 명', '학번']]);
    expect(t && t.row).toBe(3);
    expect(t && t.col.slice(0, 4)).toEqual([3, 1, 2, -1]);
  });
  it('H12 참여기록 머리글: 필수 열(학번·활동명)이 없으면 찾지 못한 것으로 알린다', () => {
    expect(findLogHeader([['학번', '이름', '활동']])).toBeUndefined();
    expect(findLogHeader([['10415', '홍', '봉사']])).toBeUndefined();
  });
});

describe('homeroom: 다운로드', () => {
  it('H13 downloadUrl fetch가 네트워크 예외(CORS·끊김)를 던져도 Graph API로 대체해야 한다', async () => {
    const calls: string[] = [];
    const g = new Graph({ getToken: async () => 't' });
    (global as unknown as { fetch: unknown }).fetch = async (u: string) => {
      calls.push(u);
      if (u.indexOf('dl.example') >= 0) throw new TypeError('Failed to fetch');
      // jsdom에는 Response가 없어 필요한 부분만 흉내 낸다
      return {
        ok: true,
        status: 200,
        statusText: 'OK',
        headers: { get: (h: string) => (h.toLowerCase() === 'content-type' ? 'application/octet-stream' : null) },
        arrayBuffer: async () => new Uint8Array([1, 2, 3]).buffer
      };
    };
    const it = { id: 'a', name: 'a.hwp', '@microsoft.graph.downloadUrl': 'https://dl.example/a' } as unknown as IDriveItem;
    const buf = await g.downloadItem(it, 'd');
    expect(buf.byteLength).toBe(3);
    expect(calls.length).toBe(2);
    expect(calls[1]).toMatch(/\/drives\/d\/items\/a\/content/);
  });
  it('H14 한글·NFD 이름과 큰 파일 zip 라운드트립, 이름 충돌(대소문자·NFC/NFD)', async () => {
    const nfd = '보고서.hwp'.normalize('NFD');
    const nfc = '보고서.hwp'.normalize('NFC');
    const blob = await buildZip([
      { path: `봉사/${nfd}`, data: new Uint8Array([1]).buffer },
      { path: `봉사/${nfc}`, data: new Uint8Array([2]).buffer }
    ]);
    const JSZip = await loadJSZip();
    const z = await JSZip.loadAsync(await blobBuf(blob));
    // SharePoint는 같은 폴더에 NFC/NFD 둘 다 있을 수 있다 -> 현재 둘 다 남는다
    expect(Object.keys(z.files).filter((k) => !z.files[k].dir).length).toBe(2);
  });
  it('H15 (현재 동작 기록) 같은 경로 파일이 두 번 들어가면 하나가 덮어써진다(SharePoint는 한 폴더 안 이름이 유일해 실제로는 안 생김)', async () => {
    const blob = await buildZip([
      { path: 'a/x.hwp', data: new Uint8Array([1]).buffer },
      { path: 'a/x.hwp', data: new Uint8Array([2]).buffer }
    ]);
    const JSZip = await loadJSZip();
    const z = await JSZip.loadAsync(await blobBuf(blob));
    expect(Object.keys(z.files).filter((k) => !z.files[k].dir).length).toBe(1);
  });
});

describe('3회차 검토 반영(B팀): 학년도 경계(1~2월) 명단·폴더 담임', () => {
  const hrs = [
    { grade: 2, cls: 3, teacherName: '박새로' },
    { grade: 1, cls: 4, teacherName: '최기쁨' },
    { grade: 1, cls: 1, teacherName: '김그대로' }
  ];
  it('C4 명단 담임 이름의 폴더가 없고 같은 반의 다른 담임 폴더만 있으면 어긋남', () => {
    const names = ['101(김그대로)', '104(이옛날)', '203(김옛날)', '205(한)'];
    expect(rosterMismatches(names, hrs).map((m) => `${m.hr.grade}-${m.hr.cls} ${m.folder}`)).toEqual(['1-4 104(이옛날)', '2-3 203(김옛날)']);
    // 명단 이름 폴더가 있으면(담임 교체 뒤 새 폴더) 어긋남 아님
    expect(rosterMismatches(names.concat('203(박새로)'), hrs).map((m) => m.folder)).toEqual(['104(이옛날)']);
    // 괄호 없는 옛 폴더 '104'는 담임을 알 수 없어 넣지 않음
    expect(rosterMismatches(['104'], hrs)).toEqual([]);
  });
  it('C4 folderTeacher·isYearBoundary', () => {
    expect(folderTeacher('203(김옛날)')).toBe('김옛날');
    expect(folderTeacher('203')).toBe('');
    expect(isYearBoundary(new Date(2027, 0, 5))).toBe(true);
    expect(isYearBoundary(new Date(2027, 1, 28))).toBe(true);
    expect(isYearBoundary(new Date(2027, 2, 1))).toBe(false);
  });
});

describe('1.62.0 두 반 담임: 반 고르기', () => {
  const me = { displayName: '최기쁨', mail: 'choi@x.kr', userPrincipalName: 'choi@x.kr' };
  const rows: IHomeroom[] = [
    { grade: 1, cls: 4, teacherName: '최기쁨', teacherEmail: 'CHOI@x.kr' },
    { grade: 2, cls: 7, teacherName: '최기쁨', teacherEmail: 'choi@x.kr' },
    { grade: 3, cls: 1, teacherName: '다른분', teacherEmail: 'other@x.kr' }
  ];
  it('이메일이 같은 반을 모두 주고, 첫 반은 기존 myClass와 같다', () => {
    const list = myClasses(rows, me, rows[0]);
    expect(list.map((h) => `${h.grade}-${h.cls}`)).toEqual(['1-4', '2-7']);
    expect(list[0]).toBe(rows[0]);
    // myClass를 안 줘도 같은 순서
    expect(myClasses(rows, me).map((h) => `${h.grade}-${h.cls}`)).toEqual(['1-4', '2-7']);
  });
  it('한 반 담임·담임 아님은 예전과 같다', () => {
    expect(myClasses([rows[0], rows[2]], me, rows[0])).toEqual([rows[0]]);
    expect(myClasses([rows[2]], me)).toEqual([]);
  });
  it('이메일 없는 줄은 이름으로(공통 이름 비교), 다른 분 이메일이 적힌 같은 이름 줄은 넣지 않는다', () => {
    const r2: IHomeroom[] = [rows[0], { grade: 2, cls: 2, teacherName: '최기쁨' }, { grade: 3, cls: 3, teacherName: '최기쁨', teacherEmail: 'choi2@x.kr' }];
    expect(myClasses(r2, me, r2[0]).map((h) => `${h.grade}-${h.cls}`)).toEqual(['1-4', '2-2']);
  });
  it('고른 반 기준으로 반 폴더를 찾는다(미제출 표시·현황표·zip 모두 이 반 폴더)', async () => {
    const root = 'R-2C';
    const g = fakeGraph({ [`${root}/2026학년도`]: [] });
    (g as unknown as { getItemByPath: unknown }).getItemByPath = async () => undefined;
    const p = await classFolderPath(g, 'd', root, 2026, rows[1]);
    expect(p.endsWith('207(최기쁨)')).toBe(true);
  });
  it('화면: 두 반 이상이면 위에 반 고르기, 고른 반(hr)을 현황표·폴더에 쓴다', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/HomeroomView.tsx'), 'utf8');
    expect(view).toMatch(/classes\.length > 1 &&/);
    expect(view).toMatch(/: classes\.find\(\(h\) => classKey\(h\.grade, h\.cls\) === pickedClass\) \|\| classes\[0\]/);
    // 우리 반 › 보고서 탭 안에서는 그 반만(내 담임 반 목록 안에서만 찾음: 권한 판정은 그대로)
    expect(view).toMatch(/embedded\s*\?\s*classes\.find\(\(h\) => h\.grade === embedded\.grade && h\.cls === embedded\.cls\)/);
    expect(view).not.toMatch(/const hr = data\.myClass/);
    expect(view).toMatch(/<SubmissionMatrix key=\{classKey\(hr\.grade, hr\.cls\)\}/);
  });
});

describe('1.62 검토 1회차(I1·C3): 같은 이름 비담임에게 남의 반이 열리지 않는다', () => {
  const rows: IHomeroom[] = [{ grade: 2, cls: 1, teacherName: '김영수(국어)' }, { grade: 2, cls: 2, teacherName: '김영수(수학)' }];
  it('담임 명단에 이메일 없이 두 김영수, 나는 누구인지 모름 → 내 반 없음', () => {
    expect(myClasses(rows, { displayName: '김영수', mail: 'math@x.kr' })).toEqual([]);
  });
  it('폴더 담임 비교는 괄호 뗀 이름', () => {
    expect(folderTeacher('201(김영수(국어))')).toBe('김영수(국어)');
    expect(pickClassFolder(['201(김영수)'], rows[0], false)).toBe('201(김영수)');
    expect(rosterMismatches(['201(김영수)'], [rows[0]])).toEqual([]);
  });
});
