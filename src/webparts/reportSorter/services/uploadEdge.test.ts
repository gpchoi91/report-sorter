// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/**
 * '보고서 올리기'(upload) 오류 상황 회귀 테스트(1.61.0 점검 보고서 #번호와 같음).
 */
import { IStudent, allNames, classifyPath, currentSchoolYear, findStudentByName, findStudentRefs, isUsableName, sanitizeName } from './classify';
import { Graph, GraphError } from './graph';
import { IPlanItem, buildPlan, fitPath, runPlan } from './processor';
import { analyzeWorkbook, loadExcelJS, splitWorkbook } from './excelSplit';
import { decodeZipName, expandZip, loadJSZip } from './zip';
import { parseStudents } from './roster';
import { toClassCode } from './classify';

const roster: IStudent[] = [
  { grade: 1, cls: 1, num: 4, name: '윤승민' },
  { grade: 1, cls: 1, num: 5, name: '김하늘' },
  { grade: 2, cls: 3, num: 2, name: '김하늘' }, // 동명이인(다른 반)
  { grade: 2, cls: 3, num: 7, name: '이진' },
  { grade: 1, cls: 2, num: 9, name: '하늘' }
];
const ab = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
};
const u8ab = (u: Uint8Array): ArrayBuffer => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
function fileOf(name: string, data: ArrayBuffer, relPath?: string): File {
  return { name, size: data.byteLength, relPath, arrayBuffer: async () => data } as unknown as File;
}
async function zipOf(files: Record<string, string | ArrayBuffer>): Promise<ArrayBuffer> {
  const JSZip = await loadJSZip();
  const z = new JSZip();
  Object.keys(files).forEach((k) => z.file(k, files[k]));
  return u8ab(await z.generateAsync({ type: 'uint8array' }));
}

describe('upload edge: 학생 찾기', () => {
  it('P01 파일 이름에 이름만, 동명이인(두 반) → 반을 정하지 않고 none', () => {
    expect(classifyPath('김하늘 보고서.hwp', roster).reason).toBe('none');
  });
  it('P01b 이름만 있고 그 이름이 명단에 한 명뿐이면 name', () => {
    expect(classifyPath('윤승민_독서.hwp', roster).reason).toBe('name');
  });
  it('P02 학번 형식 10104 / 1-1-4 / 1학년1반4번 / 1_1_4 / 1-01-04 가 모두 같은 학생', () => {
    for (const s of ['10104 윤승민.hwp', '1-1-4 윤승민.hwp', '1학년1반4번.hwp', '1_1_4.hwp', '1-01-04.hwp', '1학년 1반 4번 윤승민.hwp']) {
      const c = classifyPath(s, roster);
      expect([s, c.reason, c.grade, c.cls]).toEqual([s, 'id', 1, 1]);
    }
  });
  it('P02b 학년 없이 "1반 4번" 만 적은 파일은 반을 못 찾는다(현재 동작 기록)', () => {
    expect(classifyPath('1반 4번 보고서.hwp', roster).reason).toBe('none');
  });
  it('P03 2글자 이름이 낱말로 쓰인 "하늘 관측"은 약한 일치(확인 필요), 낱말 속 "이진법"은 일치 아님', () => {
    expect(classifyPath('하늘 관측 보고서.hwp', roster).reason).toBe('name-weak');
    expect(findStudentByName('하늘 관측 보고서.hwp', roster)).toBeUndefined();
    expect(findStudentByName('이진법 변환 보고서.hwp', roster)).toBeUndefined();
    expect(classifyPath('이진법 변환 보고서.hwp', roster).reason).toBe('none');
    // 3글자 이름·글 전체가 이름이면 확실한 일치
    expect(classifyPath('윤승민독서.hwp', roster).reason).toBe('name');
    expect(findStudentByName('이진', roster)).toEqual(roster[3]);
  });
  it('P04 파일 이름 속 학번과 (확실한) 이름이 서로 다른 학생이면 반을 정하지 않고 conflict', () => {
    const more: IStudent[] = [...roster, { grade: 3, cls: 1, num: 1, name: '박서준' }];
    const c = classifyPath('10104 박서준.hwp', more); // 학번=윤승민(1-1-4), 이름=박서준(3-1-1)
    expect(c.reason).toBe('conflict');
    expect(c.grade).toBeUndefined();
    // 2글자 이름(이진)의 약한 일치는 학번을 뒤집지 않는다(1회차 C14)
    expect(classifyPath('10104 이진.hwp', roster).reason).toBe('id');
    // 학번 학생의 이름도 있으면 그대로 학번
    expect(classifyPath('10104 윤승민 이진.hwp', roster).reason).toBe('id');
  });
  it('P05 모둠 보고서(학번 두 개, 같은 반)는 두 학생 모두 계획에 들어간다', async () => {
    const c = classifyPath('10104_10105 조별.hwp', roster);
    expect(findStudentRefs('10104_10105 조별.hwp')).toHaveLength(2);
    expect((c.students || []).map((s) => (s as IStudent).name)).toEqual(['윤승민', '김하늘']);
    const plan = await buildPlan([fileOf('10104_10105 조별.hwp', ab('x'))], roster);
    expect(plan.items[0].students).toHaveLength(2);
  });
  it('P06 맥 스크린샷 이름의 시각("오후 1.05.33", "at 1.05.33 PM")은 학생으로 보지 않는다', () => {
    expect(classifyPath('스크린샷 2026-12-05 오후 1.05.33.png', roster).reason).toBe('none');
    expect(classifyPath('Screenshot 2026-12-05 at 1.05.33 PM.png', roster).reason).toBe('none');
    // 점 표기 학번은 그대로 인식
    expect(classifyPath('1.1.4 윤승민.hwp', roster).reason).toBe('id');
  });
  it('P06b 버전 표기 "보고서 v1.2.3.hwp", "1.2.3.4" 는 학생으로 보지 않는다', () => {
    expect(classifyPath('보고서 v1.2.3.hwp', roster).reason).toBe('none');
    expect(findStudentRefs('양식 1.2.3.4.hwp')).toEqual([]);
  });
  it('P07 명단에 없는 학번(전학·오타)은 반은 정하되 id-unknown 으로 확인 표시', () => {
    const c = classifyPath('10120 전학생.hwp', roster);
    expect(c.reason).toBe('id-unknown');
    expect([c.grade, c.cls]).toEqual([1, 1]);
    expect((c.student as IStudent).name).toBeUndefined();
  });
  it('P08 계정 시트에 같은 학번이 둘(전학생 행이 남음)이면 이름을 붙이지 않고 id-dup 으로 확인 표시(정책은 결정 대기)', () => {
    const rows = [
      ['학년', '반', '번호', '이름', '계정'],
      [1, 1, 4, '옛전학생', 'a@x'],
      [1, 1, 4, '새전입생', 'b@x']
    ];
    const st = parseStudents(rows);
    const c = classifyPath('10104.hwp', st);
    expect(c.reason).toBe('id-dup');
    expect((c.student as IStudent).name).toBeUndefined();
  });
});

describe('upload edge: 이름 정리', () => {
  it('P09 활동명에 / \\ : * ? " < > | 와 끝 공백·마침표', () => {
    expect(sanitizeName('독서/토론: 1차? ')).toBe('독서 토론 1차');
    expect(sanitizeName('독서 토론...')).toBe('독서 토론');
    expect(sanitizeName('  .숨김 ')).toBe('숨김');
  });
  it('P10 활동명이 금지 문자만("???", "...")이면 저장을 시작하지 않는다(sanitizeName 은 빈 글자 그대로)', async () => {
    expect(sanitizeName('???')).toBe('');
    expect(isUsableName('...')).toBe(false);
    expect(isUsableName('독서?')).toBe(true);
    const files: Record<string, number> = {};
    const g = {
      getItemByPath: async (_d: string, p: string) => (files[p] !== undefined ? { id: p, name: p, webUrl: 'u', size: files[p] } : undefined),
      ensureFolder: async (_d: string, p: string) => ({ id: p, name: p, webUrl: 'f' }),
      listChildren: async () => [],
      upload: async (_d: string, p: string, d: ArrayBuffer) => {
        files[p] = d.byteLength;
        return { id: p, name: p.split('/').pop(), webUrl: 'u', size: d.byteLength };
      },
      tableColumns: async () => [],
      addTableColumn: async () => undefined,
      call: async () => ({ value: [] }),
      addTableRows: async () => undefined
    } as unknown as Graph;
    const item: IPlanItem = { id: 'a', source: 'a', fileName: 'a.hwp', data: ab('x'), grade: 1, cls: 1, students: [], reason: 'class' };
    await expect(runPlan([item], {
      graph: g, driveId: 'd', rootFolder: 'R', year: 2026, activity: '???',
      homerooms: [{ grade: 1, cls: 1, teacherName: '담임' }],
      me: { id: 'me', displayName: '나', userPrincipalName: 'me@x' }, onLog: () => undefined
    })).rejects.toThrow(/활동명/);
    expect(Object.keys(files).filter((p) => /^R\/2026학년도\/101\(담임\)\/+[^/]+$/.test(p) && !/참여기록/.test(p))).toEqual([]);
  });
  it('P11 120자 넘는 이름을 자를 때 이모지(서로게이트 쌍) 가운데가 잘려 encodeURIComponent 가 던진다', () => {
    const name = `${'가'.repeat(111)}😀😀😀😀😀.hwp`; // 111 + 이모지(2칸씩) 걸침
    const out = sanitizeName(name);
    expect(() => encodeURIComponent(out)).not.toThrow();
    const out2 = fitPath('R'.repeat(350), `${'가'.repeat(30)}😀😀😀😀😀😀😀😀.hwp`);
    expect(() => encodeURIComponent(out2)).not.toThrow();
  });
  it('P12 Windows 예약어(CON·NUL)·_vti_ 이름은 쓸 수 있게 바꾼다', () => {
    expect(sanitizeName('CON')).toBe('CON_');
    expect(sanitizeName('nul')).toBe('nul_');
    expect(sanitizeName('CONTEST')).toBe('CONTEST');
    expect(sanitizeName('_vti_test')).toBe('vti_test');
  });
  it('P13 "독서/토론" 과 "독서 토론" 은 같은 폴더가 된다(참여기록 활동명은 원문 그대로라 갈림)', () => {
    expect(sanitizeName('독서/토론')).toBe(sanitizeName('독서 토론'));
  });
});

describe('upload edge: zip', () => {
  it('P14 CP949(EUC-KR) 이름 zip: "홍길동.hwp" 가 깨지지 않는다', async () => {
    const JSZip = await loadJSZip();
    const z = new JSZip();
    z.file('X', 'data'); // 이름은 아래 encodeFileName 으로 바이트를 직접 만든다
    // 홍길동 = c8 ab b1 e6 b5 bf, 10104_ 는 ASCII
    const raw = new Uint8Array([0x31, 0x30, 0x31, 0x30, 0x34, 0x5f, 0xc8, 0xab, 0xb1, 0xe6, 0xb5, 0xbf, 0x2e, 0x68, 0x77, 0x70]);
    const out = await z.generateAsync({ type: 'uint8array', encodeFileName: (() => raw) as unknown as (s: string) => string });
    const files = await expandZip('cp949.zip', u8ab(out));
    expect(files.map((f) => f.name)).toEqual(['10104_홍길동.hwp']);
    expect(decodeZipName(raw)).toBe('10104_홍길동.hwp');
  });
  it('P15 zip 안 zip 3단계까지 풀고, 4단계는 파일로 남는다(안내 없음)', async () => {
    const l4 = await zipOf({ '10104.hwp': 'd' });
    const l3 = await zipOf({ 'l4.zip': l4 });
    const l2 = await zipOf({ 'l3.zip': l3 });
    const l1 = await zipOf({ 'l2.zip': l2 });
    const plan = await buildPlan([fileOf('top.zip', l1)], roster);
    // 기대: 학생 파일까지 풀리거나, 못 풀었다는 안내가 있어야 한다
    const names = plan.items.map((i) => i.fileName);
    expect([names, (plan.warnings || []).length]).toEqual([['10104.hwp'], 0]);
  });
  it('P16 zip 안에서 반을 못 찾으면 바깥 zip 이름의 반 표기("1학년 1반.zip")를 쓴다', async () => {
    const z = await zipOf({ '보고서.hwp': 'a', '보고서2.hwp': 'b' });
    const plan = await buildPlan([fileOf('1학년 1반.zip', z)], roster);
    expect(plan.items.map((i) => `${i.grade}-${i.cls}`)).toEqual(['1-1', '1-1']);
    // 안쪽 파일에 학번이 있으면 그 학번이 이긴다
    const z2 = await zipOf({ '20307 이진.hwp': 'a' });
    const plan2 = await buildPlan([fileOf('1학년 1반.zip', z2)], roster);
    expect(plan2.items.map((i) => `${i.grade}-${i.cls}`)).toEqual(['2-3']);
  });
  it('P38 zip 이 아닌 압축 파일(.alz·.7z 등)은 풀지 못한다고 알린다', async () => {
    const plan = await buildPlan([fileOf('모음.alz', ab('x'))], roster);
    expect((plan.warnings || []).some((w) => /zip으로 다시 압축/.test(w))).toBe(true);
  });
  it('P17 0바이트 .xlsx·.hwp·zip 안의 0바이트는 빼고 안내', async () => {
    const z = await zipOf({ 'a/10104.hwp': new ArrayBuffer(0), 'a/10105.hwp': 'ok' });
    const plan = await buildPlan([fileOf('빈.xlsx', new ArrayBuffer(0)), fileOf('x.zip', z)], roster);
    expect(plan.items.map((i) => i.fileName)).toEqual(['10105.hwp']);
    expect((plan.warnings || []).length).toBe(2);
  });
  it('P18 같은 학생 파일 두 개(이름 다름)는 둘 다 계획에 들어간다', async () => {
    const plan = await buildPlan([fileOf('10104 초안.hwp', ab('a')), fileOf('10104 최종.hwp', ab('b'))], roster);
    expect(plan.items).toHaveLength(2);
  });
  it('P18b 같은 파일(경로·이름 동일)을 두 번 넣으면? buildPlan 은 그대로 둘 다 계획에 넣는다(UI 는 경로+크기로 걸러냄)', async () => {
    const plan = await buildPlan([fileOf('10104.hwp', ab('a')), fileOf('10104.hwp', ab('a'))], roster);
    expect(plan.items).toHaveLength(2);
  });
});

async function xlsx(build: (wb: import('exceljs').Workbook) => void): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  build(wb);
  const buf = await wb.xlsx.writeBuffer();
  const u = new Uint8Array(buf as unknown as ArrayBuffer);
  return u8ab(u);
}

describe('upload edge: 엑셀', () => {
  it('P19 한 파일에 시트 여러 개(반별) + 병합 제목·머리글 → 반별 파일로 나뉜다', async () => {
    const data = await xlsx((wb) => {
      for (const [sh, rows] of [['1-1', [[1, 1, 4, '윤승민'], [1, 1, 5, '김하늘']]], ['2-3', [[2, 3, 7, '이진'], [2, 3, 2, '김하늘']]]] as [string, unknown[][]][]) {
        const ws = wb.addWorksheet(sh);
        ws.mergeCells('A1:E1');
        ws.getCell('A1').value = '독서 보고서 제출 현황';
        ws.addRow(['학년', '반', '번호', '이름', '소감']);
        rows.forEach((r) => ws.addRow([...r, '좋았다']));
      }
    });
    const plan = await buildPlan([fileOf('독서.xlsx', data)], roster);
    expect(plan.items.map((i) => `${i.grade}-${i.cls}`).sort()).toEqual(['1-1', '2-3']);
  });
  it('P20 병합된 반 칸(세로 병합)에서도 행이 반에 배정된다', async () => {
    const data = await xlsx((wb) => {
      const ws = wb.addWorksheet('전체');
      ws.addRow(['학년', '반', '번호', '이름']);
      ws.addRow([1, 1, 4, '윤승민']);
      ws.addRow([1, 1, 5, '김하늘']);
      ws.addRow([2, 3, 7, '이진']);
      ws.mergeCells('A2:A3');
      ws.mergeCells('B2:B3');
    });
    const analysis = await analyzeWorkbook('전체.xlsx', data, roster);
    expect(analysis.sheets[0].mode).toBe('rows');
    expect(analysis.sheets[0].unassignedRows).toEqual([]);
  });
  it('P21 여러 반 학생이 섞인 시트에서 한 행만 학번이 읽히면, 시트 전체(다른 반 학생 포함)가 그 한 반으로 간다', async () => {
    const data = await xlsx((wb) => {
      const ws = wb.addWorksheet('제출');
      ws.addRow(['번호표', '성명', '소감']);
      ws.addRow(['10104', '가나다', 'a']); // 학번 열 머리글이 '학번'이 아니어도 행 전체 텍스트에서 읽힘
      ws.addRow(['x', '라마바', 'b']);
      ws.addRow(['y', '사아자', 'c']);
      ws.addRow(['z', '차카타', 'd']);
    });
    const plan = await buildPlan([fileOf('제출.xlsx', data)], roster);
    const a = plan.excels[0].analysis.sheets[0];
    // 못 읽은 행이 있으면 시트 전체를 한 반에 넣지 않고 학번 열을 고르게 한다
    expect(a.mode).toBe('unknown');
    expect(plan.items.every((i) => !i.grade)).toBe(true);
  });
  it('P22 시트 둘 중 한 시트만 판별되면 나머지 시트는 unknown 으로 남아 화면이 노란 줄로 알린다', async () => {
    const data = await xlsx((wb) => {
      const a = wb.addWorksheet('1-1');
      a.addRow(['학번', '이름']);
      a.addRow(['10104', '윤승민']);
      a.addRow(['10105', '김하늘']);
      const b = wb.addWorksheet('기타');
      b.addRow(['메모']);
      b.addRow(['반 정보 없음']);
    });
    const plan = await buildPlan([fileOf('두시트.xlsx', data)], roster);
    const partsOnly = plan.items.every((i) => i.reason === 'excel');
    const sheetB = plan.excels[0].analysis.sheets.find((s) => s.name === '기타');
    // 화면(UploadView 547행)은 mode 'unknown' 시트를 노란 줄로 보여 주는지 확인: analysis 에는 남는다
    expect(partsOnly).toBe(true);
    expect(sheetB && sheetB.mode).toBe('unknown'); // 안내는 UI 가 analysis 로 함(화면 확인 필요)
  });
  it('P23 학번 칸이 숫자 10104 / 문자 "1-1-4" / "1학년 1반 4번" 혼재 행 모두 인식', async () => {
    const data = await xlsx((wb) => {
      const ws = wb.addWorksheet('s');
      ws.addRow(['학번', '이름']);
      ws.addRow([10104, '윤승민']);
      ws.addRow(['1-1-5', '김하늘']);
      ws.addRow(['2학년 3반 7번', '이진']);
    });
    const a = (await analyzeWorkbook('s.xlsx', data, roster)).sheets[0];
    expect(a.mode).toBe('rows');
    expect(a.hits).toHaveLength(3);
  });
  it('P24 분리 결과 파일 이름: 원본 이름 + _반코드, 같은 시트 이름이 두 번이어도 시트 이름 유일', async () => {
    const data = await xlsx((wb) => {
      const ws = wb.addWorksheet('제출');
      ws.addRow(['학번', '이름']);
      ws.addRow(['10104', '윤승민']);
      ws.addRow(['20307', '이진']);
    });
    const an = await analyzeWorkbook('독서 보고서.xlsx', data, roster);
    const out = await splitWorkbook('독서 보고서.xlsx', data, an, toClassCode);
    expect(out.map((o) => o.fileName)).toEqual(['독서 보고서_101.xlsx', '독서 보고서_203.xlsx']);
  });
});

describe('upload edge: 저장·재시도·동시 업로드', () => {
  type Files = Record<string, ArrayBuffer>;
  /** 가짜 드라이브: rename 이면 "이름 1.ext" 식으로 새 이름 */
  function drive(files: Files, opts: { failAfter?: number } = {}): { g: Graph; files: Files; added: (string | number)[][][]; uploads: () => number } {
    const added: (string | number)[][][] = [];
    let n = 0;
    const g = {
      getItemByPath: async (_d: string, p: string) =>
        p.endsWith('참여기록.xlsx') ? { id: 'log', name: 'log', webUrl: 'u' } : files[p] ? { id: p, name: p.split('/').pop(), webUrl: 'u', size: files[p].byteLength } : undefined,
      downloadItem: async (it: { id: string }) => files[it.id],
      listChildren: async () => [],
      ensureFolder: async (_d: string, p: string) => ({ id: p, name: p, webUrl: 'folder' }),
      upload: async (_d: string, p: string, data: ArrayBuffer, c: string) => {
        n++;
        if (opts.failAfter !== undefined && n > opts.failAfter) throw new GraphError(503, 'down');
        let path = p;
        if (files[path]) {
          if (c === 'fail') throw new GraphError(409, 'exists');
          const dot = p.lastIndexOf('.');
          for (let k = 1; files[path]; k++) path = `${p.slice(0, dot)} ${k}${p.slice(dot)}`;
        }
        files[path] = data;
        return { id: path, name: path.split('/').pop(), webUrl: 'u', size: data.byteLength };
      },
      tableColumns: async () => ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고'],
      addTableColumn: async () => undefined,
      call: async () => ({ value: [] }),
      addTableRows: async (_d: string, _i: string, _t: string, rows: (string | number)[][]) => {
        added.push(rows);
      }
    } as unknown as Graph;
    return { g, files, added, uploads: () => n };
  }
  const hr = [{ grade: 1, cls: 1, teacherName: '담임', teacherEmail: 't@x' }];
  const me = { id: 'me', displayName: '나', userPrincipalName: 'me@x' };
  const it1 = (id: string, name: string, data: string, num: number): IPlanItem => ({
    id, source: name, fileName: name, data: ab(data), grade: 1, cls: 1, students: [{ grade: 1, cls: 1, num, name: `학생${num}` }], reason: 'id'
  });
  const opt = (g: Graph): Parameters<typeof runPlan>[1] => ({ graph: g, driveId: 'd', rootFolder: 'R', year: 2026, activity: '독서', homerooms: hr, me, onLog: () => undefined });

  it('P25 업로드 도중 끊겼다(서버 오류) 다시 시도하면 이어서 저장, 중복 없음', async () => {
    const files: Files = {};
    const a = drive(files, { failAfter: 2 });
    const items = [it1('a', 'a.hwp', 'a', 4), it1('b', 'b.hwp', 'b', 5), it1('c', 'c.hwp', 'c', 6)];
    const r1 = await runPlan(items, opt(a.g));
    expect(r1[0].errors.length).toBeGreaterThan(0);
    const b = drive(files);
    const r2 = await runPlan(items, opt(b.g));
    expect(Object.keys(files).filter((p) => !p.endsWith('xlsx'))).toHaveLength(3);
    expect(r2[0].errors).toEqual([]);
  });
  it('P26 두 교사가 같은 활동·같은 반에 같은 이름 파일("보고서.hwp", 서로 다른 학생)을 올린 뒤 둘째가 다시 시도해도 쌓이지 않는다', async () => {
    const files: Files = {};
    const d = drive(files);
    const A = [it1('a', '보고서.hwp', 'AAA', 4)];
    const B = [it1('b', '보고서.hwp', 'BBBB', 5)];
    await runPlan(A, opt(d.g));
    await runPlan(B, opt(d.g)); // → '보고서 1.hwp'
    await runPlan(B, opt(d.g)); // 다시 시도(창이 닫혔다 다시 열림 등)
    const reports = Object.keys(files).filter((p) => /보고서/.test(p));
    expect(reports).toHaveLength(2);
  });
  it('P26b 같은 교사가 이틀 뒤 늦게 낸 학생 파일(이름 같음)을 다시 시도해도 쌓이지 않는다', async () => {
    const files: Files = {};
    const d = drive(files);
    await runPlan([it1('a', '독후감.hwp', 'AAA', 4)], opt(d.g));
    const late = [it1('b', '독후감.hwp', 'BBBB', 5)];
    await runPlan(late, opt(d.g));
    const r = await runPlan(late, opt(d.g));
    expect(r[0].uploaded).toBe(0);
  });
  it('P27 같은 학생 같은 이름 파일 두 개(다른 내용)도 모두 보존', async () => {
    const files: Files = {};
    const d = drive(files);
    const items = [it1('a', '보고서.hwp', 'AAA', 4), it1('b', '보고서.hwp', 'BBB', 4)];
    await runPlan(items, opt(d.g));
    expect(Object.keys(files).filter((p) => /보고서/.test(p))).toHaveLength(2);
  });
  it('P28 참여기록: 같은 학생 두 파일이면 줄이 2개(파일 이름이 다름)', async () => {
    const files: Files = {};
    const d = drive(files);
    await runPlan([it1('a', '초안.hwp', 'A', 4), it1('b', '최종.hwp', 'B', 4)], opt(d.g));
    expect(d.added[0]).toHaveLength(2);
  });
  it('P29 담임 명단에 없는 반(졸업·삭제)은 오류로 표시되고 나머지 반은 계속', async () => {
    const files: Files = {};
    const d = drive(files);
    const other: IPlanItem = { ...it1('x', 'x.hwp', 'x', 4), grade: 3, cls: 9 };
    const r = await runPlan([other, it1('a', 'a.hwp', 'A', 4)], opt(d.g));
    expect(r.find((x) => x.grade === 3)!.errors).toEqual(['담임 명단에 없는 반']);
    expect(r.find((x) => x.grade === 1)!.uploaded).toBe(1);
  });
  it('P30 학생을 못 찾은 파일(students 비어 있음)은 참여기록에 "(학생 미확인)" 줄로 들어간다(현재 동작 기록)', async () => {
    const files: Files = {};
    const d = drive(files);
    const it: IPlanItem = { ...it1('a', 'a.hwp', 'A', 4), students: [], reason: 'class' };
    await runPlan([it], opt(d.g));
    expect(d.added[0][0][1]).toBe('(학생 미확인)');
  });
});

describe('upload edge: 학년도 경계', () => {
  it('P31 2월은 전 학년도, 3월 1일부터 새 학년도', () => {
    expect(currentSchoolYear(new Date(2027, 1, 28, 23, 59))).toBe(2026);
    expect(currentSchoolYear(new Date(2027, 2, 1, 0, 0))).toBe(2027);
    expect(currentSchoolYear(new Date(2026, 11, 31))).toBe(2026);
    expect(currentSchoolYear(new Date(2027, 0, 1))).toBe(2026);
  });
});

describe('1회차 검토 반영(B팀): 올리기', () => {
  it('C14 2글자 약한 일치(하늘)는 학번 파일의 반을 뒤집지 않고 참고로만', () => {
    const c = classifyPath('10104 하늘 관측.hwp', roster);
    expect(c.reason).toBe('id');
    expect([c.grade, c.cls]).toEqual([1, 1]);
    expect(c.weakOther && c.weakOther.name).toBe('하늘');
    // 확실한(3글자) 다른 이름은 그대로 conflict
    expect(classifyPath('10104 박서준.hwp', [...roster, { grade: 3, cls: 1, num: 1, name: '박서준' }]).reason).toBe('conflict');
  });
  it('C14 계획 항목에 참고 안내가 붙는다', async () => {
    const plan = await buildPlan([fileOf('10104 하늘 관측.hwp', ab('x'))], roster);
    expect(plan.items[0].grade).toBe(1);
    expect(plan.items[0].note).toContain('하늘');
  });
  it('D8 allNames: 50개까지 모두, 넘으면 외 N명', () => {
    const list = Array.from({ length: 52 }, (_, i) => `t${i}`);
    expect(allNames(list.slice(0, 50), '명')).not.toContain('외');
    expect(allNames(list, '명')).toContain('외 2명');
  });
});
