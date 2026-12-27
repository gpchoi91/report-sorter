import {
  addDaysIso,
  combinedRows,
  copilotPrompt,
  dayLabel,
  deadlineOf,
  mondayOfIso,
  monthFolderName,
  moveOrder,
  orderDepts,
  parseCopilot,
  schoolYearOf,
  weekFileName,
  weekRangeText,
  weekRelPath,
  wpDepts,
  canWriteDept,
  cleanEntry,
  missingDepts,
  canPostWp,
  wpPostHtml,
  weekStamp,
  withMine,
  wpEventLine,
  wpEventName,
  withWp,
  weekWordNotes,
  IWpEntry
} from './weeklyPlan';
import { htmlToText, htmlEmpty, parseHtml } from './weeklyHtml';
import { splitEventNames } from './schoolCal';
import { buildWeeklyXml, halfPoints, hexColor, htmlToBlocks, leadSpaces, weeklyParts } from './weeklyPlanDoc';
import { IAppSettings } from './config';

const settings = (): IAppSettings =>
  ({
    deptGroups: [
      { name: '창의인성부', id: 'cc', people: [] },
      { name: '교무기획부', id: 'gm', people: [] },
      { name: '정보부', id: 'js', people: [] }
    ],
    deptSpaces: { gm: { managers: [{ name: '부장', email: 'Head@x.kr' }] } },
    weeklyPlan: { depts: { js: { tag: '정보', writers: [{ name: '담당', email: 'w@x.kr' }] } } }
  }) as unknown as IAppSettings;

const entry = (id: string, days: string[], note = ''): IWpEntry =>
  cleanEntry({ days: days.map((h) => ({ html: h })), note: { html: note } }, '2026-12-14', id, id);

describe('주간 업무 계획 날짜·이름', () => {
  it('월요일·주말은 다음 주', () => {
    expect(mondayOfIso('2026-12-16')).toBe('2026-12-14');
    expect(mondayOfIso('2026-12-13')).toBe('2026-12-14');
    expect(mondayOfIso('2026-12-13', false)).toBe('2026-12-07');
    expect(addDaysIso('2026-12-28', 4)).toBe('2027-01-01');
  });
  it('파일·폴더 이름은 예전 이름과 같다', () => {
    expect(weekFileName('2026-12-14')).toBe('(1214-1218)주간 업무 계획.docx');
    expect(weekFileName('2026-12-28')).toBe('(1228-0101)주간 업무 계획.docx');
    expect(weekFileName('2026-06-01')).toBe('(0601-0605)주간 업무 계획.docx');
    expect(monthFolderName('2026-12-14')).toBe('차. 2026년 12월');
    expect(monthFolderName('2026-03-02')).toBe('가. 2026년 3월');
    expect(monthFolderName('2027-01-04')).toBe('카. 2027년 1월(동계방학 기간)');
    expect(monthFolderName('2027-02-01')).toBe('타. 2027년 2월');
    expect(schoolYearOf('2027-02-01')).toBe(2026);
    expect(weekRelPath('2026-12-14')).toBe('2026학년도/차. 2026년 12월/(1214-1218)주간 업무 계획.docx');
    expect(dayLabel('2026-12-14', 0)).toBe('월(14일)');
    expect(weekRangeText('2026-12-28')).toBe('2026.12.28.(월) ~ 2027.1.1.(금)');
  });
  it('마감은 앞 주 금요일 16:00', () => {
    const d = deadlineOf(settings(), '2026-12-14');
    expect([d.getMonth() + 1, d.getDate(), d.getHours()]).toEqual([12, 11, 16]);
  });
});

describe('부서·권한·순서', () => {
  it('정하지 않으면 교무기획부가 맨 앞', () => {
    expect(wpDepts(settings()).map((d) => d.id)).toEqual(['gm', 'cc', 'js']);
    const s = { ...settings(), weeklyPlan: { order: ['js', 'cc'] } } as IAppSettings;
    expect(wpDepts(s).map((d) => d.id)).toEqual(['js', 'cc', 'gm']);
    expect(orderDepts([{ id: 'a', name: '가' }], undefined).length).toBe(1);
    expect(moveOrder(['a', 'b', 'c'], 2, -1)).toEqual(['a', 'c', 'b']);
    expect(moveOrder(['a', 'b'], 0, -1)).toEqual(['a', 'b']);
  });
  it('부장·담당자만 쓴다(이메일로)', () => {
    const ds = wpDepts(settings());
    expect(canWriteDept(ds[0], 'head@x.kr')).toBe(true);
    expect(canWriteDept(ds[2], 'W@x.kr')).toBe(true);
    expect(canWriteDept(ds[1], 'head@x.kr')).toBe(false);
    expect(ds[2].tag).toBe('정보');
    expect(ds[1].tag).toBe('창의인성');
  });
  it('채널 올리기: 관리자·교무 부장, 담당자를 정하면 그 사람만', () => {
    expect(canPostWp(settings(), 'head@x.kr', false)).toBe(true);
    expect(canPostWp(settings(), 'w@x.kr', false)).toBe(false);
    expect(canPostWp(settings(), 'w@x.kr', true)).toBe(true);
    const s2 = withWp(settings(), { posters: [{ name: '기획', email: 'Plan@x.kr' }] });
    expect(canPostWp(s2, 'plan@x.kr', false)).toBe(true);
    expect(canPostWp(s2, 'head@x.kr', false)).toBe(false);
  });
  it('채널 글: 글은 이스케이프, 링크는 https만', () => {
    const h = wpPostHtml({ text: '이번 주 <계획>\n확인', viewUrl: 'https://teams.microsoft.com/l/entity/x?context=%7B%7D', pdfUrl: 'javascript:alert(1)' });
    expect(h).toContain('<p>이번 주 &lt;계획&gt;</p><p>확인</p>');
    expect(h).toContain('href="https://teams.microsoft.com/l/entity/x?context=%7B%7D"');
    expect(h).not.toContain('javascript');
    expect(wpPostHtml({ text: 'x', pdfUrl: 'https://s.sharepoint.com/a.pdf' })).toContain('PDF 파일 보기');
  });
  it('통합 표는 부서 순서대로, 빈 칸은 뺀다', () => {
    const r = combinedRows(wpDepts(settings()), {
      js: entry('js', ['<div>점검</div>', '', '', '', '']),
      gm: entry('gm', ['<div>회의</div>', '', '', '', ''], '<div>메모</div>')
    });
    expect(r.days[0].map((x) => x.tag)).toEqual(['교무기획', '정보']);
    expect(r.days[1]).toEqual([]);
    expect(r.note.map((x) => x.text)).toEqual(['메모']);
  });
  it('마감 뒤 안 쓴 부서', () => {
    const m = missingDepts(settings(), '2026-12-14', { gm: entry('gm', ['<div>x</div>', '', '', '', '']) }, new Date(2026, 11, 12));
    expect(m.map((d) => d.id)).toEqual(['cc', 'js']);
    expect(missingDepts(settings(), '2026-12-14', {}, new Date(2026, 11, 10))).toEqual([]);
  });
});

describe('칸 HTML', () => {
  it('글로 바꾼다', () => {
    expect(htmlToText('<div><b>가</b> 나</div><ul><li>하나</li><li>둘</li></ul><ol><li>a</li><li>b</li></ol>')).toBe('가 나\n- 하나\n- 둘\n1. a\n2. b');
    expect(htmlToText('<table><tr><td>a</td><td>b</td></tr></table>')).toBe('a | b');
    expect(htmlToText('x&amp;y<br>z&nbsp;')).toBe('x&y\nz');
    expect(htmlEmpty('<div><br></div>')).toBe(true);
    expect(htmlEmpty('<img src="data:image/png;base64,AA">')).toBe(false);
    expect(parseHtml('<script>bad()</script>ok').children.map((c) => c.text)).toEqual(['ok']);
  });
});

describe('Copilot', () => {
  it('머리표대로 돌려받는다', () => {
    const p = copilotPrompt(entry('gm', ['<div>회의</div>', '', '', '', '']));
    expect(p).toContain('[월]\n회의');
    expect(p).toContain('짧고 분명하게');
    const r = copilotPrompt(entry('gm', ['<div>회의</div>', '', '', '', '']), '과학자처럼 써 줘');
    expect(r).toContain('추가 요청: 과학자처럼 써 줘');
    expect(r).not.toContain('짧고 분명하게');
    expect(r).toContain('[비고]');
    expect(parseCopilot('[월]\n- 회의\n[화]\n[수]\n[목]\n[금]\n- 행사[1]\n[비고]\n')).toEqual(['- 회의', '', '', '', '- 행사', '']);
    expect(parseCopilot('그냥 글')).toBeUndefined();
  });
});

describe('Word', () => {
  it('색·크기 바꾸기', () => {
    expect(hexColor('rgb(255, 0, 0)')).toBe('FF0000');
    expect(hexColor('#0bf')).toBe('00BBFF');
    expect(hexColor('transparent')).toBeUndefined();
    expect(halfPoints('16px')).toBe(24);
    expect(halfPoints('14pt')).toBe(28);
  });
  it('서식·목록·링크', () => {
    const parts = weeklyParts({
      monday: '2026-12-14',
      depts: wpDepts(settings()),
      entries: {
        gm: entry('gm', ['<div><b>굵게</b> <span style="color: rgb(0, 176, 240)">파랑</span></div><ul><li>항목</li></ul><a href="https://a.kr/x">링크</a>', '', '', '', '']),
        js: entry('js', ['', '<div style="text-align: center">가운데</div>', '', '', ''])
      },
      events: { '2026-12-14': ['자율22(12)', '자율20(3)'] }
    });
    const doc = String(parts['word/document.xml']);
    expect(doc).toContain('주간 업무 계획');
    expect(doc).toContain('2026학년도');
    expect(doc).toContain('월(14일)');
    expect(doc).toContain('기타');
    expect(doc).toContain('&lt;교무기획&gt; ');
    expect(doc).toContain('<w:color w:val="00B0F0"/>');
    expect(doc).toContain('• ');
    expect(doc).toContain('<w:jc w:val="center"/><w:pPr>'.slice(0, 0) + '<w:jc w:val="center"/>');
    expect(doc).toContain('학사일정 : 자율22(1,2), 자율20(3)');
    expect(String(parts['word/_rels/document.xml.rels'])).toContain('https://a.kr/x');
    expect(doc).toContain('<w:pgSz w:w="11909" w:h="16834"/>');
  });
  it('합친 칸 표와 그림', () => {
    // 1×1 PNG
    const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
    const parts = weeklyParts({
      monday: '2026-12-14',
      depts: wpDepts(settings()),
      entries: {
        gm: entry('gm', [`<table><tr><td colspan="2">합침</td></tr><tr><td rowspan="2">세로</td><td>b</td></tr><tr><td>c</td></tr></table><img src="data:image/png;base64,${png}">`, '', '', '', ''])
      }
    });
    const doc = String(parts['word/document.xml']);
    expect(doc).toContain('<w:gridSpan w:val="2"/>');
    expect(doc).toContain('<w:vMerge w:val="restart"/>');
    expect(doc).toContain('<w:vMerge/>');
    expect(doc).toContain('r:embed="rId');
    expect(parts['word/media/image1.png']).toBeInstanceOf(Uint8Array);
    expect(String(parts['[Content_Types].xml'])).toContain('Extension="png"');
    // 표 칸은 문단으로 끝난다
    expect(doc).not.toMatch(/<\/w:tbl><\/w:tc>/);
  });
  it('이름표만 있고 내용이 표로 시작해도 이름표는 남는다', () => {
    const b = htmlToBlocks('<table><tr><td>a</td></tr></table>', { ctx: new (class {
      public rels: string[] = [];
      public media: unknown[] = [];
      public link(): string {
        return 'rId9';
      }
      public image(): { id: string; n: number } {
        return { id: 'rId9', n: 1 };
      }
    })() as never, width: 7000 }, '<w:r><w:t>TAG</w:t></w:r>');
    expect(b.join('')).toContain('TAG');
    expect(buildWeeklyXml({ monday: '2026-12-14', depts: [], entries: {} })).toContain('</w:document>');
  });
  it('아래첨자·윗첨자·기호는 Word에 그대로 간다', () => {
    const b = htmlToBlocks('<p>H<sub>2</sub>O, x<sup>2</sup> ※ ① ℃</p>', { ctx: new (class {
      public rels: string[] = [];
      public media: unknown[] = [];
      public link(): string {
        return 'rId9';
      }
      public image(): { id: string; n: number } {
        return { id: 'rId9', n: 1 };
      }
    })() as never, width: 7000 }).join('');
    expect(b).toContain('<w:vertAlign w:val="subscript"/>');
    expect(b).toContain('<w:vertAlign w:val="superscript"/>');
    expect(b).toContain('※ ① ℃');
  });
  it('끌어서 정한 표 칸 너비·줄 높이와 표 앞 띄어쓰기가 Word에 간다', () => {
    const conv = { ctx: new (class {
      public rels: string[] = [];
      public media: unknown[] = [];
      public link(): string {
        return 'rId9';
      }
      public image(): { id: string; n: number } {
        return { id: 'rId9', n: 1 };
      }
    })() as never, width: 9000 };
    const b = htmlToBlocks(
      '<div>&nbsp;&nbsp;&nbsp;<table style="table-layout: fixed; width: 150px"><colgroup><col style="width: 100px"><col style="width: 50px"></colgroup><tbody><tr style="height: 40px"><td>a</td><td>b</td></tr></tbody></table></div>',
      conv
    ).join('');
    expect(b).toContain('<w:gridCol w:w="1500"/><w:gridCol w:w="750"/>');
    expect(b).toContain('<w:trHeight w:val="600" w:hRule="atLeast"/>');
    expect(b).toContain('<w:tblInd w:w="180" w:type="dxa"/>');
    expect(b).toContain('<w:tcW w:w="1500" w:type="dxa"/>');
    // 칸 너비보다 넓으면 비율대로 줄인다
    const wide = htmlToBlocks('<table><colgroup><col style="width: 900px"><col style="width: 900px"></colgroup><tr><td>a</td><td>b</td></tr></table>', conv).join('');
    expect(wide).toContain('<w:gridCol w:w="4500"/><w:gridCol w:w="4500"/>');
    expect(leadSpaces([{ tag: '#text', text: 'x\u00a0', attrs: {}, children: [] }], 1)).toBe(0);
  });
});

describe('학사 일정 한 줄', () => {
  it('학년 묶음을 쉼표로 풀고 한 줄로 잇는다', () => {
    expect(wpEventName('자율22(12)')).toBe('자율22(1,2)');
    expect(wpEventName('자율20(3)')).toBe('자율20(3)');
    expect(wpEventName('자율23(1, 2)')).toBe('자율23(1,2)');
    expect(wpEventName('모의고사(123)')).toBe('모의고사(1,2,3)');
    expect(wpEventName('행사(45)')).toBe('행사(45)');
    expect(wpEventLine(['자율22(12)', '자율20(3)'])).toBe('학사일정 : 자율22(1,2), 자율20(3)');
    expect(wpEventLine([])).toBe('');
    expect(wpEventLine(undefined)).toBe('');
  });
});

describe('학사 일정 이름 나누기', () => {
  it('괄호 안 쉼표는 나누지 않는다', () => {
    expect(splitEventNames('겨울 방학식, 자율23(1, 2), 자율21(3)')).toEqual(['겨울 방학식', '자율23(1, 2)', '자율21(3)']);
    expect(splitEventNames('')).toEqual([]);
  });
});

describe('Word 다시 만들기(여러 부서 동시 저장)', () => {
  const mk = (id: string, at: string, text: string) => ({ ...entry(id, [text, '', '', '', '']), at });
  it('다시 읽은 목록에 다른 부서 내용은 그대로 두고 내 것만 최신으로 맞춘다', () => {
    const other = mk('js', '2026-12-13T10:00:00Z', '연구부 일');
    const mineOld = mk('gm', '2026-12-13T09:00:00Z', '옛 글');
    const mine = mk('gm', '2026-12-13T10:05:00Z', '');
    const all = withMine({ js: other, gm: mineOld }, mine);
    expect(all.js).toBe(other);
    expect(all.gm).toBe(mine);
    expect(withMine({ js: other }, mine).gm).toBe(mine);
  });
  it('다른 부서가 그사이 저장하면 지문이 달라진다', () => {
    const a = { gm: mk('gm', '1', ''), js: mk('js', '1', '') };
    expect(weekStamp(a)).toBe(weekStamp({ js: a.js, gm: a.gm }));
    expect(weekStamp({ ...a, js: mk('js', '2', '') })).not.toBe(weekStamp(a));
    expect(weekStamp({ ...a, yg: mk('yg', '1', '') })).not.toBe(weekStamp(a));
  });
});

describe('주간 계획 Word 점검(DUT-5·10)', () => {
  const conv = { ctx: { link: (): string => 'rId9', image: (): { id: string; n: number } => ({ id: 'rId9', n: 1 }) } as never, width: 7000 };
  const TAG = '<w:r><w:t>TAG</w:t></w:r>';
  /** 문단·표마다 글자만 */
  const texts = (html: string, tag?: string): string[] => htmlToBlocks(html, conv, tag).map((x) => (x.indexOf('<w:tbl>') === 0 ? '[표]' : '') + x.replace(/<[^>]+>/g, ''));
  it('DUT-5 표·구분선으로 시작하면 부서 이름표가 그 위에 온다(글로 시작하면 글 앞에)', () => {
    const t = '<table><tr><td>a</td></tr></table>';
    expect(texts(`${t}<p>표 아래 글</p>`, TAG)).toEqual(['TAG', '[표]a', '표 아래 글']);
    expect(texts(`<div>${t}</div><p>글</p>`, TAG)).toEqual(['TAG', '[표]a', '글']);
    expect(texts('<hr><p>글</p>', TAG)).toEqual(['TAG', '', '글']);
    expect(texts('<p>글</p>', TAG)).toEqual(['TAG글']);
    expect(texts(t, TAG)).toEqual(['TAG', '[표]a']);
  });
  it('DUT-10 붙여 넣은 목록(<li><p>글</p></li>)은 점과 글이 한 줄', () => {
    expect(texts('<ul><li><p>하나</p></li><li> <div><p><b>둘</b></p></div></li><li>셋</li></ul>')).toEqual(['• 하나', '• 둘', '• 셋']);
    expect(texts('<ol><li><p>하나</p><p>이어서</p></li><li><p>둘</p><ul><li><p>안</p></li></ul></li></ol>')).toEqual(['1. 하나', '이어서', '2. 둘', '• 안']);
    expect(htmlToBlocks('<ul><li><p style="text-align:center">가운데</p></li></ul>', conv).join('')).toContain('<w:jc w:val="center"/>');
  });
});

it('Word만 바뀌고 PDF를 못 만들면 전에 만든 PDF가 고치기 전 내용이라고 알린다(R8C-1)', () => {
  expect(weekWordNotes({ stale: false, pdf: true, events: true })).toEqual([]);
  expect(weekWordNotes({ stale: false, pdf: false, events: true })).toEqual([expect.stringContaining('PDF가 있으면 고치기 전 내용')]);
  expect(weekWordNotes({ stale: true, pdf: false, events: false })).toHaveLength(3);
});
