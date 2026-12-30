import * as fs from 'fs';
import * as path from 'path';

/** 화면 규칙: 이름 목록이 잘리지 않게 ComboBox는 components/Combo.tsx의 AppComboBox만 쓴다(사용자 요청 2026-12-07). */
const COMPONENTS = path.join(__dirname, '../../../../src/webparts/reportSorter/components');

describe('화면 규칙', () => {
  it('Fluent ComboBox를 바로 쓰지 않는다(AppComboBox 사용)', () => {
    const files = fs.readdirSync(COMPONENTS).filter((f) => f.endsWith('.tsx') && f !== 'Combo.tsx');
    expect(files.length).toBeGreaterThan(5);
    const bad = files.filter((f) => /<ComboBox[\s>]/.test(fs.readFileSync(path.join(COMPONENTS, f), 'utf8')));
    expect(bad).toEqual([]);
  });

  it('받는 선생님 고르기(RecipientPicker)는 어디서나 부서별·교과별·저장한 묶음 세 탭을 다 켠다(1.76.1)', () => {
    const files = fs.readdirSync(COMPONENTS).filter((f) => f.endsWith('.tsx') && f !== 'RecipientPicker.tsx');
    const uses: string[] = [];
    const bad: string[] = [];
    files.forEach((f) => {
      const src = fs.readFileSync(path.join(COMPONENTS, f), 'utf8');
      // 태그 끝(줄 맨 앞의 />) 또는 한 줄로 쓴 태그 끝까지
      const re = /<RecipientPicker(?:[^\n]*\/>|[\s\S]*?\n\s*\/>)/g;
      let m: RegExpExecArray | null;
      const n = (src.match(/<RecipientPicker[\s>]/g) || []).length;
      const before = uses.length;
      while ((m = re.exec(src))) {
        uses.push(f);
        const tag = m[0];
        const miss = ['showSubjects', 'subjects=', 'saved=', 'deptGroups='].filter((k) => tag.indexOf(k) < 0);
        if (/showSubjects=\{false\}/.test(tag)) miss.push('showSubjects={false}');
        // 회람 확인·연수 등록은 저장한 묶음 ✕ 지우기까지 채팅 보내기와 같게
        if (['SendChatView.tsx', 'CircularView.tsx', 'TrainingEditor.tsx'].indexOf(f) >= 0 && tag.indexOf('onRemoveSaved=') < 0) miss.push('onRemoveSaved');
        if (miss.length) bad.push(`${f}: ${miss.join(', ')}`);
      }
      if (uses.length - before !== n) bad.push(`${f}: 태그를 다 읽지 못함`);
    });
    // 채팅 보내기·특별실 예약 알림·회람 확인·연수 등록
    expect(uses.length).toBeGreaterThanOrEqual(4);
    expect(bad).toEqual([]);
  });

  it("탭을 '…' 메뉴에 숨기지 않는다: PC는 줄바꿈, 휴대폰은 모든 기능에서 한 줄로 옆으로 밀기(2026-12-25 선생님 결정)", () => {
    const scss = fs.readFileSync(path.join(COMPONENTS, 'ReportSorter.module.scss'), 'utf8');
    const guide = fs.readFileSync(path.join(COMPONENTS, 'Guide.tsx'), 'utf8');
    expect(guide).not.toMatch(/overflowBehavior/);
    expect(guide).toMatch(/useTabSlide\(/);
    expect(scss).not.toMatch(/pivotMenu|pivotWrap/);
    expect(scss).toMatch(/@media \(max-width: 600px\) \{[^@]*\.app :global\(\.ms-Pivot\) \{ flex-wrap: nowrap; overflow-x: auto;/);
    // 단추로 만든 작은 탭도 SlideTabs로(특별실·부서처럼 하나를 고르는 단추 묶음은 탭이 아니라 그대로)
    const files = fs.readdirSync(COMPONENTS).filter((f) => f.endsWith('.tsx') && !/\.test\.tsx$/.test(f) && f !== 'SlideTabs.tsx');
    const own = files.filter((f) => /<div[^>]*role="tablist"/.test(fs.readFileSync(path.join(COMPONENTS, f), 'utf8')));
    expect(own.sort()).toEqual(['RoomsView.tsx', 'TrainingManage.tsx']);
    // 흐린 폭은 코드와 스타일이 같게
    expect(scss.match(/--rs-fade-[lr]: 40px;/g)).toHaveLength(2);
    expect(fs.readFileSync(path.join(COMPONENTS, 'SlideTabs.tsx'), 'utf8')).toMatch(/TAB_FADE = 40;/);
  });

  it('기능 안 탭은 FeaturePivot(Guide.tsx) 한 곳에서만 Pivot을 쓴다(공통 탭 모양 1.64)', () => {
    const files = fs.readdirSync(COMPONENTS).filter((f) => f.endsWith('.tsx') && f !== 'Guide.tsx');
    const bad = files.filter((f) => /<Pivot[\s>]/.test(fs.readFileSync(path.join(COMPONENTS, f), 'utf8')));
    expect(bad).toEqual([]);
  });

  it('선택한 탭은 보라색 채움·굵게, 어두운 모드·고대비 규칙이 있다(1.64)', () => {
    const scss = fs.readFileSync(path.join(COMPONENTS, 'ReportSorter.module.scss'), 'utf8');
    const block = (head: string): string => {
      const at = scss.indexOf(head);
      expect(at).toBeGreaterThanOrEqual(0);
      return scss.slice(at, scss.indexOf('\n}', at));
    };
    const sel = block('.app :global(.ms-Pivot-link.is-selected),\n');
    expect(sel).toMatch(/background: var\(--rs-solid\);/);
    expect(sel).toMatch(/font-weight: 700;/);
    expect(scss).toMatch(/\.dark :global\(\.ms-Pivot-link\.is-selected\)/);
    expect(scss).toMatch(/@media \(forced-colors: active\)\s*\{\s*\.app :global\(\.ms-Pivot-link\.is-selected\)/);
    // 탭 이름은 잘리지 않게(말줄임 금지)
    const link = block('.app :global(.ms-Pivot-link),\n');
    expect(link).toMatch(/white-space: normal;/);
    expect(scss).not.toMatch(/ms-Pivot[^{]*\{[^}]*(text-overflow|ellipsis)/);
    // 어두운 모드 선택 탭은 다른 선택 단추와 같은 진한 파랑(--rs-solid) + 흰 글씨
    const dark = block('.dark :global(.ms-Pivot-link.is-selected),\n');
    expect(dark).toMatch(/background: var\(--rs-solid\);/);
    expect(dark).toMatch(/color: #fff;/);
    // 탭 테두리 색 변수가 있음(바탕 대비 3:1 이상으로 고른 값)
    expect(scss).toMatch(/\.app \{ --rs-tab-line: #[0-9a-f]{6}; \}/);
  });

  it('관리 › 탭 이름은 20자까지(1.64)', () => {
    const src = fs.readFileSync(path.join(COMPONENTS, 'AdminView.tsx'), 'utf8');
    expect(src).toMatch(/탭 이름`\}\s*value=\{t\.name\}\s*maxLength=\{20\}/);
  });
});
