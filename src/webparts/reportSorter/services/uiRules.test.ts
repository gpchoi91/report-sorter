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
    expect(sel).toMatch(/background: var\(--rs-accent\);/);
    expect(sel).toMatch(/font-weight: 700;/);
    expect(scss).toMatch(/\.dark :global\(\.ms-Pivot-link\.is-selected\)/);
    expect(scss).toMatch(/@media \(forced-colors: active\)\s*\{\s*\.app :global\(\.ms-Pivot-link\.is-selected\)/);
    // 탭 이름은 잘리지 않게(말줄임 금지)
    const link = block('.app :global(.ms-Pivot-link),\n');
    expect(link).toMatch(/white-space: normal;/);
    expect(scss).not.toMatch(/ms-Pivot[^{]*\{[^}]*(text-overflow|ellipsis)/);
    // '…' 메뉴 탭 묶음은 바깥 div(className)를 거쳐 .ms-Pivot을 잡아야 함
    expect(scss).toMatch(/\.pivotMenu :global\(\.ms-Pivot\)/);
  });
});
