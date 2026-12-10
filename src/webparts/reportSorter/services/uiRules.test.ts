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
    const sel = scss.slice(scss.indexOf('.app :global(.ms-Pivot-link.is-selected),'));
    expect(sel.slice(0, 400)).toMatch(/background: var\(--rs-accent\);[\s\S]*font-weight: 700;/);
    expect(scss).toMatch(/\.dark :global\(\.ms-Pivot-link\.is-selected\)/);
    expect(scss).toMatch(/@media \(forced-colors: active\) \{\s*\.app :global\(\.ms-Pivot-link\.is-selected\)/);
    // 탭 이름은 잘리지 않게(말줄임 금지)
    const link = scss.slice(scss.indexOf('.app :global(.ms-Pivot-link),'), scss.indexOf('.app :global(.ms-Pivot-link.is-selected),'));
    expect(link).not.toMatch(/text-overflow|ellipsis/);
  });
});
