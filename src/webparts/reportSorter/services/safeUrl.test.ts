/**
 * 저장된 자료의 주소를 링크로 그릴 때 검사(M-4)
 */
import { safeUrl } from './safeUrl';
import * as fs from 'fs';
import * as path from 'path';

describe('safeUrl', () => {
  it('http·https와 사이트 안 경로만 허용', () => {
    expect(safeUrl('https://x.sharepoint.com/a b.pdf')).toBe('https://x.sharepoint.com/a b.pdf');
    expect(safeUrl('  HTTP://x/y ')).toBe('HTTP://x/y');
    expect(safeUrl('/sites/s/Shared Documents/a.pdf')).toBe('/sites/s/Shared Documents/a.pdf');
  });
  it('스크립트·데이터 주소와 우회 꼴은 막는다', () => {
    // eslint-disable-next-line no-script-url
    ['javascript:alert(1)', ' JavaScript:alert(1)', 'java\tscript:alert(1)', '\u0001javascript:x', 'data:text/html,<b>', 'vbscript:x', '//evil.example/x', '/\\evil', 'x.pdf', 'https:evil', '', undefined, 3].forEach((u) =>
      expect(safeUrl(u)).toBeUndefined()
    );
  });
  it('mailto는 따로 허용할 때만', () => {
    expect(safeUrl('mailto:a@x')).toBeUndefined();
    expect(safeUrl('mailto:a@x', { mailto: true })).toBe('mailto:a@x');
  });
  it('회람·채팅·연수 화면은 저장된 주소를 safeUrl로 거쳐 그린다', () => {
    const dir = path.join(__dirname, '../../../../src/webparts/reportSorter/components');
    const src = (f: string): string => fs.readFileSync(path.join(dir, f), 'utf8');
    expect(src('CircularView.tsx')).not.toMatch(/href=\{f\.url\}/);
    expect(src('DirectChatView.tsx')).not.toMatch(/href=\{(f|a)\.url\}/);
    expect(src('TrainingView.tsx')).not.toMatch(/href=\{(t\.link|f\.url)\}/);
    expect(src('TrainingManage.tsx')).not.toMatch(/href=\{t\.folderUrl\}/);
  });
});
