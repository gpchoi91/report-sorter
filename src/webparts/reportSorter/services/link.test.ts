import { cellLink, hyperlinkFormula } from './excelSplit';

describe('참여기록 링크', () => {
  const url = 'https://a.sharepoint.com/sites/x/Shared%20Documents/17.%20%ED%95%99%EC%83%9D/a.hwp';
  it('한글을 풀어 짧은 HYPERLINK 수식으로', () => {
    expect(hyperlinkFormula(url)).toBe('=HYPERLINK("https://a.sharepoint.com/sites/x/Shared%20Documents/17.%20학생/a.hwp","파일 열기")');
    expect(hyperlinkFormula('없음')).toBeUndefined();
    expect(hyperlinkFormula('https://a/' + 'b'.repeat(300))).toBeUndefined();
  });
  it('셀에서 주소 꺼내기', () => {
    expect(cellLink({ text: '파일 열기', hyperlink: url } as never)).toBe(url);
    expect(cellLink({ formula: 'HYPERLINK("https://x/y","파일 열기")', result: '파일 열기' } as never)).toBe('https://x/y');
    expect(cellLink(url)).toBe(url);
    expect(cellLink('파일 열기')).toBe('');
  });
});
