/** 시험용: 나이스 '봉사활동 누가기록' 엑셀과 같은 자리의 표(이름은 부르는 쪽이 지어낸 것만). [번호(0이면 앞 학생), 성명, 시작일, 종료일, 영역, 내용, 장소, 시간] */
export type NeisSample = [number, string, string, string, string, string, string, number];

/** wide: 칸이 여러 열에 걸쳐 합쳐진 모양(B열부터, 사이에 빈 줄) */
export function neisSheet(list: NeisSample[], o: { wide?: boolean; cls?: string; year?: number; from?: string; to?: string } = {}): string[][] {
  const at = o.wide ? [1, 2, 3, 4, 6, 8, 13, 18, 19] : [0, 1, 2, 3, 4, 5, 6, 7, 8];
  const width = 20;
  const row = (cells: string[], pos: number[] = at): string[] => {
    const r: string[] = [];
    for (let i = 0; i < width; i++) r.push('');
    cells.forEach((c, i) => (r[pos[i]] = c));
    return r;
  };
  const [g, c] = (o.cls || '1-4').split('-');
  const head = [
    row(['2026.12.27.'], [16]),
    row(['봉사활동 누가기록'], [5]),
    row([`${o.year || 2026}학년도 ${g}학년   ${c}반`, '조회일자 : ', o.from || '2026.03.01.', '-', o.to || '2027.02.28.', '교사명 : 담일'], [at[0], 9, 10, 11, 12, 17]),
    row(['번호', '성명', '시작일', '종료일', '영역구분', '봉사활동 내용', '장소또는주관기관명', '시간', '시간누계'])
  ];
  const lead = o.wide ? [row([]), head[0], row([]), head[1], row([]), head[2], row([]), head[3]] : head;
  return lead.concat(list.map((x) => row([x[0] ? String(x[0]) : '', x[1], x[2], x[3], x[4], x[5], x[6], x[7] ? String(x[7]) : '', x[7] ? String(x[7]) : ''])));
}
