import { ITtDraft, isBlk } from './ttMake';

/** 시험과 화면 미리보기에만 쓰는 지어낸 시수표와 흉내 코파일럿. 앱에서는 쓰지 않으므로 다른 곳에서 가져오지 않는다 */

/** 반마다 칸이 있는 흔한 시수표 모양: 교과 | 성명 | 학년 | 과목 | 1반…10반 | 계 | 총계 */
export function demoHourRows(d: ITtDraft): string[][] {
  const rows: string[][] = [['2027학년도 교과별 시수표(지어낸 자료)'], ['교과', '성명', '학년', '과목', ...Array.from({ length: 10 }, (_, i) => `${i + 1}반`), '계', '총계']];
  const seen: { [t: string]: boolean } = {};
  d.jobs.forEach((j) => {
    const total = d.jobs.filter((x) => x.t === j.t).reduce((a, x) => a + x.h * (isBlk(x) ? x.blk.length : x.cls.length), 0);
    const cells = isBlk(j) ? j.blk.map((b) => `${b}:${j.h}`).concat(Array(10 - j.blk.length).fill('')) : Array.from({ length: 10 }, (_, i) => (j.cls.indexOf(i + 1) >= 0 ? String(j.h) : ''));
    rows.push([seen[j.t] ? '' : '교과', seen[j.t] ? '' : j.t, String(j.g), j.sub, ...cells, String(j.h * (isBlk(j) ? j.blk.length : j.cls.length)), seen[j.t] ? '' : String(total)]);
    seen[j.t] = true;
  });
  return rows;
}

/** 보낸 글을 읽고 정해진 모양으로 답하는 흉내(위 시수표 모양과 몇 가지 말만 안다) */
export function fakeCopilot(prompt: string): string {
  const out: string[] = [];
  const at = prompt.indexOf('[적은 말]');
  if (at >= 0) {
    const w = prompt.slice(at);
    const say = (re: RegExp, f: (m: RegExpExecArray) => string): void => {
      const m = re.exec(w);
      if (m) out.push(`${f(m)}|${m[0]}`);
    };
    say(/(\S+?) 선생님은 ([월화수목금])요일 (오전|오후|\d교시)[^.\n]*/, (m) => `못함|${m[1]}|${m[2]} ${m[3]}`);
    say(/(\d)학년 (\S+?)[은는] 오전으로[^.\n]*/, (m) => `피하기|${m[1]}|${m[2]}|매일 오후`);
    say(/(\S+?)[은는] 두 시간씩 이어서[^.\n]*/, (m) => `이어서|-|${m[1]}|-|-`);
    say(/체육은 같은 시간에 (?:세|3) ?반까지[^.\n]*/, () => '함께|운동장|체육, 스포, 운동|3');
    if (/토요일/.test(w)) out.push('안됨|토요일에 넣어 줘|토요일 수업은 짤 수 없음');
    if (/적당히/.test(w) && !/하루에 4시간/.test(w)) out.push('질문|하루에 몇 시간까지로 할까요?|하루에 4시간; 하루에 5시간');
    if (/하루에 4시간/.test(w)) out.push('규칙|하루최대|4|적당히');
    return ['알겠습니다. 정리했습니다.', ...out, '끝'].join('\n');
  }
  let who = '';
  prompt.slice(prompt.indexOf('(여기부터 읽는다)') + 1 || prompt.indexOf('[자료:')).split('\n').forEach((l) => {
    const m = /^\[(\d+)\] (.*:.*)$/.exec(l);
    if (!m) return;
    const c: { [k: string]: string } = {};
    m[2].split(' | ').forEach((x) => (c[x.split(':')[0]] = x.slice(x.indexOf(':') + 1)));
    if (c.B && c.B !== '성명') who = c.B;
    if (!/^[1-3]$/.test(c.C || '')) return;
    const by: { [h: string]: string[] } = {};
    'EFGHIJKLMN'.split('').forEach((k, i) => {
      if (!c[k]) return;
      const b = /^([A-H]):(\d)$/.exec(c[k]);
      const h = b ? b[2] : c[k];
      (by[h] = by[h] || []).push(b ? b[1] : String(i + 1));
    });
    Object.keys(by).forEach((h) => out.push(`시수|${who}|${c.C}|${c.D}|${by[h].join(',')}|${h}|-|-|${m[1]}`));
    if (c.P) out.push(`합계|${who}|${c.P}|${m[1]}`);
  });
  return out.concat('끝').join('\n');
}
