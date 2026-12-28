import { ICaDraft, ICaIn, addGroup, emptyDraft, putStudents, round4, setFrom } from './classAssign';
import { randomFrom } from './caSolve';

/** 시험과 미리보기에만 쓰는 지어낸 학생들. 이름은 우리말 낱말을 이어 만든 것이고 실제 학생과 관계없다 */
const SUR = '김이박최정강조윤장임한오서신권황안송류홍'.split('');
const GIVEN = '하늘 바다 노을 가온 슬기 바람 솔길 여울 보라 아라 이슬 새벽 나무 달빛 구름 별님 시내 가람 오름 누리 다온 마루 미르 도담 한별 새봄 은하 찬솔 단비 해든 우주 산들 푸름 빛찬 하람 이든 한결 나래 도도 라온'.split(' ');

/** 성적 엑셀 한 장에 든 것 같은 학생들(1반부터 classes반까지). grade = 지금 학년(0이면 신입생) */
export function demoRows(n = 262, classes = 10, grade = 1, seed = 7): ICaIn[] {
  const r = randomFrom(seed);
  const names: string[] = [];
  SUR.forEach((a) => GIVEN.forEach((b) => names.push(a + b)));
  for (let i = names.length - 1; i > 0; i--) {
    const j = Math.floor(r() * (i + 1));
    [names[i], names[j]] = [names[j], names[i]];
  }
  const wave = (): number => (r() + r() + r() + r() - 2) * 1.7;
  return Array.from({ length: n }, (_, i): ICaIn => {
    const c = (i % classes) + 1;
    const num = Math.floor(i / classes) + 1;
    const top = c > classes - 2;
    const avg = Math.round(Math.min(99.5, Math.max(22, (top ? 77 : 66) + wave() * (top ? 11 : 15))) * 10) / 10;
    const kor = Math.round(Math.min(100, Math.max(10, avg + wave() * 8)));
    return { name: names[i], sc: { 평균: avg, 국어: kor }, ...(grade ? { id: `${grade}${`0${c}`.slice(-2)}${`0${num}`.slice(-2)}` } : { exam: `0${1000 + i}`.slice(-4) }) };
  }).sort((a, b) => (a.id || a.exam || '').localeCompare(b.id || b.exam || ''));
}
/** 새 2학년: 1~8반은 일반반, 9~10반은 과중반. 분리·같은 반 배정까지 넣은 것 */
export function demoDraft(n = 262, seed = 7): ICaDraft {
  let d = putStudents(emptyDraft(2027, 2), demoRows(n, 10, 1, seed), ['평균', '국어'], '지어낸 성적.xlsx');
  d = setFrom(setFrom(d, 'g', { from: 1, to: 8 }), 's', { from: 9, to: 10 });
  const r = randomFrom(seed + 1);
  const left: { [s: string]: string[] } = { g: d.list.filter((s) => s.side === 'g').map((s) => s.k), s: d.list.filter((s) => s.side === 's').map((s) => s.k) };
  const take = (side: string, k: number): string[] => Array.from({ length: k }, () => left[side].splice(Math.floor(r() * left[side].length), 1)[0]);
  [2, 2, 2, 2, 2, 3].forEach((k) => (d = addGroup(d, 1, take('g', k))));
  [2, 2, 2].forEach((k) => (d = addGroup(d, 1, take('s', k))));
  [4, 3, 5, 2].forEach((k) => (d = addGroup(d, 2, take('g', k))));
  d = addGroup(d, 2, take('s', 2));
  for (let i = 0; i < 4; i++) d = addGroup(d, 3, take('g', 2));
  d = addGroup(d, 3, take('s', 2));
  // 지킬 수 없는 함께 두기 하나: 가운데 학생의 두 친구가 서로 1순위
  const [x, y, z] = take('g', 3);
  d = addGroup(addGroup(addGroup(d, 3, [x, y]), 3, [y, z]), 1, [x, z]);
  return { ...d, care: take('g', 2) };
}
export const demoCsv = (rows: ICaIn[]): string => ['학번,이름,평균,국어'].concat(rows.map((r) => [r.id || r.exam, r.name, round4(r.sc['평균']), r.sc['국어']].join(','))).join('\n');

/** 흉내 AI: 번호로 가린 글만 보고 정해진 모양으로 답한다(미리보기와 시험) */
export function fakeCaAi(prompt: string): string | undefined {
  const nums = (t: string): string[] => (t.match(/학생\d+/g) || []).map((x) => x.slice(2));
  const fill = prompt.split('\n[글]\n')[1];
  const say = prompt.split('\n[말]\n')[1];
  if (fill !== undefined)
    return fill
      .split(/[\n.]/)
      .filter((l) => nums(l).length > 1)
      .map((l) => `${/꼭|절대|반드시/.test(l) || (/분리/.test(l) && !/되도록|가능하면|좋겠/.test(l)) ? '꼭떼기' : /떼|떨어|분리/.test(l) ? '되도록떼기' : /같은|함께|붙여/.test(l) ? '함께' : '모름'}|${nums(l).join(',')}`)
      .concat('끝')
      .join('\n');
  if (say !== undefined)
    return say
      .split(/[\n.]/)
      .filter((l) => nums(l).length > 0)
      .map((l) => {
        const n = nums(l);
        const c = (/(\d+)반/.exec(l) || [])[1];
        if (n.length > 1) return /바꿔|맞바/.test(l) ? `맞바꾸기|${n[0]}|${n[1]}` : `${/함께|같은/.test(l) ? '함께' : '떼기'}|${n.join(',')}`;
        return /말고|빼/.test(l) || !c ? `빼기|${n[0]}|${c || '-'}` : `옮기기|${n[0]}|${c}`;
      })
      .concat('끝')
      .join('\n');
  if (prompt.indexOf('세 가지 방법으로 나눈 결과를 견주어') >= 0) return '자동 맞춤이 일반반과 과중반 모두 평균 차이가 가장 작습니다. 지킨 쌍의 수는 세 방법이 비슷합니다. 고르는 것은 선생님이 하시면 됩니다.';
  return undefined;
}
