// PR이 '무엇이 합격인지 정하는 파일'을 바꾸는지 본다(guard.yml이 부름).
//   node .github/scripts/protectedFiles.mjs <gh api --paginate --slurp pulls/N/files 결과>
// GITHUB_OUTPUT에 touched=true|false 를 적고, 까닭은 실행 요약에 적는다(파일 이름만, 내용은 찍지 않음).
import { appendFileSync, readFileSync } from 'fs';

const PROTECTED = [
  [/^\.github\//, '배포와 점검'],
  [/^\.claude\//, '클로드 설정'],
  [/^CLAUDE\.md$/, '작업 안내'],
  [/^scripts\/check\.sh$/, '빠른 점검'],
  [/^deploy\//, '운영 버전 기록(합치면 운영 웹이 바뀜)'],
  [/^docs\/api-privacy-policy\.md$/, '개인정보 지침'],
  [/^api\//, '학교 밖으로 여는 API'],
  [/^config\/(?!package-solution\.json$)/, '시험·빌드 설정']
];
const isTest = (f) => /\.test\.tsx?$/.test(f);
const lines = (patch, sign) => (patch || '').split('\n').filter((l) => l[0] === sign).map((l) => l.slice(1));

function reasonsOf(f) {
  const out = [];
  for (const name of [f.filename, f.previous_filename].filter(Boolean)) {
    for (const [re, why] of PROTECTED) if (re.test(name)) out.push(why);
  }
  if (f.status === 'removed' && isTest(f.filename)) out.push('시험 파일 지움');
  if (f.status === 'renamed' && isTest(f.previous_filename || '') && !isTest(f.filename)) out.push('시험 파일을 시험 아닌 이름으로 바꿈');
  if (isTest(f.filename) && lines(f.patch, '+').some((l) => /\b(it|test|describe)\.(skip|only|todo)\b|\bx(it|test|describe)\s*\(|\bf(it|describe)\s*\(/.test(l))) out.push('시험 건너뛰기');
  // 버전 숫자만 바꾸는 것은 그대로 둔다. 그 밖(새 꾸러미, 실행 명령)은 승인
  if (f.filename === 'package.json' && (!f.patch || [...lines(f.patch, '+'), ...lines(f.patch, '-')].some((l) => l.trim() && !/^\s*"version": "[\d.]+",?\s*$/.test(l)))) out.push('쓰는 꾸러미나 실행 명령');
  return [...new Set(out)];
}

const files = JSON.parse(readFileSync(process.argv[2], 'utf8')).flat();
const hits = files.map((f) => [f.filename, reasonsOf(f)]).filter(([, r]) => r.length);
// 깃허브는 파일을 3000개까지만 알려 준다. 넘으면 다 보지 못한 것이니 승인으로 돌린다
if (files.length >= 3000) hits.push(['(파일 3000개 이상)', ['목록이 잘려 다 보지 못함']]);

const text = hits.length
  ? `### 승인이 필요한 파일 ${hits.length}개\n\n${hits.map(([n, r]) => `- \`${n}\`: ${r.join(', ')}`).join('\n')}\n`
  : '### 보호 파일을 바꾸지 않았습니다\n';
console.log(text);
if (process.env.GITHUB_STEP_SUMMARY) appendFileSync(process.env.GITHUB_STEP_SUMMARY, text);
if (process.env.GITHUB_OUTPUT) appendFileSync(process.env.GITHUB_OUTPUT, `touched=${hits.length > 0}\n`);
