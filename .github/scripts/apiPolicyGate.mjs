// 운영 API로 올릴 커밋이 지금(main) 개인정보 지침을 지키는지 보는 문(38회차 R38F-1).
// docs/api-privacy-policy.md · api/src/privacyPolicy.ts. 이 파일은 고치기만 더 엄하게 한다(느슨하게 하려면 관리자와 먼저 상의).
//
//   node .github/scripts/apiPolicyGate.mjs <커밋>            지키면 0, 아니면 까닭을 한 줄씩 찍고 1
//   node .github/scripts/apiPolicyGate.mjs --ops <커밋>      그 커밋의 API 작업 허용 목록(POLICY_OPS) 이름을 띄어 찍음
//   node .github/scripts/apiPolicyGate.mjs --forbidden       지금(작업 폴더) 지침의 다시 만들지 않는 작업(FORBIDDEN_OPS)
//
// '지금 지침'은 이 스크립트를 부른 작업 폴더(main)의 api/src/privacyPolicy.ts, '올릴 커밋'은 git show로 읽는다.
// 되돌리기(release.yml)·API 운영 배포(api.yml)가 지침 전 API(2.4.5 이하: 학생 이름·계정, 선생님 채팅 읽기,
// 학생 비밀번호 바꾸기, 열린 쓰기, 키 만료 없음)를 다시 올리지 않게 막는다. 찍는 글에는 작업·칸 이름만(학생 정보 없음).
import { execFileSync } from 'child_process';
import { existsSync, readFileSync } from 'fs';

const POLICY = 'api/src/privacyPolicy.ts';
const OPS = 'api/src/ops.ts';
const KEYS = 'api/src/keys.ts';
/** 학생 정보 다루는 정도(뒤로 갈수록 넓음) */
const LEVEL = ['none', 'counts', 'numbers', 'files'];

const show = (sha, file) => {
  try {
    return execFileSync('git', ['show', `${sha}:${file}`], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'], maxBuffer: 64 * 1024 * 1024 });
  } catch {
    return undefined;
  }
};
const noComments = (t) => t.replace(/\/\*[\s\S]*?\*\//g, '').replace(/(^|[^:])\/\/.*$/gm, '$1');
const listOf = (text, name) => {
  const m = new RegExp(`export const ${name}\\b[^=]*=\\s*\\[([\\s\\S]*?)\\];`).exec(noComments(text));
  return m ? [...m[1].matchAll(/'([^']+)'/g)].map((x) => x[1]) : undefined;
};
const policyOpsOf = (text) => {
  const m = /export const POLICY_OPS\b[^=]*=\s*\{([\s\S]*?)\n\};/.exec(noComments(text));
  if (!m) return undefined;
  const out = {};
  for (const x of m[1].matchAll(/(?:'([^']+)'|([A-Za-z][\w-]*))\s*:\s*\{\s*student\s*:\s*'(\w+)'\s*,\s*teacherKey\s*:\s*(true|false)\s*\}/g)) {
    out[x[1] || x[2]] = { student: x[3], teacherKey: x[4] === 'true' };
  }
  return Object.keys(out).length ? out : undefined;
};
const parse = (text) => {
  if (!text) return undefined;
  const p = { forbiddenOps: listOf(text, 'FORBIDDEN_OPS'), forbiddenFields: listOf(text, 'FORBIDDEN_FIELDS'), ops: policyOpsOf(text) };
  return p.forbiddenOps && p.forbiddenFields && p.ops ? p : undefined;
};
const nowPolicy = () => parse(existsSync(POLICY) ? readFileSync(POLICY, 'utf8') : undefined);

/** 올릴 커밋이 지금 지침을 지키지 않는 까닭(지키면 빈 목록) */
export function gateReasons(sha) {
  const now = nowPolicy();
  if (!now) return [`지금 작업 폴더의 개인정보 지침(${POLICY})을 읽지 못했습니다`];
  const raw = show(sha, POLICY);
  if (raw === undefined) return [`개인정보 지침(${POLICY})이 없는 예전 API입니다(2.4.6 전: 지침의 허용 목록·마지막 검사가 없음)`];
  const it = parse(raw);
  if (!it) return [`올릴 커밋의 개인정보 지침(${POLICY})을 읽지 못했습니다`];
  const why = [];
  const ops = show(sha, OPS) || '';
  if (!/export const WRITES_CLOSED\s*=\s*true\b/.test(ops)) why.push('쓰기 작업이 닫혀 있지 않습니다(WRITES_CLOSED)');
  if (!/export function keyExpired\b/.test(show(sha, KEYS) || '')) why.push('키 학년도 만료(keyExpired)가 없습니다');
  const lessForbidden = now.forbiddenOps.filter((n) => it.forbiddenOps.indexOf(n) < 0 || it.ops[n]);
  if (lessForbidden.length) why.push(`지금 지침이 막은 작업을 막지 않습니다: ${lessForbidden.join(', ')}`);
  const lessFields = now.forbiddenFields.filter((n) => it.forbiddenFields.indexOf(n) < 0);
  if (lessFields.length) why.push(`지금 지침이 막은 칸을 막지 않습니다: ${lessFields.join(', ')}`);
  const extra = Object.keys(it.ops).filter((n) => !now.ops[n]);
  if (extra.length) why.push(`지금 지침 허용 목록에 없는 작업이 열려 있습니다: ${extra.join(', ')}`);
  const wider = Object.keys(it.ops).filter(
    (n) => now.ops[n] && ((it.ops[n].teacherKey && !now.ops[n].teacherKey) || LEVEL.indexOf(it.ops[n].student) > LEVEL.indexOf(now.ops[n].student) || LEVEL.indexOf(it.ops[n].student) < 0)
  );
  if (wider.length) why.push(`지금 지침보다 넓게 열린 작업이 있습니다(선생님용 키·학생 정보): ${wider.join(', ')}`);
  return why;
}

const args = process.argv.slice(2);
if (args[0] === '--forbidden') {
  const now = nowPolicy();
  if (!now) process.exit(2);
  console.log(now.forbiddenOps.join(' '));
} else if (args[0] === '--ops') {
  const it = parse(show(args[1] || 'HEAD', POLICY));
  if (!it) process.exit(2);
  console.log(Object.keys(it.ops).join(' '));
} else if (args[0]) {
  const why = gateReasons(args[0]);
  why.forEach((w) => console.log(w));
  process.exit(why.length ? 1 : 0);
} else {
  console.log('쓰는 법: apiPolicyGate.mjs <커밋> | --ops <커밋> | --forbidden');
  process.exit(2);
}
